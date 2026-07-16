#requires -Version 7.0
<#
.SYNOPSIS
    One-time backfill of historical Read.AI meetings into the shared OneNote
    notebook. Reads meetings from a JSON dump (or the Read.AI REST API) and writes
    one page per meeting, one section per customer, exactly like the live runbook.
    Idempotent: a page whose title already exists is skipped.

.DESCRIPTION
    The live sync is going-forward only (webhook). This covers the history once.
    It authenticates to Microsoft Graph with a FRESH interactive browser sign-in
    (authorization-code + PKCE on http://localhost, not device code), delegated as you,
    so it does not touch or collide with the runbook's rotating refresh token. Sign in
    as the account whose OneNote access covers the notebook.

    Meetings come from one of:
      -MeetingsPath  a JSON file: either a bare array of meeting objects, or a
                     Read.AI list response { "data": [ ... ] }. Fields match the
                     Read.AI meeting shape (id, start_time_ms, participants[].email,
                     title, summary, action_items, key_questions, topics, ...).
      -ReadAiToken   a Read.AI REST access token; the script pages GET /v1/meetings.

    Reuses the ReadAiNotes module for customer derivation, HTML, and Graph writes.

.PARAMETER MeetingsPath
    Path to a JSON file of meetings to import.

.PARAMETER ReadAiToken
    Alternative source: a Read.AI REST access token (from the Read.AI OAuth flow).

.PARAMETER Since
    With -ReadAiToken, only pull meetings started on/after this date. Default: 12 months ago.
    For the initial history import, pass e.g. -Since 2026-01-01.

.PARAMETER GroupId / NotebookId
    Target group and notebook. Default to $env:GROUP_ID / $env:NOTEBOOK_ID.

.PARAMETER ClientId / TenantId
    The delegated app registration and tenant for the interactive sign-in.
    Default to $env:GRAPH_CLIENT_ID / $env:GRAPH_TENANT_ID.

.EXAMPLE
    ./setup/Invoke-Backfill.ps1 -MeetingsPath C:\tmp\readai-backfill\meetings.json `
        -GroupId <id> -NotebookId <id> -ClientId <id> -TenantId <id>
#>
[CmdletBinding(DefaultParameterSetName = 'File')]
param(
    [Parameter(ParameterSetName = 'File', Mandatory)][string]$MeetingsPath,
    [Parameter(ParameterSetName = 'Rest', Mandatory)][string]$ReadAiToken,
    [Parameter(ParameterSetName = 'Rest')][datetime]$Since = (Get-Date).AddMonths(-12),
    [string]$GroupId          = $env:GROUP_ID,
    [string]$NotebookId       = $env:NOTEBOOK_ID,
    [string]$ClientId         = $env:GRAPH_CLIENT_ID,
    [string]$TenantId         = $env:GRAPH_TENANT_ID,
    [string[]]$InternalDomains = @('powerstacks.com'),
    [string[]]$ConsumerDomains = @(),
    [switch]$WhatIfPages,
    [switch]$Reset
)

$ErrorActionPreference = 'Stop'

Import-Module "$PSScriptRoot/../module/ReadAiNotes/ReadAiNotes.psm1" -Force

foreach ($p in @(@{n='GroupId';v=$GroupId}, @{n='NotebookId';v=$NotebookId}, @{n='ClientId';v=$ClientId}, @{n='TenantId';v=$TenantId})) {
    if ([string]::IsNullOrWhiteSpace($p.v)) { throw "Missing required value: -$($p.n) (or its env var)." }
}

# --- Fresh delegated Graph token via browser (auth-code + PKCE loopback) ---------
function Get-GraphTokenInteractive {
    param([string]$TenantId, [string]$ClientId, [string]$Scope = 'https://graph.microsoft.com/Notes.ReadWrite.All')
    $authority = "https://login.microsoftonline.com/$TenantId/oauth2/v2.0"
    $b64url = { param($b) [Convert]::ToBase64String($b).TrimEnd('=').Replace('+', '-').Replace('/', '_') }

    $vbytes = [byte[]]::new(32)
    [System.Security.Cryptography.RandomNumberGenerator]::Fill($vbytes)
    $verifier  = & $b64url $vbytes
    $challenge = & $b64url ([System.Security.Cryptography.SHA256]::HashData([System.Text.Encoding]::ASCII.GetBytes($verifier)))
    $state     = & $b64url ([Guid]::NewGuid().ToByteArray())

    $listener = [System.Net.Sockets.TcpListener]::new([System.Net.IPAddress]::Loopback, 0)
    $listener.Start()
    $port = ([System.Net.IPEndPoint]$listener.LocalEndpoint).Port
    $redirect = "http://localhost:$port"

    $authUrl = "$authority/authorize?" + (@(
        "client_id=$ClientId", 'response_type=code',
        "redirect_uri=$([Uri]::EscapeDataString($redirect))", 'response_mode=query',
        "scope=$([Uri]::EscapeDataString($Scope))", "state=$([Uri]::EscapeDataString($state))",
        "code_challenge=$challenge", 'code_challenge_method=S256'
    ) -join '&')

    Write-Host "Opening your browser to sign in..." -ForegroundColor Cyan
    Write-Host "If it does not open, paste this URL into a browser:`n$authUrl`n" -ForegroundColor DarkGray
    try { Start-Process $authUrl } catch { }

    $query = $null
    while (-not $query) {
        $client = $listener.AcceptTcpClient()
        try {
            $stream = $client.GetStream()
            $line   = [System.IO.StreamReader]::new($stream).ReadLine()
            $html   = '<html><body style="font-family:sans-serif">Sign-in complete. Close this tab and return to the terminal.</body></html>'
            $w = [System.IO.StreamWriter]::new($stream)
            $w.WriteLine("HTTP/1.1 200 OK"); $w.WriteLine("Content-Type: text/html")
            $w.WriteLine("Content-Length: $($html.Length)"); $w.WriteLine("Connection: close"); $w.WriteLine()
            $w.WriteLine($html); $w.Flush()
            if ($line -match 'GET\s+/\?(\S+)\s') { $q = $Matches[1]; if ($q -match 'code=' -or $q -match 'error=') { $query = $q } }
        } finally { $client.Close() }
    }
    $listener.Stop()

    $p = @{}
    foreach ($kv in $query.Split('&')) { $s = $kv.Split('=', 2); $p[$s[0]] = [Uri]::UnescapeDataString($s[1]) }
    if ($p['error']) { throw "Sign-in error: $($p['error']) $($p['error_description'])" }
    if ($p['state'] -ne $state) { throw "State mismatch (possible CSRF); aborting." }
    if (-not $p['code']) { throw "No authorization code in the redirect." }

    return (Invoke-RestMethod -Method Post -Uri "$authority/token" -ContentType 'application/x-www-form-urlencoded' -Body @{
        client_id = $ClientId; grant_type = 'authorization_code'; code = $p['code']
        redirect_uri = $redirect; code_verifier = $verifier; scope = $Scope
    }).access_token
}

# --- Load meetings --------------------------------------------------------------
if ($PSCmdlet.ParameterSetName -eq 'File') {
    $raw = Get-Content $MeetingsPath -Raw | ConvertFrom-Json
    $meetings = if ($raw.PSObject.Properties.Name -contains 'data') { @($raw.data) } else { @($raw) }
} else {
    Write-Host ("Pulling meetings from Read.AI since {0:yyyy-MM-dd}..." -f $Since) -ForegroundColor Cyan
    $meetings = @(Get-ReadAiMeetings -Token $ReadAiToken -Since $Since)
}

# Completed only, oldest-first (stable, and matches the live runbook's ordering).
$meetings = @($meetings | Where-Object { $_.end_time_ms -and [int64]$_.end_time_ms -gt 0 } |
    Sort-Object { [int64]$_.start_time_ms })
Write-Host "Loaded $($meetings.Count) completed meeting(s) to backfill." -ForegroundColor Cyan

$graphToken = Get-GraphTokenInteractive -TenantId $TenantId -ClientId $ClientId

if ($Reset) {
    Write-Host "RESET: deleting existing pages in the notebook (section tabs remain)..." -ForegroundColor Yellow
    $nb = "https://graph.microsoft.com/v1.0/groups/$GroupId/onenote"
    $secs = @((Invoke-Graph -Token $graphToken -Method Get -Uri "$nb/notebooks/$NotebookId/sections?`$select=id&`$top=100").value)
    $removed = 0
    foreach ($s in $secs) {
        $pagesUri = "$nb/sections/$($s.id)/pages?`$select=id&`$top=100"
        do {
            $pg = Invoke-Graph -Token $graphToken -Method Get -Uri $pagesUri
            foreach ($p in @($pg.value)) { Invoke-Graph -Token $graphToken -Method Delete -Uri "$nb/pages/$($p.id)" | Out-Null; $removed++ }
            $pagesUri = $pg.'@odata.nextLink'
        } while ($pagesUri)
    }
    Write-Host "RESET: removed $removed page(s)." -ForegroundColor Yellow
}

$created = 0; $skipped = 0; $failed = 0
foreach ($m in $meetings) {
    $id = Get-MeetingId $m
    try {
        $customer  = Resolve-Customer -Participants $m.participants -InternalDomains $InternalDomains -ConsumerDomains $ConsumerDomains
        $title     = Get-MeetingPageTitle $m
        if ($WhatIfPages) { Write-Host "  would write: [$($customer.Section)] $title"; $created++; continue }
        $sectionId = Get-OrCreateSection -Token $graphToken -GroupId $GroupId -NotebookId $NotebookId -DisplayName $customer.Section
        if (Find-ExistingPage -Token $graphToken -GroupId $GroupId -SectionId $sectionId -Title $title) {
            $skipped++
            Write-Host "  skip (exists): [$($customer.Section)] $title" -ForegroundColor DarkGray
        } else {
            $html = ConvertTo-MeetingHtml -Meeting $m -CustomerLabel $customer.Section
            New-OneNotePage -Token $graphToken -GroupId $GroupId -SectionId $sectionId -Html $html | Out-Null
            $created++
            Write-Host "  + [$($customer.Section)] $title" -ForegroundColor Green
        }
    } catch {
        $failed++
        Write-Warning "  ! meeting $id failed: $($_.Exception.Message)"
    }
}

Write-Host "`nBackfill done. created=$created skipped=$skipped failed=$failed" -ForegroundColor Cyan
