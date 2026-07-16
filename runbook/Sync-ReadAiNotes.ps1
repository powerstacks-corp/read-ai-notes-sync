<#
.SYNOPSIS
    Read.AI -> OneNote sync, push model. Runs as an Azure Automation runbook
    triggered by an inbound webhook. Read.AI POSTs a self-contained meeting_end
    payload; this runbook writes one OneNote page per meeting, one section per
    customer, into the shared M365-group notebook. Idempotent.

.DESCRIPTION
    Read.AI authenticates TO us: the unguessable Automation webhook URL is the
    shared secret, optionally hardened with an HMAC signature check. We never call
    the Read.AI API, so there is no Read.AI token to store or refresh (their API is
    OAuth-only with 10-minute access tokens and rotating refresh tokens, unfit for
    an unattended job).

    Microsoft Graph auth uses a DELEGATED refresh token (the OneNote API no longer
    accepts app-only tokens, so a managed identity cannot write to it). Capture the
    refresh token once with setup/Get-GraphRefreshToken.ps1; the runbook exchanges
    it for a short-lived access token each run and persists the rotated token.

    Settings (Automation variables, or environment variables for local runs):
      GROUP_ID              M365 group object id (the shared notebook's group)
      NOTEBOOK_ID           the group's OneNote notebook id
      INTERNAL_DOMAINS      comma list, e.g. "powerstacks.com"
      CONSUMER_DOMAINS      optional extra free-provider domains to ignore
      READAI_WEBHOOK_SECRET optional; if set, the X-Read-Signature header is checked
      READAI_REQUIRE_SIG    optional "true" to reject on signature mismatch
                            (default: warn only, still process)
      GRAPH_TENANT_ID       Entra tenant id for the delegated token
      GRAPH_CLIENT_ID       app registration (public client) id
      GRAPH_REFRESH_TOKEN   delegated refresh token (encrypted; rotated by this runbook)

.NOTES
    Going-forward only. Backfill of historical meetings is a separate one-time
    interactive script (an OAuth browser login is fine for a single manual run).
#>
param([object]$WebhookData)

$ErrorActionPreference = 'Stop'

# region ReadAiNotes-module  (Deploy-Automation.ps1 inlines the module's functions here)
# --- Module: the Automation module asset in the cloud, or the repo copy locally ---
if (Get-Module -ListAvailable -Name ReadAiNotes) {
    Import-Module ReadAiNotes -ErrorAction Stop
} else {
    Import-Module "$PSScriptRoot/../module/ReadAiNotes/ReadAiNotes.psm1" -Force -ErrorAction Stop
}
# endregion ReadAiNotes-module

# --- Settings: Automation variables in the cloud, env vars locally ---
function Get-Setting {
    param([string]$Name, [string]$Default)
    try {
        $v = Get-AutomationVariable -Name $Name -ErrorAction Stop
        if ($null -ne $v -and "$v" -ne '') { return "$v" }
    } catch { }
    $env = [Environment]::GetEnvironmentVariable($Name)
    if (-not [string]::IsNullOrWhiteSpace($env)) { return $env }
    return $Default
}

# --- Microsoft Graph token: delegated refresh-token flow -----------------------
# OneNote no longer accepts app-only tokens, so a managed identity cannot write to
# it. We ride a delegated refresh token captured once by setup/Get-GraphRefreshToken.ps1.
# Entra rotates refresh tokens on redemption, so persist the new one each run.
function Save-Setting {
    param([string]$Name, [string]$Value)
    try { Set-AutomationVariable -Name $Name -Value $Value -ErrorAction Stop; return } catch { }
    Set-Content -Path (Join-Path $PSScriptRoot ".$Name") -Value $Value   # local fallback
}
function Get-GraphAccessToken {
    $tenant  = Get-Setting 'GRAPH_TENANT_ID'
    $client  = Get-Setting 'GRAPH_CLIENT_ID'
    $refresh = Get-Setting 'GRAPH_REFRESH_TOKEN'
    if (-not ($tenant -and $client -and $refresh)) {
        throw "Delegated Graph auth needs GRAPH_TENANT_ID, GRAPH_CLIENT_ID, and GRAPH_REFRESH_TOKEN (run setup/Get-GraphRefreshToken.ps1)."
    }
    $resp = Invoke-RestMethod -Method Post -ErrorAction Stop `
        -Uri "https://login.microsoftonline.com/$tenant/oauth2/v2.0/token" `
        -ContentType 'application/x-www-form-urlencoded' -Body @{
            client_id     = $client
            grant_type    = 'refresh_token'
            refresh_token = $refresh
            scope         = 'offline_access https://graph.microsoft.com/Notes.ReadWrite.All'
        }
    if ($resp.refresh_token -and $resp.refresh_token -ne $refresh) {
        Save-Setting -Name 'GRAPH_REFRESH_TOKEN' -Value $resp.refresh_token
    }
    return $resp.access_token
}

function Get-BodyHmacSha256Hex {
    param([string]$Body, [string]$Secret)
    $hmac = [System.Security.Cryptography.HMACSHA256]::new([System.Text.Encoding]::UTF8.GetBytes($Secret))
    try {
        $bytes = $hmac.ComputeHash([System.Text.Encoding]::UTF8.GetBytes($Body))
        return -join ($bytes | ForEach-Object { $_.ToString('x2') })
    } finally { $hmac.Dispose() }
}

function Get-HeaderValue {
    param($Headers, [string]$Name)
    if (-not $Headers) { return $null }
    if ($Headers[$Name]) { return "$($Headers[$Name])" }   # dictionaries are usually case-insensitive
    foreach ($k in $Headers.Keys) { if ("$k" -ieq $Name) { return "$($Headers[$k])" } }
    return $null
}

# --- Unwrap the webhook payload -------------------------------------------------
# The portal "Test" pane can hand WebhookData in as a JSON string; normalize that.
if ($WebhookData -is [string]) {
    try { $WebhookData = $WebhookData | ConvertFrom-Json } catch { }
}
if (-not $WebhookData -or -not $WebhookData.RequestBody) {
    throw "No webhook payload. This runbook is triggered by a Read.AI webhook (RequestBody was empty)."
}
$rawBody     = "$($WebhookData.RequestBody)"
$reqHeaders  = $WebhookData.RequestHeader

# --- Optional signature check (the URL itself is the primary secret) ------------
$secret = Get-Setting 'READAI_WEBHOOK_SECRET'
if ($secret) {
    $require  = ((Get-Setting 'READAI_REQUIRE_SIG' 'false')).Trim().ToLowerInvariant() -eq 'true'
    $received = Get-HeaderValue $reqHeaders 'X-Read-Signature'
    $expected = Get-BodyHmacSha256Hex -Body $rawBody -Secret $secret
    $norm = { param($s) if (-not $s) { '' } else { ($s -replace '(?i)^sha256=', '').Trim().ToLowerInvariant() } }
    if ((& $norm $received) -eq $expected) {
        Write-Output "Signature OK."
    } elseif ($require) {
        throw "Signature mismatch (received '$received'); rejecting. Confirm Read.AI's signing scheme, then adjust or clear READAI_REQUIRE_SIG."
    } else {
        Write-Warning "Signature mismatch (received '$received', computed '$expected'). Processing anyway (READAI_REQUIRE_SIG not 'true'). Use this to confirm Read.AI's signing scheme."
    }
}

$meeting = $rawBody | ConvertFrom-Json

# meeting_end is the self-contained payload we want. Ignore the lighter triggers.
$trigger = "$($meeting.trigger)"
if ($trigger -and $trigger -ne 'meeting_end') {
    Write-Output "Ignoring trigger '$trigger' (only meeting_end carries a full report)."
    return
}

$groupId    = Get-Setting 'GROUP_ID'
$notebookId = Get-Setting 'NOTEBOOK_ID'
$internalDomains = @((Get-Setting 'INTERNAL_DOMAINS' '').Split(',') | ForEach-Object { $_.Trim() } | Where-Object { $_ })
$consumerDomains = @((Get-Setting 'CONSUMER_DOMAINS' '').Split(',') | ForEach-Object { $_.Trim() } | Where-Object { $_ })

foreach ($pair in @(@{n='GROUP_ID';v=$groupId}, @{n='NOTEBOOK_ID';v=$notebookId})) {
    if ([string]::IsNullOrWhiteSpace($pair.v)) { throw "Missing required setting: $($pair.n)" }
}

$id = Get-MeetingId $meeting
$graphToken = Get-GraphAccessToken

$customer  = Resolve-Customer -Participants $meeting.participants -InternalDomains $internalDomains -ConsumerDomains $consumerDomains
$title     = Get-MeetingPageTitle $meeting
$sectionId = Get-OrCreateSection -Token $graphToken -GroupId $groupId -NotebookId $notebookId -DisplayName $customer.Section

if (Find-ExistingPage -Token $graphToken -GroupId $groupId -SectionId $sectionId -Title $title) {
    Write-Output "Already present, skipping: [$($customer.Section)] $title (meeting $id)"
    return
}

$html = ConvertTo-MeetingHtml -Meeting $meeting -CustomerLabel $customer.Section
New-OneNotePage -Token $graphToken -GroupId $groupId -SectionId $sectionId -Html $html | Out-Null
Write-Output "Created page: [$($customer.Section)] $title (meeting $id)"
