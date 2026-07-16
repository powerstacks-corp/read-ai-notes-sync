#requires -Version 7.0
<#
.SYNOPSIS
    One-time capture of a delegated Microsoft Graph refresh token via the
    authorization-code + PKCE loopback flow (a real browser sign-in on http://localhost,
    the flow az login uses; not device code, which Conditional Access often blocks).
    Sign in as the account the sync should act as; prints GRAPH_REFRESH_TOKEN.

.DESCRIPTION
    OneNote's Graph API needs a delegated (app + user) token. This opens your browser,
    signs you in against the app registration from Register-DelegatedApp.ps1, and with
    the offline_access scope returns a refresh token. Store the three values below as
    Automation variables (GRAPH_REFRESH_TOKEN encrypted); the runbook exchanges the
    refresh token for a short-lived access token on every run and persists rotations.

    Whoever signs in is the identity the sync acts as, so its OneNote/SharePoint access
    must cover the shared group notebook. No modules required.

.PARAMETER ClientId
    The public-client app registration id (GRAPH_CLIENT_ID from Register-DelegatedApp.ps1).

.PARAMETER TenantId
    The Entra tenant id (GRAPH_TENANT_ID).
#>
param(
    [Parameter(Mandatory)][string]$ClientId,
    [Parameter(Mandatory)][string]$TenantId,
    [string]$Scope = 'offline_access https://graph.microsoft.com/Notes.ReadWrite.All'
)

$ErrorActionPreference = 'Stop'

# Authorization-code + PKCE over a loopback redirect. Returns the raw token response.
function Get-DelegatedTokenViaBrowser {
    param([string]$TenantId, [string]$ClientId, [string]$Scope)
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

    # Accept connections until the OAuth redirect (with code or error) arrives.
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

    return Invoke-RestMethod -Method Post -Uri "$authority/token" -ContentType 'application/x-www-form-urlencoded' -Body @{
        client_id = $ClientId; grant_type = 'authorization_code'; code = $p['code']
        redirect_uri = $redirect; code_verifier = $verifier; scope = $Scope
    }
}

$token = Get-DelegatedTokenViaBrowser -TenantId $TenantId -ClientId $ClientId -Scope $Scope
if (-not $token.refresh_token) {
    throw "No refresh token returned. Ensure the app registration includes the offline_access delegated scope."
}

Write-Host "`n============================================================" -ForegroundColor Green
Write-Host " Signed in. Set these as Automation variables:" -ForegroundColor Green
Write-Host "============================================================" -ForegroundColor Green
Write-Host ("  GRAPH_TENANT_ID     = {0}" -f $TenantId)
Write-Host ("  GRAPH_CLIENT_ID     = {0}" -f $ClientId)
Write-Host  "  GRAPH_REFRESH_TOKEN = (encrypted) the value below"
Write-Host "`n----- GRAPH_REFRESH_TOKEN -----" -ForegroundColor DarkGray
Write-Host $token.refresh_token
Write-Host "----- end -----`n" -ForegroundColor DarkGray
Write-Host "Mark GRAPH_REFRESH_TOKEN as an encrypted variable. The runbook rotates it automatically." -ForegroundColor Yellow
