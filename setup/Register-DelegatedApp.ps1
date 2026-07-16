#requires -Version 7.0
<#
.SYNOPSIS
    Creates (or reuses) the public-client app registration used for the delegated
    Microsoft Graph / OneNote sign-in, and prints GRAPH_CLIENT_ID / GRAPH_TENANT_ID.

.DESCRIPTION
    OneNote's Graph API no longer accepts app-only tokens, so the runbook uses a
    delegated (app + user) refresh token. This registers the "app" half: a public
    client with the delegated scopes Notes.ReadWrite.All and offline_access. It is a
    PUBLIC client (no secret) because the refresh-token flow needs no client secret,
    and both delegated scopes are user-consentable (no admin consent required).

    Run once as any user who can create app registrations. Then run
    Get-GraphRefreshToken.ps1 to capture the refresh token by signing in as the
    account the sync should act as.

    Requires Microsoft.Graph.Authentication:
        Install-Module Microsoft.Graph.Authentication -Scope CurrentUser

.PARAMETER DisplayName
    App registration display name. Default: "Read.AI Notes Sync (delegated)".
#>
param(
    [string]$DisplayName = 'Read.AI Notes Sync (delegated)'
)

$ErrorActionPreference = 'Stop'

$GraphAppId             = '00000003-0000-0000-c000-000000000000'
$Scope_NotesReadWrite   = '64ac0503-b4fa-45d9-b544-71a463f05da0'   # Notes.ReadWrite.All (Delegated)
$Scope_OfflineAccess    = '7427e0e9-2fba-42fe-b0c0-848c9e6a8182'   # offline_access (Delegated)

if (-not (Get-Module -ListAvailable Microsoft.Graph.Authentication)) {
    throw "Microsoft.Graph.Authentication is not installed. Run: Install-Module Microsoft.Graph.Authentication -Scope CurrentUser"
}
Import-Module Microsoft.Graph.Authentication

function Graph {
    param([string]$Method, [string]$Path, $Body)
    $uri = if ($Path -like 'http*') { $Path } else { "https://graph.microsoft.com/v1.0$Path" }
    if ($PSBoundParameters.ContainsKey('Body') -and $null -ne $Body) {
        return Invoke-MgGraphRequest -Method $Method -Uri $uri -Body ($Body | ConvertTo-Json -Depth 10) -ContentType 'application/json'
    }
    return Invoke-MgGraphRequest -Method $Method -Uri $uri
}

Write-Host "Connecting to Microsoft Graph (a sign-in window will open)..." -ForegroundColor Cyan
Connect-MgGraph -Scopes 'Application.ReadWrite.All' -NoWelcome
$tenantId = (Get-MgContext).TenantId

# Reuse an existing registration with this name if present.
$escaped = [Uri]::EscapeDataString($DisplayName)
$existing = (Graph GET "/applications?`$filter=displayName eq '$escaped'").value
if ($existing -and $existing.Count -gt 0) {
    $app = $existing[0]
    Write-Host "Reusing existing app registration '$DisplayName'." -ForegroundColor Cyan
} else {
    Write-Host "Creating app registration '$DisplayName'..." -ForegroundColor Cyan
    $app = Graph POST '/applications' @{
        displayName            = $DisplayName
        signInAudience         = 'AzureADMyOrg'
        isFallbackPublicClient = $true    # public client: auth-code + PKCE + refresh, no secret
        publicClient           = @{ redirectUris = @('http://localhost') }
        requiredResourceAccess = @(@{
            resourceAppId  = $GraphAppId
            resourceAccess = @(
                @{ id = $Scope_NotesReadWrite; type = 'Scope' },
                @{ id = $Scope_OfflineAccess;  type = 'Scope' }
            )
        })
    }
}

# Idempotently ensure the public-client loopback redirect (also upgrades an app made
# by an earlier device-code version, which had a different redirect URI).
Graph PATCH "/applications/$($app.id)" @{
    isFallbackPublicClient = $true
    publicClient           = @{ redirectUris = @('http://localhost') }
} | Out-Null
Write-Host "Ensured public-client loopback redirect (http://localhost)." -ForegroundColor DarkGray

Write-Host "`n============================================================" -ForegroundColor Green
Write-Host " App registration ready. Use these with Get-GraphRefreshToken.ps1:" -ForegroundColor Green
Write-Host "============================================================" -ForegroundColor Green
Write-Host ("  GRAPH_CLIENT_ID = {0}" -f $app.appId)
Write-Host ("  GRAPH_TENANT_ID = {0}" -f $tenantId)
Write-Host "`nNext: ./setup/Get-GraphRefreshToken.ps1 -ClientId $($app.appId) -TenantId $tenantId" -ForegroundColor Yellow
Write-Host "Sign in there as the account the sync should act as (its OneNote access is what the runbook uses)." -ForegroundColor Yellow
