#requires -Version 7.0
<#
.SYNOPSIS
    One-time setup for Read AI Notes Sync: creates (or reuses) the shared Microsoft
    365 group and its OneNote notebook, and prints GROUP_ID / NOTEBOOK_ID.

.DESCRIPTION
    Run once by someone who can create Microsoft 365 groups (Groups Administrator or
    higher). It does NOT touch the Automation account's managed identity: OneNote's
    Graph API no longer accepts app-only tokens, so the runbook authenticates with a
    delegated refresh token instead (see Register-DelegatedApp.ps1 / Get-GraphRefreshToken.ps1).

    Steps:
      1. Create (or reuse, with -UseExistingGroupId) a Microsoft 365 group. A group
         gives you a SharePoint site and a group OneNote notebook shared with members.
      2. Ensure the group has a OneNote notebook (named after the group, so it does not
         collide with the default notebook the OneNote UI would create on first open).
      3. Print GROUP_ID / NOTEBOOK_ID for the Automation variables.

    Requires Microsoft.Graph.Authentication:
        Install-Module Microsoft.Graph.Authentication -Scope CurrentUser

.PARAMETER GroupDisplayName
    Display name for the new M365 group. Default: "Read.AI Meeting Notes".

.PARAMETER UseExistingGroupId
    Object ID of an existing M365 group to use instead of creating one.

.EXAMPLE
    ./Setup-ReadAiNotesSync.ps1
    ./Setup-ReadAiNotesSync.ps1 -UseExistingGroupId 00000000-0000-0000-0000-000000000000
#>
param(
    [string]$GroupDisplayName = 'Read.AI Meeting Notes',
    [string]$UseExistingGroupId
)

$ErrorActionPreference = 'Stop'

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
Connect-MgGraph -Scopes 'Group.ReadWrite.All','Notes.ReadWrite.All' -NoWelcome
$tenantId = (Get-MgContext).TenantId

# --- 1. Group ---
if ($UseExistingGroupId) {
    $groupId = $UseExistingGroupId
    $group = Graph GET "/groups/$groupId"
    Write-Host "Using existing group '$($group.displayName)' ($groupId)." -ForegroundColor Cyan
} else {
    Write-Host "Creating Microsoft 365 group '$GroupDisplayName'..." -ForegroundColor Cyan
    $nick = (($GroupDisplayName -replace '[^a-zA-Z0-9]', '')).ToLower()
    if (-not $nick) { $nick = 'readaimeetingnotes' }
    $group = Graph POST '/groups' @{
        displayName = $GroupDisplayName; mailNickname = $nick
        mailEnabled = $true; securityEnabled = $false; groupTypes = @('Unified')
    }
    $groupId = $group.id
    Write-Host "  group id: $groupId" -ForegroundColor DarkGray
}

# --- 2. Notebook (provisioning can lag for a brand-new group) ---
# Prefer any existing notebook; otherwise create one named after the group so it is
# the single obvious notebook (avoids the "Meeting Notes" vs default-notebook split).
Write-Host "Ensuring the group has a OneNote notebook..." -ForegroundColor Cyan
$notebookId = $null
for ($try = 1; $try -le 6; $try++) {
    try {
        $nbs = Graph GET "/groups/$groupId/onenote/notebooks"
        if ($nbs.value -and $nbs.value.Count -gt 0) { $notebookId = $nbs.value[0].id; break }
        $notebookId = (Graph POST "/groups/$groupId/onenote/notebooks" @{ displayName = $GroupDisplayName }).id; break
    } catch {
        Write-Host "  notebook not ready yet (attempt $try/6), waiting 20s..." -ForegroundColor DarkGray
        Start-Sleep -Seconds 20
    }
}
if (-not $notebookId) {
    Write-Warning "Could not provision the notebook automatically. Open the group's OneNote once in the browser, then re-run with -UseExistingGroupId $groupId."
}

# --- Output ---
Write-Host "`n============================================================" -ForegroundColor Green
Write-Host " Group + notebook ready. Set these as Automation variables:" -ForegroundColor Green
Write-Host "============================================================" -ForegroundColor Green
$vars = [ordered]@{
    GROUP_ID              = $groupId
    NOTEBOOK_ID           = $notebookId
    INTERNAL_DOMAINS      = 'powerstacks.com'
    CONSUMER_DOMAINS      = '(optional extra free-provider domains to ignore)'
    READAI_WEBHOOK_SECRET = '(optional, encrypted) HMAC secret to check X-Read-Signature'
}
$vars.GetEnumerator() | ForEach-Object { "  {0,-22} = {1}" -f $_.Key, $_.Value }
Write-Host "`nTenant: $tenantId" -ForegroundColor DarkGray
Write-Host "Add yourself (and the sync's sign-in account) as a group Owner so its OneNote is reachable." -ForegroundColor Yellow
Write-Host "Next: Register-DelegatedApp.ps1 + Get-GraphRefreshToken.ps1 for GRAPH_TENANT_ID / GRAPH_CLIENT_ID / GRAPH_REFRESH_TOKEN." -ForegroundColor Yellow
