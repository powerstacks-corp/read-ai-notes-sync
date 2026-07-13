#requires -Version 7.0
<#
.SYNOPSIS
    One-time setup for Read AI Notes Sync: creates the Entra app registration and
    the shared Microsoft 365 group / OneNote notebook, then prints the app settings
    the Function needs.

.DESCRIPTION
    Run once by a Global Administrator (or Application Administrator + Groups
    Administrator + Privileged Role Administrator). It:
      1. Registers an Entra app with Microsoft Graph application permissions
         Notes.ReadWrite.All (write OneNote) and Group.ReadWrite.All (create the group).
      2. Creates a service principal and grants admin consent for those permissions.
      3. Adds a client secret.
      4. Creates (or reuses) a Microsoft 365 group and ensures it has a OneNote notebook.
      5. Prints TENANT_ID / CLIENT_ID / CLIENT_SECRET / GROUP_ID / NOTEBOOK_ID.

    Only the Microsoft.Graph.Authentication module is required:
        Install-Module Microsoft.Graph.Authentication -Scope CurrentUser

.PARAMETER GroupDisplayName
    Display name for the new M365 group. Default: "Read.AI Meeting Notes".

.PARAMETER UseExistingGroupId
    Object ID of an existing M365 group to use instead of creating one.

.PARAMETER AppName
    Display name for the app registration. Default: "Read AI Notes Sync".

.PARAMETER SecretMonths
    Lifetime of the generated client secret, in months. Default: 24.

.EXAMPLE
    ./Setup-ReadAiNotesSync.ps1
    ./Setup-ReadAiNotesSync.ps1 -UseExistingGroupId 00000000-0000-0000-0000-000000000000
#>
[CmdletBinding()]
param(
    [string]$GroupDisplayName = 'Read.AI Meeting Notes',
    [string]$UseExistingGroupId,
    [string]$AppName = 'Read AI Notes Sync',
    [int]$SecretMonths = 24
)

$ErrorActionPreference = 'Stop'

# Microsoft Graph fixed identifiers.
$GraphAppId = '00000003-0000-0000-c000-000000000000'
$Role_NotesReadWriteAll = '0c458cef-11f3-48c2-a568-c66751c238c0'   # Notes.ReadWrite.All (Application)
$Role_GroupReadWriteAll = '62a82d76-70ea-41e2-9197-370581804d09'   # Group.ReadWrite.All (Application)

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

Write-Host "Connecting to Microsoft Graph (an admin sign-in window will open)..." -ForegroundColor Cyan
Connect-MgGraph -Scopes 'Application.ReadWrite.All','Group.ReadWrite.All','AppRoleAssignment.ReadWrite.All' -NoWelcome
$ctx = Get-MgContext
$tenantId = $ctx.TenantId
Write-Host "  tenant: $tenantId  (signed in as $($ctx.Account))" -ForegroundColor DarkGray

# --- 1. App registration -----------------------------------------------------
Write-Host "Creating app registration '$AppName'..." -ForegroundColor Cyan
$appBody = @{
    displayName    = $AppName
    signInAudience = 'AzureADMyOrg'
    requiredResourceAccess = @(
        @{
            resourceAppId  = $GraphAppId
            resourceAccess = @(
                @{ id = $Role_NotesReadWriteAll; type = 'Role' },
                @{ id = $Role_GroupReadWriteAll; type = 'Role' }
            )
        }
    )
}
$app = Graph POST '/applications' $appBody
$appObjectId = $app.id
$clientId    = $app.appId
Write-Host "  appId (CLIENT_ID): $clientId" -ForegroundColor DarkGray

# --- 2. Service principal + admin consent ------------------------------------
Write-Host "Creating service principal and granting admin consent..." -ForegroundColor Cyan
$sp = Graph POST '/servicePrincipals' @{ appId = $clientId }
$appSpId = $sp.id
$graphSp = (Graph GET "/servicePrincipals?`$filter=appId eq '$GraphAppId'").value[0]
$graphSpId = $graphSp.id

foreach ($roleId in @($Role_NotesReadWriteAll, $Role_GroupReadWriteAll)) {
    try {
        Graph POST "/servicePrincipals/$appSpId/appRoleAssignments" @{
            principalId = $appSpId; resourceId = $graphSpId; appRoleId = $roleId
        } | Out-Null
    } catch {
        Write-Warning "  Could not auto-grant role $roleId ($($_.Exception.Message)). Grant admin consent manually in the portal."
    }
}

# --- 3. Client secret --------------------------------------------------------
Write-Host "Adding a client secret..." -ForegroundColor Cyan
$secret = Graph POST "/applications/$appObjectId/addPassword" @{
    passwordCredential = @{
        displayName = 'read-ai-notes-sync'
        endDateTime = (Get-Date).AddMonths($SecretMonths).ToString('o')
    }
}
$clientSecret = $secret.secretText

# --- 4. Group ----------------------------------------------------------------
if ($UseExistingGroupId) {
    $groupId = $UseExistingGroupId
    $group = Graph GET "/groups/$groupId"
    Write-Host "Using existing group '$($group.displayName)' ($groupId)." -ForegroundColor Cyan
} else {
    Write-Host "Creating Microsoft 365 group '$GroupDisplayName'..." -ForegroundColor Cyan
    $nick = (($GroupDisplayName -replace '[^a-zA-Z0-9]', '')).ToLower()
    if (-not $nick) { $nick = 'readaimeetingnotes' }
    $group = Graph POST '/groups' @{
        displayName     = $GroupDisplayName
        mailNickname    = $nick
        mailEnabled     = $true
        securityEnabled = $false
        groupTypes      = @('Unified')
    }
    $groupId = $group.id
    Write-Host "  group id (GROUP_ID): $groupId" -ForegroundColor DarkGray
}

# --- 5. Notebook (provisioning can lag for a brand-new group) -----------------
Write-Host "Ensuring the group has a OneNote notebook..." -ForegroundColor Cyan
$notebookId = $null
for ($try = 1; $try -le 6; $try++) {
    try {
        $nbs = Graph GET "/groups/$groupId/onenote/notebooks"
        if ($nbs.value -and $nbs.value.Count -gt 0) { $notebookId = $nbs.value[0].id; break }
        $nb = Graph POST "/groups/$groupId/onenote/notebooks" @{ displayName = 'Meeting Notes' }
        $notebookId = $nb.id; break
    } catch {
        Write-Host "  notebook not ready yet (attempt $try/6), waiting 20s..." -ForegroundColor DarkGray
        Start-Sleep -Seconds 20
    }
}
if (-not $notebookId) {
    Write-Warning "Could not provision the notebook automatically. Open the group's OneNote once in the browser, then re-run with -UseExistingGroupId $groupId."
}

# --- Output ------------------------------------------------------------------
Write-Host "`n============================================================" -ForegroundColor Green
Write-Host " Setup complete. Function app settings:" -ForegroundColor Green
Write-Host "============================================================" -ForegroundColor Green
$settings = [ordered]@{
    TENANT_ID        = $tenantId
    CLIENT_ID        = $clientId
    CLIENT_SECRET    = $clientSecret
    GROUP_ID         = $groupId
    NOTEBOOK_ID      = $notebookId
    INTERNAL_DOMAINS = 'powerstacks.com'
    READAI_SIGNING_KEY = '<paste from Read.AI Integrations > Workspace webhook>'
}
$settings.GetEnumerator() | ForEach-Object { "  {0,-18} = {1}" -f $_.Key, $_.Value }
Write-Host "`nStore CLIENT_SECRET now; it cannot be retrieved again." -ForegroundColor Yellow
Write-Host "Set these as the Function App's application settings (or in local.settings.json for local runs)." -ForegroundColor Yellow
