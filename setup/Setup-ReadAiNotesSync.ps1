#requires -Version 7.0
<#
.SYNOPSIS
    One-time setup for Read AI Notes Sync (Automation-runbook path). Grants the
    Automation account's managed identity the Graph permission it needs, creates
    the shared Microsoft 365 group / OneNote notebook, and prints the Automation
    variables to set.

.DESCRIPTION
    Run once by a Global Administrator (or Privileged Role Admin + Groups Admin).
    Prereq: the Automation account already exists with its **system-assigned
    managed identity enabled** (Automation account -> Identity -> System assigned
    -> On). Pass that identity's Object (principal) ID, or the Automation account
    name to look it up.

    Steps:
      1. Grant the managed identity Microsoft Graph **Notes.ReadWrite.All**
         (application) so the runbook can write OneNote pages. That is the only
         permission the identity needs; it never creates groups.
      2. Create (or reuse) a Microsoft 365 group and ensure it has a OneNote notebook.
      3. Print GROUP_ID / NOTEBOOK_ID and the other Automation variables to set.

    Only Microsoft.Graph.Authentication is required:
        Install-Module Microsoft.Graph.Authentication -Scope CurrentUser

.PARAMETER ManagedIdentityObjectId
    The Automation account's system-assigned managed identity Object (principal) ID
    (Automation account -> Identity -> System assigned -> Object (principal) ID).

.PARAMETER AutomationAccountName
    Alternatively, the Automation account name; the managed-identity service
    principal is looked up by display name.

.PARAMETER GroupDisplayName
    Display name for the new M365 group. Default: "Read.AI Meeting Notes".

.PARAMETER UseExistingGroupId
    Object ID of an existing M365 group to use instead of creating one.

.EXAMPLE
    ./Setup-ReadAiNotesSync.ps1 -ManagedIdentityObjectId 00000000-0000-0000-0000-000000000000
    ./Setup-ReadAiNotesSync.ps1 -AutomationAccountName rdai-notes-automation
#>
[CmdletBinding(DefaultParameterSetName = 'ByObjectId')]
param(
    [Parameter(ParameterSetName = 'ByObjectId', Mandatory)][string]$ManagedIdentityObjectId,
    [Parameter(ParameterSetName = 'ByName', Mandatory)][string]$AutomationAccountName,
    [string]$GroupDisplayName = 'Read.AI Meeting Notes',
    [string]$UseExistingGroupId
)

$ErrorActionPreference = 'Stop'

$GraphAppId             = '00000003-0000-0000-c000-000000000000'
$Role_NotesReadWriteAll = '0c458cef-11f3-48c2-a568-c66751c238c0'   # Notes.ReadWrite.All (Application)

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
Connect-MgGraph -Scopes 'AppRoleAssignment.ReadWrite.All','Application.Read.All','Group.ReadWrite.All','Notes.ReadWrite.All' -NoWelcome
$tenantId = (Get-MgContext).TenantId

# --- 1. Resolve the managed identity's service principal ---
if ($PSCmdlet.ParameterSetName -eq 'ByName') {
    $filter = [Uri]::EscapeDataString("displayName eq '$AutomationAccountName' and servicePrincipalType eq 'ManagedIdentity'")
    $sps = (Graph GET "/servicePrincipals?`$filter=$filter").value
    if (-not $sps -or $sps.Count -eq 0) {
        throw "No managed-identity service principal named '$AutomationAccountName'. Turn on the Automation account's system-assigned identity first."
    }
    if ($sps.Count -gt 1) { Write-Warning "More than one managed identity named '$AutomationAccountName'; using the first." }
    $miSpId = $sps[0].id
} else {
    $miSpId = $ManagedIdentityObjectId
}
$miSp = Graph GET "/servicePrincipals/$miSpId"
Write-Host "Managed identity: $($miSp.displayName) ($miSpId)" -ForegroundColor DarkGray

# --- 2. Grant Notes.ReadWrite.All (application) to the managed identity ---
$graphSpId = (Graph GET "/servicePrincipals?`$filter=appId eq '$GraphAppId'").value[0].id
$already = (Graph GET "/servicePrincipals/$miSpId/appRoleAssignments").value |
    Where-Object { $_.appRoleId -eq $Role_NotesReadWriteAll -and $_.resourceId -eq $graphSpId }
if ($already) {
    Write-Host "Notes.ReadWrite.All already granted." -ForegroundColor DarkGray
} else {
    Graph POST "/servicePrincipals/$miSpId/appRoleAssignments" @{
        principalId = $miSpId; resourceId = $graphSpId; appRoleId = $Role_NotesReadWriteAll
    } | Out-Null
    Write-Host "Granted Notes.ReadWrite.All to the managed identity." -ForegroundColor Green
}

# --- 3. Group ---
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

# --- 4. Notebook (provisioning can lag for a brand-new group) ---
Write-Host "Ensuring the group has a OneNote notebook..." -ForegroundColor Cyan
$notebookId = $null
for ($try = 1; $try -le 6; $try++) {
    try {
        $nbs = Graph GET "/groups/$groupId/onenote/notebooks"
        if ($nbs.value -and $nbs.value.Count -gt 0) { $notebookId = $nbs.value[0].id; break }
        $notebookId = (Graph POST "/groups/$groupId/onenote/notebooks" @{ displayName = 'Meeting Notes' }).id; break
    } catch {
        Write-Host "  notebook not ready yet (attempt $try/6), waiting 20s..." -ForegroundColor DarkGray
        Start-Sleep -Seconds 20
    }
}
if (-not $notebookId) {
    Write-Warning "Could not provision the notebook automatically. Open the group's OneNote once in the browser, then re-run with -UseExistingGroupId $groupId."
}

# --- Output: Automation variables to set ---
Write-Host "`n============================================================" -ForegroundColor Green
Write-Host " Setup complete. Set these as Automation variables:" -ForegroundColor Green
Write-Host "============================================================" -ForegroundColor Green
$vars = [ordered]@{
    GROUP_ID         = $groupId
    NOTEBOOK_ID      = $notebookId
    INTERNAL_DOMAINS = 'powerstacks.com'
    CONSUMER_DOMAINS = '(optional extra free-provider domains)'
    READAI_API_TOKEN = '(encrypted) your Read.AI REST API token'
}
$vars.GetEnumerator() | ForEach-Object { "  {0,-18} = {1}" -f $_.Key, $_.Value }
Write-Host "`nTenant: $tenantId" -ForegroundColor DarkGray
Write-Host "No client secret is used; the runbook authenticates to Graph with the Automation managed identity." -ForegroundColor Yellow
Write-Host "Mark READAI_API_TOKEN as an encrypted variable." -ForegroundColor Yellow
