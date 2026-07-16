#requires -Version 7.0
<#
.SYNOPSIS
    Deploys the Read AI Notes Sync runbook to an existing Azure Automation account in
    one command: inlines the module into the runbook, creates + publishes it, sets the
    Automation variables, and creates the webhook (printing its URL). Wraps setup steps
    3-6 from the README.

.DESCRIPTION
    Prerequisites, done first:
      - The Automation account already exists.
      - Setup-ReadAiNotesSync.ps1 has produced GROUP_ID / NOTEBOOK_ID.
      - Register-DelegatedApp.ps1 + Get-GraphRefreshToken.ps1 have produced
        GRAPH_TENANT_ID / GRAPH_CLIENT_ID / GRAPH_REFRESH_TOKEN.
      - Az.Accounts + Az.Automation installed, and you are signed in to the
        subscription that holds the Automation account:
            Install-Module Az.Accounts, Az.Automation -Scope CurrentUser
            Connect-AzAccount ; Set-AzContext -Subscription <id>

    The module is inlined into the runbook, so there is no separate module asset to
    upload (which the Az cmdlets can only do from a URL) and no storage account needed.

.PARAMETER ResourceGroupName / AutomationAccountName
    The existing Automation account.

.PARAMETER GroupId / NotebookId / GraphTenantId / GraphClientId
    Values from the setup scripts.

.PARAMETER GraphRefreshToken
    The delegated refresh token (SecureString), stored as an encrypted variable.

.PARAMETER InternalDomains
    Comma list of your own domains. Default: 'powerstacks.com'.

.PARAMETER ConsumerDomains
    Optional extra free-provider domains to ignore.

.PARAMETER WebhookSecret
    Optional Read.AI signing secret (SecureString) for the X-Read-Signature check.

.PARAMETER RunbookName / WebhookName / RuntimeVersion / WebhookExpiryYears
    Overridable names / runtime. Defaults: Sync-ReadAiNotes / readai-meeting-end / 7.2 / 5.

.EXAMPLE
    ./setup/Deploy-Automation.ps1 -ResourceGroupName ReadAI_Note_Consolidator `
        -AutomationAccountName ReadAI-Note-Consolidator-Account `
        -GroupId <id> -NotebookId <id> -GraphTenantId <id> -GraphClientId <id> `
        -GraphRefreshToken (Read-Host 'Refresh token' -AsSecureString)
#>
param(
    [Parameter(Mandatory)][string]$ResourceGroupName,
    [Parameter(Mandatory)][string]$AutomationAccountName,
    [Parameter(Mandatory)][string]$GroupId,
    [Parameter(Mandatory)][string]$NotebookId,
    [Parameter(Mandatory)][string]$GraphTenantId,
    [Parameter(Mandatory)][string]$GraphClientId,
    [Parameter(Mandatory)][securestring]$GraphRefreshToken,
    [string]$InternalDomains = 'powerstacks.com',
    [string]$ConsumerDomains,
    [securestring]$WebhookSecret,
    [string]$RunbookName = 'Sync-ReadAiNotes',
    [string]$WebhookName = 'readai-meeting-end',
    [string]$RuntimeVersion = '7.2',
    [int]$WebhookExpiryYears = 5
)

$ErrorActionPreference = 'Stop'

foreach ($m in 'Az.Accounts', 'Az.Automation') {
    if (-not (Get-Module -ListAvailable -Name $m)) { throw "$m is not installed. Run: Install-Module Az.Accounts, Az.Automation -Scope CurrentUser" }
}
if (-not (Get-AzContext)) { throw "Not signed in. Run Connect-AzAccount (and Set-AzContext to the right subscription) first." }

$moduleFile = Join-Path $PSScriptRoot '..\module\ReadAiNotes\ReadAiNotes.psm1'
$runbookFile = Join-Path $PSScriptRoot '..\runbook\Sync-ReadAiNotes.ps1'
foreach ($f in $moduleFile, $runbookFile) { if (-not (Test-Path $f)) { throw "Missing file: $f" } }

# --- 1. Build a self-contained runbook: inline the module where the marker is ---
Write-Host "Inlining the module into the runbook..." -ForegroundColor Cyan
$moduleBody  = Get-Content $moduleFile -Raw
# Export-ModuleMember is only valid inside a module; drop it when inlining into a script.
$moduleBody  = [regex]::Replace($moduleBody, '(?s)Export-ModuleMember.*\z', '').TrimEnd()
$runbookBody = Get-Content $runbookFile -Raw

# Splice by string index (not regex Replace: the module's many $_ tokens would be
# mangled by .NET replacement-string substitution).
$rx = [regex]::new('(?s)# region ReadAiNotes-module.*?# endregion ReadAiNotes-module')
$match = $rx.Match($runbookBody)
if (-not $match.Success) { throw "Could not find the '# region ReadAiNotes-module' marker in the runbook." }
$inlined = $runbookBody.Substring(0, $match.Index) +
    "# --- ReadAiNotes module (inlined by Deploy-Automation.ps1) ---`r`n" + $moduleBody +
    $runbookBody.Substring($match.Index + $match.Length)

$deployFile = Join-Path ([System.IO.Path]::GetTempPath()) "Sync-ReadAiNotes.deploy.ps1"
Set-Content -Path $deployFile -Value $inlined -Encoding UTF8

# Sanity: the combined script must parse.
$parseErrors = $null
[void][System.Management.Automation.Language.Parser]::ParseFile($deployFile, [ref]$null, [ref]$parseErrors)
if ($parseErrors) { throw "Inlined runbook has parse errors: $(($parseErrors | ForEach-Object { $_.Message }) -join '; ')" }

# --- 2. Import + publish the runbook ---
Write-Host "Importing and publishing runbook '$RunbookName' (PowerShell $RuntimeVersion)..." -ForegroundColor Cyan
Import-AzAutomationRunbook -ResourceGroupName $ResourceGroupName -AutomationAccountName $AutomationAccountName `
    -Name $RunbookName -Type PowerShell -RuntimeVersion $RuntimeVersion -Path $deployFile -Published -Force | Out-Null

# --- 3. Variables ---
function Set-Var {
    param([string]$Name, [string]$Value, [bool]$Encrypted = $false)
    $common = @{ ResourceGroupName = $ResourceGroupName; AutomationAccountName = $AutomationAccountName; Name = $Name }
    if (Get-AzAutomationVariable @common -ErrorAction SilentlyContinue) {
        Set-AzAutomationVariable @common -Value $Value -Encrypted $Encrypted | Out-Null
    } else {
        New-AzAutomationVariable @common -Value $Value -Encrypted $Encrypted | Out-Null
    }
    Write-Host ("  {0,-20} set{1}" -f $Name, ($(if ($Encrypted) { ' (encrypted)' } else { '' })))
}
function Unprotect([securestring]$s) { [System.Net.NetworkCredential]::new('', $s).Password }

Write-Host "Setting Automation variables..." -ForegroundColor Cyan
Set-Var 'GROUP_ID'            $GroupId
Set-Var 'NOTEBOOK_ID'         $NotebookId
Set-Var 'INTERNAL_DOMAINS'    $InternalDomains
Set-Var 'GRAPH_TENANT_ID'     $GraphTenantId
Set-Var 'GRAPH_CLIENT_ID'     $GraphClientId
Set-Var 'GRAPH_REFRESH_TOKEN' (Unprotect $GraphRefreshToken) $true
if ($ConsumerDomains) { Set-Var 'CONSUMER_DOMAINS' $ConsumerDomains }
if ($WebhookSecret)   { Set-Var 'READAI_WEBHOOK_SECRET' (Unprotect $WebhookSecret) $true }

# --- 4. Webhook ---
Write-Host "Creating webhook '$WebhookName'..." -ForegroundColor Cyan
$expiry = (Get-Date).AddYears($WebhookExpiryYears)
$webhook = New-AzAutomationWebhook -ResourceGroupName $ResourceGroupName -AutomationAccountName $AutomationAccountName `
    -Name $WebhookName -RunbookName $RunbookName -IsEnabled $true -ExpiryTime $expiry -Force

Write-Host "`n============================================================" -ForegroundColor Green
Write-Host " Deployed. Paste this webhook URL into Read.AI (meeting_end):" -ForegroundColor Green
Write-Host "============================================================" -ForegroundColor Green
Write-Host $webhook.WebhookURI -ForegroundColor Yellow
Write-Host "`n(The URL is shown only once. Save it now.)" -ForegroundColor DarkGray
