<#
.SYNOPSIS
    Read.AI -> OneNote sync. Runs as an Azure Automation runbook on a schedule
    (also runnable locally). Pulls meetings from the Read.AI REST API since the
    last watermark and writes one OneNote page per meeting, one section per
    customer, into the shared M365-group notebook. Idempotent.

.DESCRIPTION
    Auth to Microsoft Graph uses the Automation account's managed identity (no
    secret). Read.AI uses a REST API token stored as an encrypted Automation
    variable. State is a single Automation variable (the last-synced start time).

    Settings (Automation variables, or environment variables for local runs):
      GROUP_ID           M365 group object id (the shared notebook's group)
      NOTEBOOK_ID        the group's OneNote notebook id
      READAI_API_TOKEN   Read.AI REST API bearer token
      INTERNAL_DOMAINS   comma list, e.g. "powerstacks.com"
      CONSUMER_DOMAINS   optional extra free-provider domains to ignore
      READAI_API_BASE    optional, default https://api.read.ai/v1
      MI_CLIENT_ID       optional, for a user-assigned managed identity
      BACKFILL_DAYS      optional, default 365 (window used on the very first run)
    Watermark variable: READAI_WATERMARK_MS (managed by this runbook).

.NOTES
    First run with no watermark backfills the last BACKFILL_DAYS. Re-runs only
    process meetings newer than the watermark; the title-based dedup makes
    boundary re-processing a no-op.
#>
param()

$ErrorActionPreference = 'Stop'

# --- Module: the Automation module asset in the cloud, or the repo copy locally ---
if (Get-Module -ListAvailable -Name ReadAiNotes) {
    Import-Module ReadAiNotes -ErrorAction Stop
} else {
    Import-Module "$PSScriptRoot/../module/ReadAiNotes/ReadAiNotes.psm1" -Force -ErrorAction Stop
}

# --- Settings + state: Automation variables in the cloud, env vars locally ---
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
$script:WatermarkFile = Join-Path $PSScriptRoot '.watermark'
function Get-Watermark {
    try { return [long](Get-AutomationVariable -Name 'READAI_WATERMARK_MS' -ErrorAction Stop) } catch { }
    if (Test-Path $script:WatermarkFile) { return [long](Get-Content $script:WatermarkFile -Raw).Trim() }
    return 0
}
function Set-Watermark {
    param([long]$Ms)
    try { Set-AutomationVariable -Name 'READAI_WATERMARK_MS' -Value $Ms -ErrorAction Stop; return } catch { }
    Set-Content -Path $script:WatermarkFile -Value $Ms
}

$groupId    = Get-Setting 'GROUP_ID'
$notebookId = Get-Setting 'NOTEBOOK_ID'
$readAiToken = Get-Setting 'READAI_API_TOKEN'
$apiBase    = Get-Setting 'READAI_API_BASE' 'https://api.read.ai/v1'
$miClientId = Get-Setting 'MI_CLIENT_ID'
$backfillDays = [int](Get-Setting 'BACKFILL_DAYS' '365')
$internalDomains = @((Get-Setting 'INTERNAL_DOMAINS' '').Split(',') | ForEach-Object { $_.Trim() } | Where-Object { $_ })
$consumerDomains = @((Get-Setting 'CONSUMER_DOMAINS' '').Split(',') | ForEach-Object { $_.Trim() } | Where-Object { $_ })

foreach ($pair in @(@{n='GROUP_ID';v=$groupId}, @{n='NOTEBOOK_ID';v=$notebookId}, @{n='READAI_API_TOKEN';v=$readAiToken})) {
    if ([string]::IsNullOrWhiteSpace($pair.v)) { throw "Missing required setting: $($pair.n)" }
}

# --- Microsoft Graph token: managed identity first, with sensible fallbacks ---
function Get-GraphAccessToken {
    if ($env:IDENTITY_ENDPOINT -and $env:IDENTITY_HEADER) {
        return Get-GraphTokenMI -ClientId $miClientId
    }
    if (Get-Command Connect-AzAccount -ErrorAction SilentlyContinue) {
        if ($miClientId) { Connect-AzAccount -Identity -AccountId $miClientId | Out-Null } else { Connect-AzAccount -Identity | Out-Null }
        return (Get-AzAccessToken -ResourceUrl 'https://graph.microsoft.com').Token
    }
    # Local fallback: client secret.
    $tid = Get-Setting 'TENANT_ID'; $cid = Get-Setting 'CLIENT_ID'; $sec = Get-Setting 'CLIENT_SECRET'
    if ($tid -and $cid -and $sec) { return Get-GraphTokenSecret -TenantId $tid -ClientId $cid -ClientSecret $sec }
    throw "No way to obtain a Graph token (no managed identity, no Az module, no client secret)."
}

# --- Determine the window ---
$watermark = Get-Watermark
if ($watermark -le 0) {
    $sinceMs = [DateTimeOffset]::UtcNow.AddDays(-$backfillDays).ToUnixTimeMilliseconds()
    Write-Output "No watermark; backfilling the last $backfillDays day(s) (since $sinceMs)."
} else {
    $sinceMs = $watermark
    Write-Output "Syncing meetings since watermark $sinceMs."
}

$graphToken = Get-GraphAccessToken

# --- Pull, then write oldest-first so the watermark advances safely ---
$meetings = @(Get-ReadAiMeetings -Token $readAiToken -SinceMs $sinceMs -Base $apiBase)
# Only completed meetings (skip live/in-progress).
$meetings = @($meetings | Where-Object { $_.end_time_ms -and [int64]$_.end_time_ms -gt 0 })
$meetings = @($meetings | Sort-Object { [int64]$_.start_time_ms })

Write-Output "Found $($meetings.Count) completed meeting(s) to consider."
$created = 0; $skipped = 0; $failed = 0; $maxMs = $watermark

foreach ($m in $meetings) {
    $id = Get-MeetingId $m
    try {
        $full = Get-ReadAiMeeting -Token $readAiToken -Id $id -Base $apiBase
        $customer = Resolve-Customer -Participants $full.participants -InternalDomains $internalDomains -ConsumerDomains $consumerDomains
        $title = Get-MeetingPageTitle $full
        $sectionId = Get-OrCreateSection -Token $graphToken -GroupId $groupId -NotebookId $notebookId -DisplayName $customer.Section
        if (Find-ExistingPage -Token $graphToken -GroupId $groupId -SectionId $sectionId -Title $title) {
            $skipped++
        } else {
            $html = ConvertTo-MeetingHtml -Meeting $full -CustomerLabel $customer.Section
            New-OneNotePage -Token $graphToken -GroupId $groupId -SectionId $sectionId -Html $html | Out-Null
            $created++
            Write-Output "  + [$($customer.Section)] $title"
        }
        if ([int64]$m.start_time_ms -gt $maxMs) { $maxMs = [int64]$m.start_time_ms }
    } catch {
        $failed++
        Write-Warning "  ! meeting $id failed: $($_.Exception.Message)"
    }
}

# Advance the watermark only past meetings we actually processed without error.
if ($failed -eq 0 -and $maxMs -gt $watermark) { Set-Watermark -Ms $maxMs }

Write-Output "Done. created=$created skipped=$skipped failed=$failed watermark=$maxMs"
