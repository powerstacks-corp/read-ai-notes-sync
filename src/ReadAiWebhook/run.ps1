using namespace System.Net
param($Request, $TriggerMetadata)

Import-Module "$PSScriptRoot/../Modules/ReadAiNotes.psm1" -Force

function Send-Result([int]$Status, $Body) {
    Push-OutputBinding -Name Response -Value ([HttpResponseContext]@{
        StatusCode = $Status
        Headers    = @{ 'Content-Type' = 'application/json' }
        Body       = ($Body | ConvertTo-Json -Depth 5 -Compress)
    })
}

# --- 1. Verify the Read.AI signature over the raw body ---
$raw = [string]$Request.RawBody
$sig = $Request.Headers['x-read-signature']
if (-not (Test-ReadAiSignature -RawBody $raw -Signature $sig -SigningKey $env:READAI_SIGNING_KEY)) {
    Write-Warning 'Read.AI signature verification failed.'
    Send-Result 401 @{ ok = $false; error = 'invalid signature' }
    return
}

# --- 2. Parse; ignore anything that is not a completed meeting ---
try { $meeting = $raw | ConvertFrom-Json -ErrorAction Stop }
catch { Send-Result 400 @{ ok = $false; error = 'invalid json' }; return }

if ($meeting.trigger -ne 'meeting_end') {
    Send-Result 200 @{ ok = $true; skipped = "$($meeting.trigger)" }   # meeting_start etc.
    return
}

# --- 3. Required settings ---
$cfg = @{}
foreach ($k in 'TENANT_ID','CLIENT_ID','CLIENT_SECRET','GROUP_ID','NOTEBOOK_ID') {
    $v = [Environment]::GetEnvironmentVariable($k)
    if ([string]::IsNullOrWhiteSpace($v)) {
        Write-Error "Missing app setting: $k"
        Send-Result 500 @{ ok = $false; error = "missing setting $k" }
        return
    }
    $cfg[$k] = $v
}
$internalDomains = @()
if ($env:INTERNAL_DOMAINS) {
    $internalDomains = $env:INTERNAL_DOMAINS.Split(',') | ForEach-Object { $_.Trim() } | Where-Object { $_ }
}
$consumerDomains = @()
if ($env:CONSUMER_DOMAINS) {
    $consumerDomains = $env:CONSUMER_DOMAINS.Split(',') | ForEach-Object { $_.Trim() } | Where-Object { $_ }
}

# --- 4. Derive the customer (section) and the page title ---
$customer = Resolve-Customer -Participants $meeting.participants -InternalDomains $internalDomains -ConsumerDomains $consumerDomains
$title    = Get-MeetingPageTitle $meeting

# --- 5. Write to OneNote (idempotent: skip if the page already exists) ---
try {
    $token     = Get-GraphToken -TenantId $cfg.TENANT_ID -ClientId $cfg.CLIENT_ID -ClientSecret $cfg.CLIENT_SECRET
    $sectionId = Get-OrCreateSection -Token $token -GroupId $cfg.GROUP_ID -NotebookId $cfg.NOTEBOOK_ID -DisplayName $customer.Section

    $existing = Find-ExistingPage -Token $token -GroupId $cfg.GROUP_ID -SectionId $sectionId -Title $title
    if ($existing) {
        Send-Result 200 @{ ok = $true; deduped = $true; section = $customer.Section; pageId = $existing }
        return
    }

    $html   = ConvertTo-MeetingHtml -Meeting $meeting -CustomerLabel $customer.Section
    $pageId = New-OneNotePage -Token $token -GroupId $cfg.GROUP_ID -SectionId $sectionId -Html $html
    Write-Host "Synced '$title' to section '$($customer.Section)' (page $pageId)."
    Send-Result 200 @{ ok = $true; created = $true; section = $customer.Section; pageId = $pageId }
}
catch {
    Write-Error "OneNote sync failed: $($_.Exception.Message)"
    Send-Result 502 @{ ok = $false; error = $_.Exception.Message }
}
