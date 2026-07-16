# ReadAiNotes.psm1
# Helpers for the Read.AI -> OneNote sync (Azure Automation runbook, pull model).
# Pure helpers (customer derivation, HTML rendering) are unit-testable offline;
# the Graph/OneNote and Read.AI helpers do live I/O via Invoke-RestMethod.
#
# Strict mode is intentionally OFF: API JSON has optional fields, and property
# access on absent members should return $null rather than throw.

# --- Two-label public suffixes so guildgroup.com.au -> Guildgroup. ---
$script:TwoLabelTlds = @(
    'com.au','net.au','org.au','co.uk','org.uk','co.nz','com.br','co.za','com.mx','co.in','com.sg'
)

# --- Free / consumer email providers: never a "customer". Extend at runtime
#     with the CONSUMER_DOMAINS setting. ---
$script:DefaultConsumerDomains = @(
    'gmail.com','googlemail.com','outlook.com','outlook.co.uk','hotmail.com','hotmail.co.uk',
    'live.com','msn.com','yahoo.com','yahoo.co.uk','ymail.com','icloud.com','me.com','mac.com',
    'aol.com','proton.me','protonmail.com','pm.me','gmx.com','mail.com','zoho.com','yandex.com',
    'qq.com','163.com'
)

# =====================  Customer / section derivation  =======================

function Get-OrgNameFromDomain {
    param([Parameter(Mandatory)][string]$Domain)
    $d = $Domain.Trim().ToLowerInvariant()
    if (-not $d) { return 'Unknown' }
    $labels = $d.Split('.') | Where-Object { $_ }
    if ($labels.Count -le 1) { return (Format-SectionName $labels[0]) }
    $lastTwo = ($labels[-2..-1] -join '.')
    if ($script:TwoLabelTlds -contains $lastTwo) { $core = $labels[0..($labels.Count - 3)] }
    else { $core = $labels[0..($labels.Count - 2)] }
    if (-not $core -or $core.Count -eq 0) { $core = @($labels[0]) }
    return (Format-SectionName $core[-1])
}

function Format-SectionName {
    # OneNote section names cannot contain ? * \ / : < > | & # '' % ~ (max 50 chars).
    param([string]$Name)
    if (-not $Name) { return 'Unknown' }
    $clean = ($Name -replace '[?*\\/:<>|&#''%~]', ' ').Trim()
    if (-not $clean) { return 'Unknown' }
    $ti = (Get-Culture).TextInfo
    $clean = $ti.ToTitleCase($clean.ToLowerInvariant())
    if ($clean.Length -gt 50) { $clean = $clean.Substring(0, 50).Trim() }
    return $clean
}

function Resolve-Customer {
    param(
        [object[]]$Participants,
        [string[]]$InternalDomains = @(),
        [string[]]$ConsumerDomains = @()
    )
    $internal = @($InternalDomains | ForEach-Object { $_.Trim().ToLowerInvariant() } | Where-Object { $_ })
    $consumer = @($script:DefaultConsumerDomains + (
        $ConsumerDomains | ForEach-Object { $_.Trim().ToLowerInvariant() } | Where-Object { $_ }
    )) | Select-Object -Unique

    $extDomains = @()
    foreach ($p in ($Participants | Where-Object { $_ })) {
        $email = $p.email
        if (-not $email) { continue }
        $at = $email.IndexOf('@')
        if ($at -lt 0) { continue }
        $dom = $email.Substring($at + 1).Trim().ToLowerInvariant()
        if (-not $dom) { continue }
        if ($internal -contains $dom) { continue }
        if ($consumer -contains $dom) { continue }
        $extDomains += $dom
    }
    if ($extDomains.Count -eq 0) { return @{ Section = 'Internal'; IsInternal = $true; Domain = $null } }
    $top = $extDomains | Group-Object | Sort-Object Count, Name -Descending | Select-Object -First 1
    return @{ Section = (Get-OrgNameFromDomain $top.Name); IsInternal = $false; Domain = $top.Name }
}

# ==========================  Meeting field helpers  ==========================
# Read.AI's REST API uses `id` + `start_time_ms`; the webhook used `session_id` +
# ISO `start_time`. These tolerate either shape.

function Get-MeetingId {
    param($Meeting)
    if ($Meeting.id) { return "$($Meeting.id)" }
    if ($Meeting.session_id) { return "$($Meeting.session_id)" }
    return $null
}

function Get-MeetingStartIso {
    param($Meeting)
    if ($Meeting.start_time) { try { return ([datetime]$Meeting.start_time).ToUniversalTime().ToString('o') } catch { } }
    if ($Meeting.start_time_ms) {
        try { return ([DateTimeOffset]::FromUnixTimeMilliseconds([int64]$Meeting.start_time_ms)).UtcDateTime.ToString('o') } catch { }
    }
    return $null
}

function Get-MeetingPageTitle {
    param([Parameter(Mandatory)]$Meeting)
    $title = if ($Meeting.title) { $Meeting.title } else { 'Untitled meeting' }
    $iso = Get-MeetingStartIso $Meeting          # already normalized to UTC
    if ($iso) { return "$title ($($iso.Substring(0, 10)))" }   # UTC date, timezone-stable
    return $title
}

# ==============================  Microsoft Graph  ============================

function Get-GraphTokenMI {
    <#
      Managed-identity access token for Microsoft Graph, for Azure Automation /
      App Service (uses the IDENTITY_ENDPOINT + IDENTITY_HEADER protocol). Pass
      -ClientId for a user-assigned identity. If the endpoint env vars are absent
      (e.g. a bare local run), the caller should fall back to Connect-AzAccount
      -Identity or a client-secret/cert token.
    #>
    param([string]$ClientId)
    $endpoint = $env:IDENTITY_ENDPOINT
    $header   = $env:IDENTITY_HEADER
    if (-not $endpoint -or -not $header) {
        throw "No managed-identity endpoint (IDENTITY_ENDPOINT/IDENTITY_HEADER not set). Use Connect-AzAccount -Identity, or a secret/cert for local runs."
    }
    $uri = "$endpoint`?resource=https://graph.microsoft.com&api-version=2019-08-01"
    if ($ClientId) { $uri += "&client_id=$ClientId" }
    $resp = Invoke-RestMethod -Method Get -Uri $uri -Headers @{ 'X-IDENTITY-HEADER' = $header } -ErrorAction Stop
    return $resp.access_token
}

function Get-GraphTokenSecret {
    # Client-secret token, handy for local testing without a managed identity.
    param(
        [Parameter(Mandatory)][string]$TenantId,
        [Parameter(Mandatory)][string]$ClientId,
        [Parameter(Mandatory)][string]$ClientSecret
    )
    $body = @{ client_id = $ClientId; client_secret = $ClientSecret
        scope = 'https://graph.microsoft.com/.default'; grant_type = 'client_credentials' }
    (Invoke-RestMethod -Method Post -Uri "https://login.microsoftonline.com/$TenantId/oauth2/v2.0/token" `
        -Body $body -ContentType 'application/x-www-form-urlencoded' -ErrorAction Stop).access_token
}

function Invoke-Graph {
    param(
        [Parameter(Mandatory)][string]$Token,
        [Parameter(Mandatory)][string]$Method,
        [Parameter(Mandatory)][string]$Uri,
        $Body,
        [string]$ContentType = 'application/json'
    )
    $params = @{ Method = $Method; Uri = $Uri; Headers = @{ Authorization = "Bearer $Token" }; ErrorAction = 'Stop' }
    if ($PSBoundParameters.ContainsKey('Body') -and $null -ne $Body) {
        $params.ContentType = $ContentType
        $params.Body = if ($ContentType -eq 'application/json' -and $Body -isnot [string]) { $Body | ConvertTo-Json -Depth 10 } else { $Body }
    }
    return Invoke-RestMethod @params
}

function Get-OrCreateSection {
    param(
        [Parameter(Mandatory)][string]$Token,
        [Parameter(Mandatory)][string]$GroupId,
        [Parameter(Mandatory)][string]$NotebookId,
        [Parameter(Mandatory)][string]$DisplayName
    )
    $base = "https://graph.microsoft.com/v1.0/groups/$GroupId/onenote"
    $escaped = [Uri]::EscapeDataString($DisplayName)
    $found = Invoke-Graph -Token $Token -Method Get -Uri "$base/notebooks/$NotebookId/sections?`$filter=displayName eq '$escaped'"
    if ($found.value -and $found.value.Count -gt 0) { return $found.value[0].id }
    (Invoke-Graph -Token $Token -Method Post -Uri "$base/notebooks/$NotebookId/sections" -Body @{ displayName = $DisplayName }).id
}

function Find-ExistingPage {
    param(
        [Parameter(Mandatory)][string]$Token,
        [Parameter(Mandatory)][string]$GroupId,
        [Parameter(Mandatory)][string]$SectionId,
        [Parameter(Mandatory)][string]$Title
    )
    $base = "https://graph.microsoft.com/v1.0/groups/$GroupId/onenote"
    $escaped = [Uri]::EscapeDataString($Title)
    $pages = Invoke-Graph -Token $Token -Method Get `
        -Uri "$base/sections/$SectionId/pages?`$select=id,title&`$filter=title eq '$escaped'&`$top=1"
    if ($pages.value -and $pages.value.Count -gt 0) { return $pages.value[0].id }
    return $null
}

function New-OneNotePage {
    param(
        [Parameter(Mandatory)][string]$Token,
        [Parameter(Mandatory)][string]$GroupId,
        [Parameter(Mandatory)][string]$SectionId,
        [Parameter(Mandatory)][string]$Html
    )
    $base = "https://graph.microsoft.com/v1.0/groups/$GroupId/onenote"
    (Invoke-Graph -Token $Token -Method Post -Uri "$base/sections/$SectionId/pages" -Body $Html -ContentType 'application/xhtml+xml').id
}

# ==============================  Read.AI REST API  ===========================

function Get-ReadAiMeetings {
    <#
      Lists meetings (newest first), optionally on/after -Since, paging on the
      `cursor` (set to the last meeting id) until has_more is false or -MaxPages is
      reached. Matches the documented /v1/meetings query shape:
        start_time_ms.gte = epoch-ms integer lower bound
        expand[]=<field>  = repeated, bracketed
        cursor            = last object id from the prior page
        limit             = max 10 (API cap)
      Expansions come back inline, so no per-meeting detail call is needed.
    #>
    param(
        [Parameter(Mandatory)][string]$Token,
        [datetime]$Since,
        [string]$Base = 'https://api.read.ai/v1',
        [int]$Limit = 10,
        [string[]]$Expand = @('summary','action_items','key_questions','topics','chapter_summaries'),
        [int]$MaxPages = 400
    )
    $headers  = @{ Authorization = "Bearer $Token"; Accept = 'application/json' }
    $expandQs = ($Expand | ForEach-Object { "expand[]=$_" }) -join '&'
    $sinceMs  = 0
    if ($PSBoundParameters.ContainsKey('Since') -and $Since) {
        $sinceMs = ([DateTimeOffset]$Since.ToUniversalTime()).ToUnixTimeMilliseconds()
    }
    $all = @(); $cursor = $null; $page = 0
    do {
        $uri = "$Base/meetings?limit=$Limit"
        if ($sinceMs -gt 0) { $uri += "&start_time_ms.gte=$sinceMs" }
        if ($expandQs)      { $uri += "&$expandQs" }
        if ($cursor)        { $uri += "&cursor=$cursor" }
        $resp = Invoke-RestMethod -Method Get -Uri $uri -Headers $headers -ErrorAction Stop
        $batch = @($resp.data)
        $all += $batch
        $page++
        $cursor = if ($batch.Count -gt 0) { $batch[-1].id } else { $null }
    } while ($resp.has_more -and $cursor -and $page -lt $MaxPages)
    return $all
}

function Get-ReadAiMeeting {
    param(
        [Parameter(Mandatory)][string]$Token,
        [Parameter(Mandatory)][string]$Id,
        [string]$Base = 'https://api.read.ai/v1',
        [string[]]$Expand = @('summary','action_items','key_questions','topics','chapter_summaries')
    )
    $headers = @{ Authorization = "Bearer $Token"; Accept = 'application/json' }
    $q = ($Expand | ForEach-Object { "expand[]=$_" }) -join '&'
    Invoke-RestMethod -Method Get -Uri "$Base/meetings/$Id`?$q" -Headers $headers -ErrorAction Stop
}

# ================================  Rendering  ================================

function HtmlEncode { param([string]$s) if ($null -eq $s) { return '' } [System.Net.WebUtility]::HtmlEncode($s) }

function ConvertTo-MeetingHtml {
    param(
        [Parameter(Mandatory)]$Meeting,
        [string]$CustomerLabel
    )
    $title   = Get-MeetingPageTitle $Meeting
    $iso     = Get-MeetingStartIso $Meeting
    $created = if ($iso) { $iso } else { (Get-Date).ToUniversalTime().ToString('o') }

    $sb = [System.Text.StringBuilder]::new()
    [void]$sb.Append("<!DOCTYPE html><html><head><title>$(HtmlEncode $title)</title>")
    [void]$sb.Append("<meta name='created' content='$(HtmlEncode $created)'/></head><body style='font-family:Calibri'>")

    $when = ''
    if ($iso) { try { $when = ([datetimeoffset]::Parse($iso)).UtcDateTime.ToString('f') + ' UTC' } catch { } }
    $platform  = if ($Meeting.platform) { $Meeting.platform } else { '' }
    $ownerName = if ($Meeting.owner -and $Meeting.owner.name) { $Meeting.owner.name } else { '' }
    [void]$sb.Append("<p><b>Customer:</b> $(HtmlEncode $CustomerLabel)")
    if ($when)      { [void]$sb.Append(" &nbsp;|&nbsp; <b>When:</b> $(HtmlEncode $when)") }
    if ($platform)  { [void]$sb.Append(" &nbsp;|&nbsp; <b>Platform:</b> $(HtmlEncode $platform)") }
    if ($ownerName) { [void]$sb.Append(" &nbsp;|&nbsp; <b>Host:</b> $(HtmlEncode $ownerName)") }
    [void]$sb.Append("</p>")

    if ($Meeting.report_url) { [void]$sb.Append("<p><a href='$(HtmlEncode $Meeting.report_url)'>Open full report in Read.AI</a></p>") }

    $names = @()
    foreach ($p in ($Meeting.participants | Where-Object { $_ })) {
        $n = if ($p.name) { $p.name } elseif ($p.email) { $p.email } else { $null }
        if ($n) { $names += $n }
    }
    if ($names.Count -gt 0) { [void]$sb.Append("<p><b>Participants:</b> $(HtmlEncode ($names -join ', '))</p>") }

    if ($Meeting.summary) { [void]$sb.Append("<h2>Summary</h2><p>$(HtmlEncode $Meeting.summary)</p>") }

    Add-BulletSection -Sb $sb -Heading 'Action items' -Items $Meeting.action_items
    Add-BulletSection -Sb $sb -Heading 'Key questions' -Items $Meeting.key_questions
    Add-BulletSection -Sb $sb -Heading 'Topics'        -Items $Meeting.topics

    if ($Meeting.chapter_summaries -and $Meeting.chapter_summaries.Count -gt 0) {
        [void]$sb.Append("<h2>Chapters</h2>")
        foreach ($c in $Meeting.chapter_summaries) {
            if ($c.title)      { [void]$sb.Append("<h3>$(HtmlEncode $c.title)</h3>") }
            if ($c.description) { [void]$sb.Append("<p>$(HtmlEncode $c.description)</p>") }
        }
    }

    [void]$sb.Append("<p style='color:#888;font-size:9pt'>Synced from Read.AI &middot; meeting $(HtmlEncode (Get-MeetingId $Meeting))</p>")
    [void]$sb.Append("</body></html>")
    return $sb.ToString()
}

function Add-BulletSection {
    param($Sb, [string]$Heading, $Items)
    $vals = @()
    foreach ($i in ($Items | Where-Object { $_ })) {
        $t = if ($i -is [string]) { $i } elseif ($i.text) { $i.text } else { $null }
        if ($t) { $vals += $t }
    }
    if ($vals.Count -eq 0) { return }
    [void]$Sb.Append("<h2>$(HtmlEncode $Heading)</h2><ul>")
    foreach ($v in $vals) { [void]$Sb.Append("<li>$(HtmlEncode $v)</li>") }
    [void]$Sb.Append("</ul>")
}

Export-ModuleMember -Function Get-OrgNameFromDomain, Format-SectionName, Resolve-Customer,
    Get-MeetingId, Get-MeetingStartIso, Get-MeetingPageTitle,
    Get-GraphTokenMI, Get-GraphTokenSecret, Invoke-Graph, Get-OrCreateSection, Find-ExistingPage, New-OneNotePage,
    Get-ReadAiMeetings, Get-ReadAiMeeting, ConvertTo-MeetingHtml
