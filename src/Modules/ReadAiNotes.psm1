# ReadAiNotes.psm1
# Helper functions for the Read.AI -> OneNote webhook Function.
# Pure helpers (customer derivation, HTML rendering, signature) are unit-testable
# offline; the Graph/OneNote helpers do live I/O via Invoke-RestMethod.

# Strict mode is intentionally OFF: webhook JSON has optional fields, and property
# access on absent members should return $null rather than throw.

# --- Two-label public suffixes we treat as part of the TLD when deriving a
#     customer name from an email domain (so guildgroup.com.au -> Guildgroup). ---
$script:TwoLabelTlds = @(
    'com.au','net.au','org.au','co.uk','org.uk','co.nz','com.br','co.za','com.mx','co.in','com.sg'
)

# --- Free / consumer email providers. A meeting whose only external attendees
#     use one of these does not identify a customer, so it falls to the Internal
#     section instead of spawning a junk section like "Gmail". Extend at runtime
#     with the CONSUMER_DOMAINS app setting. ---
$script:DefaultConsumerDomains = @(
    'gmail.com','googlemail.com','outlook.com','outlook.co.uk','hotmail.com','hotmail.co.uk',
    'live.com','msn.com','yahoo.com','yahoo.co.uk','ymail.com','icloud.com','me.com','mac.com',
    'aol.com','proton.me','protonmail.com','pm.me','gmx.com','mail.com','zoho.com','yandex.com',
    'qq.com','163.com'
)

function Get-OrgNameFromDomain {
    <#
      contoso.com          -> Contoso
      guildgroup.com.au    -> Guildgroup
      sub.contoso.co.uk    -> Contoso
    #>
    param([Parameter(Mandatory)][string]$Domain)

    $d = $Domain.Trim().ToLowerInvariant()
    if (-not $d) { return 'Unknown' }
    $labels = $d.Split('.') | Where-Object { $_ }
    if ($labels.Count -le 1) { return (Format-SectionName $labels[0]) }

    # Drop a trailing two-label TLD if present, else the single TLD.
    $lastTwo = ($labels[-2..-1] -join '.')
    if ($script:TwoLabelTlds -contains $lastTwo) {
        $core = $labels[0..($labels.Count - 3)]
    } else {
        $core = $labels[0..($labels.Count - 2)]
    }
    if (-not $core -or $core.Count -eq 0) { $core = @($labels[0]) }
    # The registrable label is the last remaining one (drops sub-domains).
    return (Format-SectionName $core[-1])
}

function Format-SectionName {
    # OneNote section names cannot contain ? * \ / : < > | & # '' % ~ and are
    # capped at 50 chars. Title-case a single label for display.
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
    <#
      Returns @{ Section = <string>; IsInternal = <bool>; Domain = <string> }.
      The customer is the external attendee's email domain. "External" = a domain
      not in -InternalDomains. No external attendee -> the "Internal" section.
    #>
    param(
        [object[]]$Participants,
        [string[]]$InternalDomains = @(),
        [string[]]$ConsumerDomains = @()   # merged with the built-in free-provider list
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
        if ($consumer -contains $dom) { continue }   # free provider is not a customer
        $extDomains += $dom
    }

    if ($extDomains.Count -eq 0) {
        return @{ Section = 'Internal'; IsInternal = $true; Domain = $null }
    }

    # Most frequent external domain wins (handles multi-guest meetings).
    $top = $extDomains | Group-Object | Sort-Object Count, Name -Descending | Select-Object -First 1
    $domain = $top.Name
    return @{ Section = (Get-OrgNameFromDomain $domain); IsInternal = $false; Domain = $domain }
}

function Test-ReadAiSignature {
    <#
      Verifies the X-Read-Signature header as HMAC-SHA256(signingKey, rawBody),
      hex-encoded. Accepts an optional "sha256=" prefix. Returns $true when the
      signature matches (or when no signing key is configured -> dev mode).
      NOTE: confirm the exact scheme against Read.AI's webhook-security docs; the
      HMAC-SHA256 hex form is the common one.
    #>
    param(
        [string]$RawBody,
        [string]$Signature,
        [string]$SigningKey
    )
    if ([string]::IsNullOrWhiteSpace($SigningKey)) { return $true }      # dev mode
    if ([string]::IsNullOrWhiteSpace($Signature))  { return $false }

    $sig = $Signature.Trim()
    if ($sig.StartsWith('sha256=')) { $sig = $sig.Substring(7) }

    $hmac = [System.Security.Cryptography.HMACSHA256]::new([Text.Encoding]::UTF8.GetBytes($SigningKey))
    try {
        $hash = $hmac.ComputeHash([Text.Encoding]::UTF8.GetBytes($RawBody))
    } finally { $hmac.Dispose() }
    $computed = -join ($hash | ForEach-Object { $_.ToString('x2') })

    # Constant-time-ish compare.
    if ($computed.Length -ne $sig.Length) { return $false }
    $diff = 0
    for ($i = 0; $i -lt $computed.Length; $i++) {
        $diff = $diff -bor ([int][char]$computed[$i] -bxor [int][char]($sig.ToLowerInvariant()[$i]))
    }
    return ($diff -eq 0)
}

function Get-GraphToken {
    param(
        [Parameter(Mandatory)][string]$TenantId,
        [Parameter(Mandatory)][string]$ClientId,
        [Parameter(Mandatory)][string]$ClientSecret
    )
    $body = @{
        client_id     = $ClientId
        client_secret = $ClientSecret
        scope         = 'https://graph.microsoft.com/.default'
        grant_type    = 'client_credentials'
    }
    $resp = Invoke-RestMethod -Method Post -Uri "https://login.microsoftonline.com/$TenantId/oauth2/v2.0/token" `
        -Body $body -ContentType 'application/x-www-form-urlencoded' -ErrorAction Stop
    return $resp.access_token
}

function Invoke-Graph {
    param(
        [Parameter(Mandatory)][string]$Token,
        [Parameter(Mandatory)][string]$Method,
        [Parameter(Mandatory)][string]$Uri,
        $Body,
        [string]$ContentType = 'application/json'
    )
    $headers = @{ Authorization = "Bearer $Token" }
    $params = @{ Method = $Method; Uri = $Uri; Headers = $headers; ErrorAction = 'Stop' }
    if ($PSBoundParameters.ContainsKey('Body') -and $null -ne $Body) {
        $params.ContentType = $ContentType
        $params.Body = if ($ContentType -eq 'application/json' -and $Body -isnot [string]) {
            $Body | ConvertTo-Json -Depth 10
        } else { $Body }
    }
    return Invoke-RestMethod @params
}

function Get-OrCreateSection {
    <# Returns the sectionId for $DisplayName under the group notebook, creating it if needed. #>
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

    $created = Invoke-Graph -Token $Token -Method Post -Uri "$base/notebooks/$NotebookId/sections" `
        -Body @{ displayName = $DisplayName }
    return $created.id
}

function Find-ExistingPage {
    <# Returns the pageId of an existing page in the section with an exact title match, or $null. #>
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
    $created = Invoke-Graph -Token $Token -Method Post -Uri "$base/sections/$SectionId/pages" `
        -Body $Html -ContentType 'application/xhtml+xml'
    return $created.id
}

function Get-MeetingPageTitle {
    param([Parameter(Mandatory)]$Meeting)
    $title = if ($Meeting.title) { $Meeting.title } else { 'Untitled meeting' }
    $date = ''
    if ($Meeting.start_time) {
        try { $date = ([datetime]$Meeting.start_time).ToString('yyyy-MM-dd') } catch { }
    }
    if ($date) { return "$title ($date)" } else { return $title }
}

function HtmlEncode { param([string]$s) if ($null -eq $s) { return '' } [System.Net.WebUtility]::HtmlEncode($s) }

function ConvertTo-MeetingHtml {
    <# Renders a meeting_end payload as an XHTML OneNote page (transcript excluded;
       a link to the full Read.AI report is included instead). #>
    param(
        [Parameter(Mandatory)]$Meeting,
        [string]$CustomerLabel
    )
    $title = Get-MeetingPageTitle $Meeting
    $created = if ($Meeting.start_time) { $Meeting.start_time } else { (Get-Date).ToUniversalTime().ToString('o') }

    $sb = [System.Text.StringBuilder]::new()
    [void]$sb.Append("<!DOCTYPE html><html><head><title>$(HtmlEncode $title)</title>")
    [void]$sb.Append("<meta name='created' content='$(HtmlEncode $created)'/></head><body style='font-family:Calibri'>")

    # Meta line
    $when = ''
    try { if ($Meeting.start_time) { $when = ([datetime]$Meeting.start_time).ToString('f') } } catch { }
    $platform = if ($Meeting.platform) { $Meeting.platform } else { '' }
    $ownerName = if ($Meeting.owner -and $Meeting.owner.name) { $Meeting.owner.name } else { '' }
    [void]$sb.Append("<p><b>Customer:</b> $(HtmlEncode $CustomerLabel)")
    if ($when)      { [void]$sb.Append(" &nbsp;|&nbsp; <b>When:</b> $(HtmlEncode $when)") }
    if ($platform)  { [void]$sb.Append(" &nbsp;|&nbsp; <b>Platform:</b> $(HtmlEncode $platform)") }
    if ($ownerName) { [void]$sb.Append(" &nbsp;|&nbsp; <b>Host:</b> $(HtmlEncode $ownerName)") }
    [void]$sb.Append("</p>")

    if ($Meeting.report_url) {
        [void]$sb.Append("<p><a href='$(HtmlEncode $Meeting.report_url)'>Open full report in Read.AI</a></p>")
    }

    # Participants
    $names = @()
    foreach ($p in ($Meeting.participants | Where-Object { $_ })) {
        $n = if ($p.name) { $p.name } elseif ($p.email) { $p.email } else { $null }
        if ($n) { $names += $n }
    }
    if ($names.Count -gt 0) {
        [void]$sb.Append("<p><b>Participants:</b> $(HtmlEncode ($names -join ', '))</p>")
    }

    if ($Meeting.summary) {
        [void]$sb.Append("<h2>Summary</h2><p>$(HtmlEncode $Meeting.summary)</p>")
    }

    Add-BulletSection -Sb $sb -Heading 'Action items' -Items $Meeting.action_items
    Add-BulletSection -Sb $sb -Heading 'Key questions' -Items $Meeting.key_questions
    Add-BulletSection -Sb $sb -Heading 'Topics'        -Items $Meeting.topics

    if ($Meeting.chapter_summaries -and $Meeting.chapter_summaries.Count -gt 0) {
        [void]$sb.Append("<h2>Chapters</h2>")
        foreach ($c in $Meeting.chapter_summaries) {
            if ($c.title)       { [void]$sb.Append("<h3>$(HtmlEncode $c.title)</h3>") }
            if ($c.description)  { [void]$sb.Append("<p>$(HtmlEncode $c.description)</p>") }
        }
    }

    [void]$sb.Append("<p style='color:#888;font-size:9pt'>Synced from Read.AI &middot; session $(HtmlEncode $Meeting.session_id)</p>")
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
    Test-ReadAiSignature, Get-GraphToken, Invoke-Graph, Get-OrCreateSection, Find-ExistingPage,
    New-OneNotePage, Get-MeetingPageTitle, ConvertTo-MeetingHtml
