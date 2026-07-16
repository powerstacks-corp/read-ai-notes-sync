#requires -Version 7.0
<#
.SYNOPSIS
    One-time backfill that replays historical Read.AI meetings through the Automation
    runbook webhook, so the runbook writes the OneNote pages. No interactive Graph
    sign-in is needed here (the runbook already holds the delegated token).

.DESCRIPTION
    Pulls meetings from the Read.AI REST API since -Since (verbatim, server-side) and
    POSTs each as a synthetic meeting_end event to the runbook's webhook URL. Because
    the runbook dedups by page title, re-runs are safe.

    This is the "no OneNote sign-in" backfill option. The alternative, Invoke-Backfill.ps1,
    writes to Graph directly but needs its own delegated browser sign-in.

    Getting -ReadAiToken (Read.AI's API is OAuth-only, no static keys):
      1. Register a client once:
           POST https://api.read.ai/oauth/register  (see README "Backfill")
      2. Browser sign-in at https://api.read.ai/oauth/ui -> Allow -> copy the code + code_verifier.
      3. Exchange for a token:
           POST https://authn.read.ai/oauth2/token  (grant_type=authorization_code)
         The access_token is valid ~10 minutes, which is plenty: only the pull uses it.

    Notes:
      - The Automation webhook is rate-limited; this paces posts and backs off on HTTP 429.
      - Signature: these posts are unsigned, so if READAI_WEBHOOK_SECRET is set the runbook
        logs a signature-mismatch warning but still writes (unless READAI_REQUIRE_SIG=true).

.PARAMETER ReadAiToken
    A Read.AI REST API access token (Bearer).

.PARAMETER WebhookUrl
    The Automation runbook webhook URL (from the runbook's "Add webhook").

.PARAMETER Since
    Only replay meetings started on/after this date. Default: 12 months ago.
    For an initial import, pass e.g. -Since 2026-01-01.

.PARAMETER DelaySeconds
    Base delay between posts (default 4). Raise it if you still see 429s.

.EXAMPLE
    ./Push-BackfillViaWebhook.ps1 -ReadAiToken $tok.access_token `
        -WebhookUrl 'https://<id>.webhook.<region>.azure-automation.net/webhooks?token=...' `
        -Since 2026-01-01
#>
param(
    [Parameter(Mandatory)][string]$ReadAiToken,
    [Parameter(Mandatory)][string]$WebhookUrl,
    [datetime]$Since = (Get-Date).AddMonths(-12),
    [int]$DelaySeconds = 4
)

$ErrorActionPreference = 'Stop'
Import-Module "$PSScriptRoot/../module/ReadAiNotes/ReadAiNotes.psm1" -Force

$meetings = @(Get-ReadAiMeetings -Token $ReadAiToken -Since $Since)
$withSum  = @($meetings | Where-Object { $_.summary }).Count
Write-Host ("Pulled {0} meeting(s) since {1:yyyy-MM-dd}; {2} have summaries." -f $meetings.Count, $Since, $withSum) -ForegroundColor Cyan

# Completed, non-live, oldest-first.
$meetings = @($meetings |
    Where-Object { $_.end_time_ms -and [int64]$_.end_time_ms -gt 0 -and -not $_.live_enabled } |
    Sort-Object { [int64]$_.start_time_ms })
Write-Host ("Posting {0} completed meeting(s) to the webhook..." -f $meetings.Count) -ForegroundColor Cyan

$posted = 0; $failed = 0
foreach ($m in $meetings) {
    $m | Add-Member -NotePropertyName trigger -NotePropertyValue 'meeting_end' -Force
    $body = $m | ConvertTo-Json -Depth 20
    $ok = $false
    for ($attempt = 1; $attempt -le 6 -and -not $ok; $attempt++) {
        try {
            Invoke-RestMethod -Method Post -Uri $WebhookUrl -Body $body -ContentType 'application/json' | Out-Null
            $ok = $true
        } catch {
            $sc = $null; try { $sc = [int]$_.Exception.Response.StatusCode } catch { }
            if ($sc -eq 429) {
                Write-Host ("     429 rate-limited, waiting 30s (attempt {0}/6)..." -f $attempt) -ForegroundColor DarkYellow
                Start-Sleep -Seconds 30
            } else {
                Write-Host ("  ! FAILED {0}: {1}" -f $m.title, $_.Exception.Message) -ForegroundColor Yellow
                break
            }
        }
    }
    if ($ok) { $posted++; Write-Host ("  -> {0}" -f $m.title) } else { $failed++ }
    Start-Sleep -Seconds $DelaySeconds
}
Write-Host ("Done. posted={0} failed={1}. The runbook writes the pages (watch the notebook)." -f $posted, $failed) -ForegroundColor Green
