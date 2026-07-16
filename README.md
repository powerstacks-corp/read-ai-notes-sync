# Read AI Notes Sync

Turn [Read.AI](https://www.read.ai) meeting reports into an organized, team-shared OneNote notebook,
automatically.

> **Status:** implemented as a webhook-triggered **Azure Automation runbook** (push model, no Read.AI
> token). Graph/OneNote writes use a **delegated refresh token** (OneNote no longer accepts app-only
> tokens). OneNote-only for now; Salesforce logging is a later phase.

## What it does

Read.AI captures meeting summaries, action items, topics, and transcripts. When a meeting ends, Read.AI
POSTs a self-contained report to an Azure Automation webhook. For each meeting the runbook:

- Writes a page into a shared **OneNote** notebook, one **section per customer** and one **page per
  meeting**.

Writes are **idempotent**: a page with the same title is skipped, so a duplicate or replayed webhook is a
no-op. This is **going-forward only**; backfilling historical meetings is a separate one-time step (see
below).

## Architecture

```text
Read.AI webhook  ──POST──►  Automation runbook webhook  ──►  Microsoft Graph / OneNote
 (self-contained             delegated refresh token          section per customer,
  meeting_end payload)       derives customer, writes page    page per meeting
```

- **Trigger:** an inbound **Automation webhook**. Read.AI authenticates *to us*: the unguessable webhook
  URL is the shared secret, optionally hardened with an `X-Read-Signature` HMAC check.
- **Source:** the Read.AI `meeting_end` webhook payload, which is **self-contained** (summary, action
  items, key questions, topics, chapters, participants). No callback to the Read.AI API is made.
- **Graph auth:** a **delegated (app + user) refresh token**. A public-client app registration is the
  "app"; a one-time sign-in is the "user". The runbook exchanges the refresh token for a short-lived
  access token each run and **persists the rotated token** back to its encrypted variable.

> **Why not a managed identity?** The Microsoft Graph OneNote API
> [no longer accepts app-only tokens](https://learn.microsoft.com/graph/api/resources/onenote-api-overview)
> (since 2025-03-31). A managed identity is inherently app-only, so it cannot write OneNote; a delegated
> token is required. The sign-in account's OneNote access is what the runbook uses.
>
> **Why push, not pull (for Read.AI)?** Read.AI's REST API is OAuth-only (10-minute access tokens, refresh
> tokens that rotate on every use) with no static key, a poor fit for an unattended polling job. The
> webhook avoids storing or refreshing any Read.AI credential.

## Customer matching

The **customer** for a meeting is the external attendee's **business email domain**
(`jdoe@contoso.com` maps to a section named "Contoso"). Rules:

- **Internal attendees** (domains in `INTERNAL_DOMAINS`) never define the customer.
- **Free / consumer providers** (gmail, outlook, hotmail, yahoo, icloud, and the like, plus anything
  in `CONSUMER_DOMAINS`) are ignored, so a personal-email guest never spawns a junk section such as
  "Gmail".
- A meeting with **no business external attendee** (only internal or consumer domains) goes to the
  **Internal** section.
- When several external companies attend, the most-represented domain wins.

### Salesforce matching (later phase)

When the Salesforce leg is added, a Salesforce miss must never create junk or block the OneNote write.
The cascade:

1. Match the attendee **email to a Contact (or Lead)** first, which is stronger than a domain guess.
2. Log the meeting as a Task/Event with **WhoId** = that Contact/Lead and **WhatId** = the Contact's
   Account when it has one.
3. **Contact but no Account** maps to logging against the Contact only. Do **not** create an Account.
4. **No contact, but the domain matches an Account** maps to logging against the Account.
5. **No match** maps to skipping Salesforce (still write the OneNote page); optionally list it for review.

Salesforce records are **never auto-created** from the sync by default. If account creation is ever
enabled, it is opt-in and business-domains-only.

## The shared notebook

The notebook lives in a **Microsoft 365 group**, which provides a SharePoint site and a group OneNote
notebook shared with its members by default. The setup script auto-creates a group (default
"Read.AI Meeting Notes") or reuses an existing one (`-UseExistingGroupId`).

## Repository layout

```text
module/ReadAiNotes/               PowerShell module (import as an Automation module asset)
  ReadAiNotes.psm1                customer derivation, Graph/OneNote, Read.AI client, HTML render
  ReadAiNotes.psd1
runbook/Sync-ReadAiNotes.ps1      the webhook runbook: parse payload -> OneNote page
setup/Setup-ReadAiNotesSync.ps1   one-time: create the shared group/notebook
setup/Register-DelegatedApp.ps1   one-time: create the public-client app registration
setup/Get-GraphRefreshToken.ps1   one-time: sign in, capture the delegated refresh token
setup/Deploy-Automation.ps1       one command: inline module + publish runbook + set vars + webhook
setup/Invoke-Backfill.ps1         one-time backfill: pull history -> write OneNote directly
setup/Push-BackfillViaWebhook.ps1 one-time backfill: pull history -> replay through the webhook
docs/                             Read.AI meeting_end webhook payload sample (field reference)
```

## Prerequisites

- An **Azure Automation account** (free tier is fine). No managed identity needed.
- Rights to **create an app registration** and **a Microsoft 365 group** (or have an admin do it).
- A **licensed account** to sign in as the sync identity: it must have a **SharePoint Online**
  service plan (e.g. Microsoft 365 Business Basic) and be an **owner/member of the group**, because the
  notebook lives in the group's SharePoint site. Your own account works to start.
- A **Read.AI workspace** whose meetings you want to sync (admin sees all members' meetings; the webhook
  should be created at the workspace level).
- **PowerShell 7.x** locally for the setup scripts.

## Setup and deploy

Free (Azure Automation free tier) and open source.

1. **Create the shared group + notebook** (needs `Microsoft.Graph.Authentication`). Prints
   `GROUP_ID` / `NOTEBOOK_ID`:

   ```powershell
   Install-Module Microsoft.Graph.Authentication -Scope CurrentUser
   ./setup/Setup-ReadAiNotesSync.ps1 -GroupDisplayName 'Read.AI Meeting Notes'
   #   or reuse a group: -UseExistingGroupId <group-object-id>
   ```

2. **Register the delegated app** and **capture a refresh token.** The account you sign in as in the
   second step is the identity the sync acts as, so its OneNote access must cover the group notebook (it
   needs a SharePoint-bearing license, e.g. Business Basic; adding it as a group owner is simplest):

   ```powershell
   ./setup/Register-DelegatedApp.ps1                 # prints GRAPH_CLIENT_ID / GRAPH_TENANT_ID
   ./setup/Get-GraphRefreshToken.ps1 -ClientId <GRAPH_CLIENT_ID> -TenantId <GRAPH_TENANT_ID>
   ```

3. **Import the module:** zip the `module/ReadAiNotes` folder and import it under the Automation
   account's **Shared Resources -> Modules** (runtime **PowerShell 7.x**).
4. **Create the runbook:** add a **PowerShell 7.x** runbook named `Sync-ReadAiNotes`, paste
   `runbook/Sync-ReadAiNotes.ps1`, and publish.
5. **Set Automation variables:** `GROUP_ID`, `NOTEBOOK_ID`, `INTERNAL_DOMAINS`, `GRAPH_TENANT_ID`,
   `GRAPH_CLIENT_ID`, and `GRAPH_REFRESH_TOKEN` (**encrypted**). Optional: `CONSUMER_DOMAINS`,
   `READAI_WEBHOOK_SECRET` (**encrypted**, to check `X-Read-Signature`). No Read.AI token is stored.
6. **Create the webhook:** on the runbook, **Add webhook** -> copy the URL now (it is shown only once).
   No schedule is needed.
7. **Point Read.AI at it:** in Read.AI, create a workspace webhook (**meeting_end**) with that URL.

> **One-command deploy (steps 3-6).** With `Az.Accounts` + `Az.Automation` installed and
> `Connect-AzAccount` done, `Deploy-Automation.ps1` does the whole Azure side at once: it inlines the
> module into the runbook (so there's no module asset to upload), publishes the runbook, sets every
> variable, and creates the webhook, printing its URL. Then just do step 7.
>
> ```powershell
> ./setup/Deploy-Automation.ps1 -ResourceGroupName <rg> -AutomationAccountName <name> `
>   -GroupId <id> -NotebookId <id> -GraphTenantId <id> -GraphClientId <id> `
>   -GraphRefreshToken (Read-Host 'Refresh token' -AsSecureString)
> ```

## Backfill (optional, one-time)

The webhook is going-forward only. To import history, pull it once from the Read.AI REST API. Two scripts,
same pull, different write path — pick one:

| Script | Writes via | Needs |
| --- | --- | --- |
| `Invoke-Backfill.ps1` | Graph **directly** | its own delegated browser sign-in |
| `Push-BackfillViaWebhook.ps1` | the **runbook webhook** | the webhook URL (no OneNote sign-in) |

Both need a **Read.AI access token**. Read.AI's API is OAuth-only (no static keys), so:

1. **Register a client** once (PowerShell):

   ```powershell
   $body = @{ client_name='Backfill'; redirect_uris=@('https://api.read.ai/oauth/ui')
     grant_types=@('authorization_code','refresh_token'); response_types=@('code')
     scope='openid email offline_access profile meeting:read'; token_endpoint_auth_method='client_secret_basic' } | ConvertTo-Json
   (Invoke-RestMethod -Method Post -Uri 'https://api.read.ai/oauth/register' -ContentType 'application/json' -Body $body)
   ```

   Save the `client_id` / `client_secret` it returns (they can't be retrieved later).

2. **Sign in** at `https://api.read.ai/oauth/ui` with that client id/secret -> **Allow** -> copy the `code`
   and `code_verifier` from its **Copy Command**.

3. **Exchange for a token** (the code expires in ~1 min, so run this promptly):

   ```powershell
   $basic = [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes("$clientId`:$clientSecret"))
   $tok = Invoke-RestMethod -Method Post -Uri 'https://authn.read.ai/oauth2/token' -Headers @{ Authorization="Basic $basic" } `
     -ContentType 'application/x-www-form-urlencoded' -Body @{ grant_type='authorization_code'
       code='<code>'; redirect_uri='https://api.read.ai/oauth/ui'; code_verifier='<code_verifier>' }
   ```

   `$tok.access_token` is valid ~10 minutes — enough, since only the pull uses it.

4. **Run a backfill** (start it right after step 3):

   ```powershell
   # Option A: direct to OneNote (interactive Graph sign-in)
   ./setup/Invoke-Backfill.ps1 -ReadAiToken $tok.access_token -Since 2026-01-01 `
     -GroupId <id> -NotebookId <id> -ClientId <GRAPH_CLIENT_ID> -TenantId <GRAPH_TENANT_ID>

   # Option B: replay through the runbook webhook (no OneNote sign-in)
   ./setup/Push-BackfillViaWebhook.ps1 -ReadAiToken $tok.access_token -Since 2026-01-01 `
     -WebhookUrl '<the runbook webhook URL>'
   ```

Backfill returns **meetings only in the API's sense** — which, usefully, includes Read.AI's email/chat
"Topic" digests (they carry summaries too). Re-runs are safe (title+date dedup). To rebuild from scratch,
`Invoke-Backfill.ps1 -Reset` deletes existing pages first (section tabs remain; the Graph API can't delete
sections).

## Run locally (for testing)

Set `GRAPH_TENANT_ID`, `GRAPH_CLIENT_ID`, `GRAPH_REFRESH_TOKEN` (from the setup scripts) plus `GROUP_ID`,
`NOTEBOOK_ID`, `INTERNAL_DOMAINS` as environment variables. Feed a sample payload in by wrapping it as
`$WebhookData` (`@{ RequestBody = (Get-Content docs/read-ai-webhook-payload.sample.json -Raw) }`) and
invoking the runbook. The rotated refresh token falls back to a local `.GRAPH_REFRESH_TOKEN` file when
Automation variables aren't available.

## Confirm at deploy time

- Read.AI's **`X-Read-Signature` scheme** (this computes hex HMAC-SHA256 of the raw body). Leave
  `READAI_REQUIRE_SIG` unset at first: a mismatch is logged, not rejected, so the first real webhook
  reveals the exact scheme.
- The **refresh-token lifetime.** Entra refresh tokens roll forward on each use (default 90-day
  inactivity), so frequent meetings keep it alive; a long idle gap needs a re-run of
  `Get-GraphRefreshToken.ps1`.

## Troubleshooting

Landmines we hit, and the fix:

- **OneNote write returns 401 "app-only tokens" / `40001`.** The Graph OneNote API dropped app-only auth
  (2025-03-31). A managed identity can't write OneNote — use the delegated refresh token
  (`Register-DelegatedApp.ps1` + `Get-GraphRefreshToken.ps1`).
- **Sign-in fails with `AADSTS50011` redirect mismatch.** The app registration needs `http://localhost`
  under **Mobile and desktop applications**. Re-run `Register-DelegatedApp.ps1` (it patches this in). The
  scripts use the auth-code + PKCE **loopback** flow, not device code (which Conditional Access often blocks).
- **Backfill pages have header but no Summary/Action items.** The REST list must use `start_time_ms.gte`
  (epoch-ms integer) and `expand[]=<field>` (bracketed). Wrong param names are silently ignored, so you
  get an unfiltered list with empty expandable fields.
- **Backfill gets HTTP 429.** The Automation webhook is rate-limited. `Push-BackfillViaWebhook.ps1` paces
  posts and backs off; raise `-DelaySeconds` if needed.
- **Read.AI `invalid_grant` / "token expired".** Auth codes are single-use and expire in ~1 minute;
  access tokens last ~10 minutes. Regenerate at `https://api.read.ai/oauth/ui` and exchange promptly.
- **Two notebooks in the group** ("Meeting Notes" plus a default named after the group). Point `NOTEBOOK_ID`
  at the one you want. `Setup-ReadAiNotesSync.ps1` now names its notebook after the group to avoid this.
- **"You must publish the runbook before you can add webhook."** In the portal editor, **Save is not
  Publish** — click **Publish** (status must read *Published*, not *New*). If the portal keeps refusing,
  create the webhook with `New-AzAutomationWebhook` instead.
- **Notebook not visible in OneNote.** The sign-in account must be a group **owner/member**; open it via
  Outlook **Groups** or the group's SharePoint site.

## License

[MIT](LICENSE).
