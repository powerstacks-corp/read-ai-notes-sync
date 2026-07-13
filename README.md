# Read AI Notes Sync

Turn [Read.AI](https://www.read.ai) meeting reports into an organized, team-shared OneNote notebook,
automatically.

> **Status:** implemented as a scheduled **Azure Automation runbook** (pull model, **Managed Identity**,
> no client secret, no public endpoint). OneNote-only for now; Salesforce logging is a later phase.

## What it does

Read.AI captures meeting summaries, action items, topics, and transcripts. This tool runs as a scheduled
Azure Automation runbook that polls Read.AI's REST API and, for each completed meeting since the last run:

- Writes a page into a shared **OneNote** notebook, one **section per customer** and one **page per
  meeting**.

The first run **backfills** recent history; later runs sync only new meetings. Writes are **idempotent**
(a page with the same title is skipped) and progress is tracked with a **watermark**.

## Architecture

```text
Azure Automation runbook (scheduled)  ──►  Microsoft Graph / OneNote
  managed identity (no secret)               section per customer,
  polls Read.AI REST API since watermark     page per meeting
```

- **Trigger:** a schedule (for example hourly). No inbound endpoint to secure.
- **Source:** the Read.AI REST API (`GET /v1/meetings`, `GET /v1/meetings/{id}`), Bearer token.
- **Auth:** the Automation account's **system-assigned managed identity**, granted Microsoft Graph
  `Notes.ReadWrite.All`. No client secret.
- **State:** a single Automation variable holds the last-synced meeting start time.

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
runbook/Sync-ReadAiNotes.ps1      the scheduled runbook: poll -> OneNote, watermark, backfill
setup/Setup-ReadAiNotesSync.ps1   one-time: grant the managed identity + create the group/notebook
docs/                             Read.AI webhook payload sample (field reference)
```

## Setup and deploy

Free (Azure Automation free tier) and open source.

1. **Create an Automation account** and turn on its **system-assigned managed identity**
   (Automation account -> Identity -> System assigned -> On). Note its **Object (principal) ID**.
2. **Run the setup script** as a Global Administrator (needs `Microsoft.Graph.Authentication`). It grants
   the managed identity Graph `Notes.ReadWrite.All` and creates the group + notebook, printing
   `GROUP_ID` / `NOTEBOOK_ID`:

   ```powershell
   Install-Module Microsoft.Graph.Authentication -Scope CurrentUser
   ./setup/Setup-ReadAiNotesSync.ps1 -AutomationAccountName <automation-account-name>
   #   or: -ManagedIdentityObjectId <object-id>
   ```

3. **Import the module:** zip the `module/ReadAiNotes` folder and import it under the Automation
   account's **Shared Resources -> Modules** (runtime **PowerShell 7.x**).
4. **Create the runbook:** add a **PowerShell 7.x** runbook named `Sync-ReadAiNotes`, paste
   `runbook/Sync-ReadAiNotes.ps1`, and publish.
5. **Set Automation variables:** `GROUP_ID`, `NOTEBOOK_ID`, `INTERNAL_DOMAINS`, optional
   `CONSUMER_DOMAINS`, and `READAI_API_TOKEN` (**encrypted** — from Read.AI -> Integrations -> API).
6. **Schedule it** (for example hourly). The first run backfills the last `BACKFILL_DAYS` (default 365).

## Run locally (for testing)

Managed identity isn't available off-Azure, so provide a token another way: set `TENANT_ID`,
`CLIENT_ID`, `CLIENT_SECRET` (a temporary app registration) or sign in with `Connect-AzAccount`, set the
other settings as environment variables, then:

```text
pwsh ./runbook/Sync-ReadAiNotes.ps1
```

The watermark falls back to a local `.watermark` file when Automation variables aren't available.

## Confirm at deploy time

- The Read.AI list **pagination cursor** parameter name (this uses `cursor` set to the last meeting id).
- The **Automation managed-identity token** method (the runbook tries the `IDENTITY_ENDPOINT` env vars,
  then falls back to `Connect-AzAccount -Identity`).

## License

[MIT](LICENSE).
