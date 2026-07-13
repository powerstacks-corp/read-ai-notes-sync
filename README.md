# Read AI Notes Sync

Turn [Read.AI](https://www.read.ai) meeting reports into an organized, team-shared OneNote notebook and
Salesforce activity, automatically.

> **Status:** the going-forward webhook sync is implemented (PowerShell Azure Function) and the
> one-time setup script is ready. Remaining: the ARM template / Deploy-to-Azure button, then the
> optional Salesforce logging and historical backfill. OneNote-only for now.

## What it does

Read.AI captures meeting summaries, action items, topics, and transcripts. This tool listens for
Read.AI's **workspace webhook** and, for each completed meeting:

- Writes a page into a shared **OneNote** notebook, organized as one **section per customer** and one
  **page per meeting**.
- Logs the meeting against the matching **Salesforce** account/contact.

The "customer" for a meeting is derived from the external attendee's email domain (for example
`jdoe@contoso.com` maps to Contoso), which is also the key used to match the Salesforce account.
Meetings with no external attendee go to an "Internal" section.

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

Salesforce records are **never auto-created** from a webhook by default. If account creation is ever
enabled, it is opt-in and business-domains-only.

## Architecture

```
Read.AI workspace webhook  ──►  Azure Function (HTTP)  ──►  OneNote (Microsoft Graph)
  (every member's meetings)       verify signature             section per customer,
                                   derive customer              page per meeting
                                   write + push      └───────►  Salesforce
```

- **Source:** one Read.AI **workspace webhook** delivers every workspace member's meeting reports to a
  single endpoint. A one-time **backfill** of historical meetings uses the Read.AI REST API
  (`list_meetings` + `get_meeting_by_id`).
- **Engine:** an **Azure Function** (HTTP trigger) verifies the `X-Read-Signature` header, dedups on
  `request_id`, and keys each page on `session_id`.
- **Payload:** the `meeting_end` webhook is self-contained (summary, action items, topics, transcript,
  participants), so the Function needs no follow-up API call for new meetings. See
  [`docs/read-ai-webhook-payload.sample.json`](docs/read-ai-webhook-payload.sample.json). Workspace
  webhooks also fire a thin `meeting_start` event (no report yet), which the Function ignores.

## The shared notebook

The notebook lives in a **Microsoft 365 group**, which provides a SharePoint site and a group OneNote
notebook shared with its members by default. On deploy you can either:

- **Auto-create** a default group (for example "Read.AI Meeting Notes"), or
- **Use an existing** group/notebook (`use-existing-group` parameter).

## Repository layout

```text
src/                              PowerShell Azure Functions app (the webhook)
  ReadAiWebhook/                  HTTP-triggered function: meeting_end -> OneNote
  Modules/ReadAiNotes.psm1        signature, customer derivation, Graph/OneNote, HTML render
  host.json, profile.ps1, requirements.psd1, local.settings.json.sample
setup/Setup-ReadAiNotesSync.ps1   one-time app registration + M365 group/notebook setup
docs/                             webhook payload sample
```

## Setup

Run once as a Global Administrator (needs the `Microsoft.Graph.Authentication` module):

```powershell
Install-Module Microsoft.Graph.Authentication -Scope CurrentUser
./setup/Setup-ReadAiNotesSync.ps1
```

It registers the Entra app (Graph `Notes.ReadWrite.All` + `Group.ReadWrite.All`, admin-consented),
creates the **Read.AI Meeting Notes** M365 group and its notebook, and prints the settings the
Function needs: `TENANT_ID`, `CLIENT_ID`, `CLIENT_SECRET`, `GROUP_ID`, `NOTEBOOK_ID`. Add your Read.AI
`READAI_SIGNING_KEY` (from **Integrations → Workspace**) and `INTERNAL_DOMAINS`.

## Run locally

Copy `src/local.settings.json.sample` to `src/local.settings.json`, fill in the settings, then:

```text
cd src
func start
```

`meeting_start` events are ignored; each `meeting_end` writes one page under a section named for the
external attendee's company (no external attendee -> the **Internal** section). Re-delivered events are
idempotent (a page with the same title is skipped).

## Deploy

> **Remaining work:** the ARM template and Deploy-to-Azure button are not built yet. Until then, publish
> the `src/` app to a PowerShell Function App with `func azure functionapp publish <name>` and set the
> settings from the setup script.

Free and open source. The ARM template provisions an Azure Function App (plus storage and Application
Insights), and the Deploy-to-Azure button reads the template straight from this public repo.

You supply, as parameters / app settings:

- Your Read.AI **webhook signing key**.
- An **Entra app registration** with Microsoft Graph **`Notes.ReadWrite`** (and **`Group.ReadWrite.All`**
  only if auto-creating the group).
- **Salesforce** auth.

Microsoft 365 group creation and the app registration are handled by a one-time **setup script**
(Microsoft Graph), since those are not Azure resources an ARM template can create.

After deploying, create the workspace webhook in Read.AI (**Integrations → Workspace** tab) pointed at
the Function URL.

## License

[MIT](LICENSE).
