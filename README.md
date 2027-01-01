<p align="center">
  <img src="https://raw.githubusercontent.com/JeffSteinbok/carapace-m365/main/assets/icon.png" width="180" alt="Carapace Microsoft 365 logo">
</p>

# 🐚 Carapace Microsoft 365

[![npm](https://img.shields.io/npm/v/carapace-m365?style=flat&logo=npm)](https://www.npmjs.com/package/carapace-m365) [![ClawHub](https://img.shields.io/badge/dynamic/json?url=https%3A%2F%2Fclawhub.ai%2Fapi%2Fv1%2Fpackages%2F%2540jeffsteinbok%252Fcarapace-m365&query=%24.package.latestVersion&label=ClawHub&color=blue&style=flat)](https://clawhub.ai/jeffsteinbok/plugins/carapace-m365) [![CI](https://github.com/JeffSteinbok/carapace-m365/actions/workflows/ci.yml/badge.svg?branch=main)](https://github.com/JeffSteinbok/carapace-m365/actions/workflows/ci.yml) [![Release](https://github.com/JeffSteinbok/carapace-m365/actions/workflows/release.yml/badge.svg)](https://github.com/JeffSteinbok/carapace-m365/actions/workflows/release.yml)

Connect OpenClaw to Microsoft 365 through Microsoft Graph with the
`carapace-m365` package (plugin ID `m365`). The plugin is built on the
[Carapace plugin SDK](https://github.com/JeffSteinbok/carapace-plugin-sdk).

**Using a terminal?** [Run the standalone M365 CLI without OpenClaw](docs/CLI.md). The guide covers personal sign-in, broker access and JSON output.

> [!WARNING]
> Version 2.0 renames all 43 tools without aliases. See the [migration guide](migration/1_7_to_2_0.md).

## Key features

- Search, organize and send Outlook mail and manage Inbox rules.
- Schedule meetings and share family calendars with private events masked.
- Track tasks and complete them in Microsoft To Do.
- Find and organize OneDrive files, inspect versions and check visible sharing permissions.
- Search and read OneNote text, create pages and append notes.
- Connect multiple accounts with a separate agent for each person.
- Use the token broker to refresh credentials and receive Inbox notifications through webhooks.
- Limit Microsoft Graph permissions and require approval for sensitive actions.
- Preview tool renames with the [VS Code migration agent](migration/1_7_to_2_0.md).

## Contents

- [Key features](#key-features)
- [Architecture](#architecture)
- [Quick start](#quick-start)
  - [Install and configure the plugin](#3-install-and-configure-the-plugin)
- [Least-privilege permissions](#least-privilege-permissions)
- [Configuration](#configuration)
- [Tools](#tools)
- [Token and state behavior](#token-and-state-behavior)
- [Multiple broker accounts](#multiple-broker-accounts)
- [Development](#development)

## Architecture

The recommended deployment uses the standalone token broker included in this
repository:

```text
Carapace/OpenClaw M365 plugin ── authenticated /token ──► m365-webhook
                                                     ├─ owns refresh token
                                                     ├─ persists rotation
                                                     ├─ renews Graph subscription
                                                     └─ dispatches inbox notifications
```

The plugin caches scoped access tokens locally. When a broker is configured it
is authoritative: the plugin never falls back to refreshing independently after
a broker failure. It may continue only with a cached access token that has not
actually expired.

Direct refresh-token mode remains available for migration and simple
single-process use.

## Quick start

Use Node.js 24 for the login script and build. The commands below use a
personal account and enable mail, calendar and task writes by default.
For a read-only mailbox, add `--features Mail.Read` when signing in, set
`M365_FEATURES=Mail.Read` on the broker and use `"features": ["Mail.Read"]`
in the plugin.

### 1. Register an app and sign in

In Microsoft Entra ID, create an app registration. Choose personal Microsoft
accounts, work/school accounts, or both as the supported account types. Use
`consumers` for personal accounts, your tenant ID for a single work/school
tenant, `organizations` for work/school accounts across tenants, or `common`
for an app that accepts both. Copy the application (client) ID. Under
**Authentication**, enable **Allow public client flows**. For browser sign-in
with PKCE, also add `http://localhost` under **Mobile and desktop applications**.

Under **API permissions**, select Microsoft Graph **Delegated permissions**
for the features you intend to use. For example, add `Mail.Read` for reading
mail. Work/school customers may need an administrator to grant consent.
See the [app registration guide](https://github.com/JeffSteinbok/carapace-m365/blob/main/docs/custom-app-registration.md)
for the scope mappings.

Clone this repository to run the login script and broker service:

```sh
git clone https://github.com/JeffSteinbok/carapace-m365.git
cd carapace-m365
npm run login -- --client-id YOUR_CLIENT_ID --tenant consumers --device-code --token-file "$HOME/m365-refresh-token.private"
```

Open Microsoft's verification address shown by the script
([microsoft.com/link](https://www.microsoft.com/link) for personal accounts), enter
the displayed code, and sign in to the intended account. Use a new token file
for each login. Keep it private and outside version control. For browser
sign-in, omit `--device-code` and retain `--token-file`. See [security notes](SECURITY.md).

The default feature list is `Calendars.ReadWrite,Mail.ReadWrite,Mail.Send,Tasks.ReadWrite`.
OneDrive, OneNote and Outlook Inbox rules are separate opt-ins. Login checks that
Microsoft granted every requested delegated scope before saving anything.
Use the bundled public client only with `consumers`. Work and mixed tenants
require your own app. Give each direct-mode work profile a separate
`M365_DIRECT_TOKEN_STATE_PATH` outside the default personal state file.

```powershell
npm run login -- --client-id YOUR_CLIENT_ID --tenant consumers --token-file "$HOME/m365-refresh-token.private"
```

### Rotate an existing mailbox

Stop the broker and other writers first. Use absolute paths to existing,
owner-only (0600) regular files on POSIX. Repeat `--env-file` for each copy.
Use your original client, tenant and features including mail read access.

```sh
npm run login -- --features Mail.Read --expected-mailbox user@example.org \
  --env-file "$HOME/.config/mail.env" --env-file "$HOME/.config/service.env" \
  --webhook-state "$HOME/.config/webhook.json"
```

Sign in as the expected mailbox. Login checks the granted scopes, available
identity claims and the To recipients of the latest 25 inbox messages. Shared
recipients or forwarding can make this check ambiguous. Use a dedicated inbox.
No subscription is needed. The env seeds must agree. The broker state can have
a newer token. Shell exports require single quotes. Login snapshots all files
before sign-in, checks again before each atomic rename and restores earlier
writes on failure. The locks coordinate other logins only. Keep external writers
stopped until completion since multiple files cannot be renamed as one unit.

Login reports a private backup directory next to the state file. Before restart,
use `npm run login -- --rollback /absolute/backup-directory` to undo a complete
or interrupted update. Rollback refuses later edits. Protect and remove backups
when no longer needed. Restart the broker. Login expires the cached subscription so startup replaces it even after consent removal. Check renewal.
Revoked consent cannot be restored from a file backup.

### Feature selection

Keep the client, tenant, and token-file flags from the command above. The snippets below show feature and scope options:

```powershell
# Read-only OneDrive
npm run login -- --features Files.Read

# Full OneDrive (read and write)
npm run login -- --features Files.ReadWrite

# Existing mail capabilities only
npm run login -- --features Mail.ReadWrite,Mail.Send

# Calendar only
npm run login -- --features Calendars.ReadWrite

# Existing Outlook capabilities plus full OneDrive
npm run login -- --features Calendars.ReadWrite,Mail.ReadWrite,Mail.Send,Tasks.ReadWrite,Files.ReadWrite

# Exact delegated scopes are also supported
npm run login -- --scopes "Mail.Read Files.Read"
```

Run `npm run login -- --list-features` for every feature name. The login command
adds `offline_access` and `openid` because interactive authorization needs them
to issue a refresh token; Graph access-token requests use only the scopes needed
for each operation. It also consents to the read scopes a write feature implies
(`Mail.ReadWrite` asks for `Mail.Read` as well as `Mail.ReadWrite`), because read
tools request the narrower scope and Microsoft refuses a scope that wasn't
consented by name (`AADSTS70000`). Use the same feature list in the plugin and broker.

### 2. Run the token broker/webhook service

Build everything:

```powershell
npm install
npm run build
```

Set at least:

```text
M365_CLIENT_ID=your-app-client-id
M365_TENANT=consumers
M365_REFRESH_TOKEN=the-token-from-login
M365_FEATURES=Calendars.ReadWrite,Mail.ReadWrite,Mail.Send,Tasks.ReadWrite
M365_TOKEN_BROKER_SECRET=a-long-random-secret
M365_WEBHOOK_URL=https://your-public-host/m365/webhook
M365_WEBHOOK_CLIENT_STATE=another-long-random-secret
NOTIFY_TARGET=your-openclaw-notification-target
```

Set `M365_TENANT` to the tenant used during sign-in. Read the value for
`M365_REFRESH_TOKEN` from the private token file into the service environment.

Then start:

```powershell
node services/m365-webhook/dist/index.js
```

The service binds to `127.0.0.1:18790` by default, exposes authenticated
`POST /token`, and accepts Graph notifications at `/m365/webhook`. See
[webhook service guide](https://github.com/JeffSteinbok/carapace-m365/blob/main/services/m365-webhook/README.md) for proxy,
state, deployment, and systemd details.

#### Decision gates

In the file at `M365_WEBHOOK_CONFIG_PATH`, set a mail rule's `"gate": "urgent"`
to ask the model a question after the rule matches and before its actions run.
Define the gate alongside `mail_rules` in the same file.

```json
{
  "decision_gates": {
    "urgent": {
      "fields": ["senderDomain", "subject"],
      "questions": {
        "urgent": {
          "type": "boolean",
          "instructions": "Does the subject indicate a deadline today?",
          "criteria": { "true": "Due today", "false": "No deadline today" }
        }
      }
    }
  }
}
```

Each gate controls the model's `state.email`. The default sends only `subject`.
An existing positive `body_chars` also includes that many characters of body
text unless you supply `fields`. Use `"fields": []` to send no email data.
Questions, configured context, local time and quiet hours still reach the model.

Choose any combination of `senderDomain` (domain only), `from` (name and address),
`subject`, `receivedAt`, `hasAttachments`, `authentication` (SPF, DKIM and DMARC)
and `bodyExcerpt` (up to 1,500 characters by default, limited by `body_chars`,
omitted at zero). An invalid field list skips the rule's actions without
calling the model. Gate edits reload with rules. Restart for changes to
`decisions`, including the transport and log path.

Gate records in the service log and optional `decisions.log_file` JSONL file
contain only an ISO 8601 UTC timestamp (`ts`), the gate name, decision,
per-question probabilities (`p`),
latency (`latency_ms`) and action outcome (`run` or `skip`). They omit mail
content and transport errors. These controls apply to gate evaluation only.
Actions still receive the message and can deliver or log content.

### 3. Install and configure the plugin

Choose one installation method.

#### From ClawHub (recommended)

```sh
openclaw plugins install carapace-m365
```

For a specific release, append `@version` to the package name.

#### From npm

```sh
openclaw plugins install npm:carapace-m365 --force
```

Add `--pin` to lock the exact npm version.

#### From a local clone

Use this for development or unreleased changes. If you already built the
clone in step 2, run only the last command from its parent directory.

```sh
git clone https://github.com/JeffSteinbok/carapace-m365.git
cd carapace-m365
npm ci
npm run build
cd ..
openclaw plugins install ./carapace-m365 --link --force
```

#### Configure the plugin and restart the gateway

Add the following to your OpenClaw configuration.
For more than one mailbox or identity, see [Multiple broker accounts](#multiple-broker-accounts).

```json
{
  "plugins": {
    "entries": {
      "m365": {
        "enabled": true,
        "config": {
          "features": ["Calendars.ReadWrite", "Mail.ReadWrite", "Mail.Send", "Tasks.ReadWrite"],
          "tokenBrokerUrl": "http://127.0.0.1:18790/token",
          "tokenBrokerSecret": "${M365_TOKEN_BROKER_SECRET}"
        }
      }
    }
  }
}
```

If only `tokenBrokerSecret` is configured, the URL defaults to
`http://127.0.0.1:18790/token`. Non-loopback broker URLs must use HTTPS.

```sh
openclaw gateway restart
```

### Direct mode

For migration or a single process without the webhook broker:

```json
{
  "plugins": {
    "entries": {
      "m365": {
        "enabled": true,
        "config": {
          "features": ["Calendars.ReadWrite", "Mail.ReadWrite", "Mail.Send", "Tasks.ReadWrite"],
          "clientId": "${M365_CLIENT_ID}",
          "refreshToken": "${M365_REFRESH_TOKEN}"
        }
      }
    }
  }
}
```

`clientSecret` is optional. Public PKCE clients do not have one.

Direct mode is strictly a single-process fallback. It persists the authoritative
refresh token at `~/.openclaw/state/m365-direct-token.json` by default, using an
atomic replacement and restrictive permissions where supported. Override the
path with `directTokenStatePath` or `M365_DIRECT_TOKEN_STATE_PATH`.
Choose a separate state path when switching accounts.
Once present, the state token takes precedence over configuration and
environment values. Multiple plugin
processes must use broker mode so only one process owns refresh-token rotation.

## Least-privilege permissions

Choose the narrowest delegated permission that supports the desired operation.

| Feature | Desired capability | Minimum Microsoft Graph delegated permission |
|---|---|---|
| `Contacts.Read` | Search the default Outlook contacts folder | `Contacts.Read` |
| `Mail.Read` | List, search, read mail; download attachments; inbox webhook | `Mail.Read` |
| `Mail.ReadWrite` | Save drafts, move, flag, delete or read messages | `Mail.ReadWrite` |
| `Mail.Send` | Send, reply, or forward mail | `Mail.Send` |
| `MailboxSettings.Read` | Inspect Inbox rules, categories or automatic replies | `MailboxSettings.Read` |
| `MailboxSettings.ReadWrite` | Manage rules, categories or automatic replies | `MailboxSettings.ReadWrite` and `MailboxSettings.Read` |
| `Calendars.ReadBasic` | Masked personal and family free/busy | `Calendars.ReadBasic` |
| `Calendars.Read` | Read calendars/events | `Calendars.Read` |
| `Calendars.ReadWrite` | Create, update, delete events or meetings; also enables reads | `Calendars.ReadWrite` |
| `Tasks.Read` | Read Microsoft To Do lists/tasks | `Tasks.Read` |
| `Tasks.ReadWrite` | Create, update, complete, or delete tasks; also enables reads | `Tasks.ReadWrite` |
| `Files.Read` | List, search, inspect versions and sharing, read text or download files | `Files.Read` |
| `Files.ReadWrite` | Upload, create, move, rename, or delete OneDrive content; also enables reads | `Files.ReadWrite` |
| `Notes.Create` | Discover notebooks and sections and create OneNote pages | `Notes.Create` |
| `Notes.Read` | Discover notebooks, sections and pages, read and search OneNote text | `Notes.Read` |
| `Notes.ReadWrite` | Append plain text to a OneNote page | `Notes.ReadWrite` |
| Login-only | Receive a reusable refresh token during login | `offline_access` |

Outside OneNote, a ReadWrite feature enables the corresponding read tools.
Login requests both scope names. The three OneNote features, `Mail.Send`
and `Calendars.ReadBasic` stay independent. Feature spelling is
case-insensitive. The local mail store search requires the `Mail.Read`
feature and a configured store but uses no Graph token. That search and
meeting creation remain default-account only. Mailbox settings grants
extend beyond Inbox rules. Local sender and approval checks, calendar
ACLs and file restrictions remain separate from OAuth consent.

Three independent layers enforce permissions.

1. The plugin checks each account's `features` and any required `optionalTools` entries.
2. The broker rejects scopes outside its own `M365_FEATURES` allowlist before
   contacting Microsoft.
3. Microsoft issues tokens only for delegated scopes actually consented by the
   signed-in account.

Configure the same feature list in the plugin and broker. The broker does not
trust the plugin's list, and neither configuration can expand Microsoft consent.
Unknown features and unrecognized broker scopes fail closed.
Mail.Send allows sending, replying and forwarding. Mail.ReadWrite includes
permanent deletion. Calendar writes can send invitations and updates.
Use host policies for per-action approval. Treat mail, calendar entries and
attachments as untrusted data.

> **Microsoft consent requires the account owner.** After adding a delegated
> permission, [rotate the existing mailbox](#rotate-an-existing-mailbox) with
> the complete feature list. Check subscription renewal after restart.
> Restoring local settings does not revoke Microsoft grants.

Personal Microsoft accounts normally consent during login. Work/school tenants
can apply policies that require an administrator to approve some or all
delegated permissions. If the consent screen says approval is required, a tenant
administrator must grant consent before login can mint a usable refresh token.

For app-registration steps, account audiences, public PKCE clients, and
confidential clients, see
[docs/custom-app-registration.md](docs/custom-app-registration.md).

## Configuration

Set the same `features` on the plugin and broker for each account. Choose
[permissions](#least-privilege-permissions) before signing in.

| Setting | What it controls |
|---|---|
| `tokenBrokerUrl`, `tokenBrokerSecret` | Where the plugin requests access tokens and how it authenticates |
| `accounts`, `defaultAgents` | Which agents can use each [broker account](#multiple-broker-accounts) |
| `mailSignature` | [Default signature](docs/CONFIGURATION.md#mail-signatures) for new messages, replies and drafts on this account |
| `access.calendars` | [Calendar read and write permissions](docs/CONFIGURATION.md#calendar-access-control) |
| `allowCalendarDeletion`, `attachmentSaveDirectory` | [Event deletion and local attachment storage](docs/CONFIGURATION.md#calendar-deletion-and-attachment-storage) |
| `localTransfers`, `mailAttachmentAccess` | [Local file transfers](docs/CONFIGURATION.md#local-file-transfers) and [approved report attachments](docs/CONFIGURATION.md#attaching-published-reports), both off by default |

See the [configuration reference](docs/CONFIGURATION.md) for environment
variables, defaults and examples.

## Tools

The [tool reference](docs/TOOLS.md) lists all 79 tools and their requirements.
[Optional tools](docs/TOOLS.md#optional-mail-contacts-and-to-do-tools) add
contact and phone lookup, conversations, dated follow-ups and reply checks,
linked tasks, checklists and reviewed draft editing and submission.
[Calendar and mailbox tools](docs/TOOLS.md#optional-calendar-tools) add
masked availability, recurrence and invitation controls, categories and
scheduled out-of-office replies. Each needs a separate
[account opt-in](docs/CONFIGURATION.md#optional-tools). Existing accounts
keep their current tool set.
Use the full command first in the generated CLI, replacing underscores with hyphens.

For human review, use [`m365_mail_save_reply_draft` or `m365_mail_save_reply_all_draft`](docs/TOOLS.md#threaded-reply-drafts)
to save an unsent reply with the quoted thread. Both work with `Mail.ReadWrite` alone.

| Area | What you can do |
|---|---|
| [Outlook mail](docs/TOOLS.md#outlook-mail-calendar-and-task-tools) | Search, read, organize and send messages |
| [Inbox rules](docs/TOOLS.md#outlook-inbox-rules) | Inspect and manage rules with separate mailbox permissions |
| [Calendars](docs/TOOLS.md#outlook-mail-calendar-and-task-tools) | Check availability, schedule meetings and manage events |
| [Microsoft To Do](docs/TOOLS.md#outlook-mail-calendar-and-task-tools) | List, create, update, complete and delete tasks |
| [OneDrive](docs/TOOLS.md#onedrive-tools) | Manage files and optionally inspect versions and sharing without returning sharing URLs |
| [OneNote](docs/TOOLS.md#optional-onenote-tools) | Discover notebooks, sections and pages, search and read text, create pages or append text |

## Token and state behavior

- Access tokens are cached by normalized delegated-scope set until shortly
  before expiration.
- Token refresh is serialized, including across different scope sets, so
  rotating refresh tokens cannot be reused concurrently.
- The webhook service atomically writes rotated refresh tokens and subscription
  metadata to one state file with restrictive permissions where supported.
- Direct mode atomically writes its rotated refresh token to its own state file
  and is supported only when exactly one plugin process uses that state.
- A normal shutdown preserves the Graph subscription. Restarted services reuse
  or renew it, avoiding notification gaps caused by delete-and-recreate.
- Tokens and broker secrets are never written to logs.

## Multiple broker accounts

Since 1.5.0, a single install can serve several Microsoft accounts, each mapped
to its own OpenClaw agents. A household can give each person their own agent,
connected only to that person's Outlook mail, calendar, To Do and OneDrive:

- **Separate accounts:** each account has its own sign-in, refresh token, Graph
  webhook subscription, mail rules and notification channel in the token broker.
- **Strict mapping:** an agent mapped to an account uses only that account.
  Once accounts are mapped, agents that aren't assigned to one are refused.
- **Shared family calendars:** these can be shared across agents, with read and
  write rules for each agent ([Calendar access control](docs/CONFIGURATION.md#calendar-access-control)).
  Private events on shared calendars are masked.

### Broker and plugin setup

Set `M365_ACCOUNTS_PATH` for the webhook service to a JSON file with an
`accounts` object keyed by account ID. Each account specifies `statePath`,
`rulesPath`, `pipelineWorkspace`, `logPath`, `features`,
`brokerSecretEnv`, `clientStateEnv` and `notify: { channel, target }`.
An optional `mailStorePath` enables an account-specific SQLite store.
For different personal and work registrations, set the [app configuration
on each broker account](services/m365-webhook/README.md#account-apps).
Use distinct paths, secrets and client states. The file references credentials
by environment variable name. Keep refresh tokens in the individual state files.

The broker serves `POST /token/<account-id>`. Set `legacyTokenPath: true` on
one account during migration to preserve its previous endpoint, state and
subscription. All accounts use the same webhook URL. The service routes
notifications by subscription ID and validates the matched account's client
state. Unknown or stale subscriptions are ignored without replaying the batch. Each account requires an `allowedAgents` array that limits its rule file's agent and decision routes.

In plugin config, use `accounts.<account-id>` with `agents`,
`tokenBrokerUrl`, `tokenBrokerSecret`, `features` and optional calendar
names and access rules. OpenClaw's agent context selects the account. Mapped
agents use that broker exclusively. Use `defaultAgents` to explicitly assign agents to the default account. Unassigned or multiply assigned agents cannot use these tools.
To show a safe account label and each tool's required feature, configure
[`accountAlias`](docs/CONFIGURATION.md#account-routing) on the relevant account.
The local mail store and meeting invitation tools are unavailable to mapped agents.

For remote sign-in, use `npm run login -- --device-code --token-file <new-private-path>`
with the account's scopes. Enable public client flows in the app registration
first. The command shows the verification code and saves the refresh token to
the new file with private permissions.

For example, include this mapping in `plugins.entries.m365.config` for an
additional read-only mailbox called `shared` in the broker account file:

```json
{
  "accounts": {
    "shared": {
      "agents": ["shared-assistant"],
      "tokenBrokerUrl": "http://127.0.0.1:18790/token/shared",
      "tokenBrokerSecret": "${M365_SHARED_BROKER_SECRET}",
      "features": ["Mail.Read"]
    }
  }
}
```

Use `M365_SHARED_BROKER_SECRET` as the service account's `brokerSecretEnv`
and list `shared-assistant` in its `allowedAgents` if its rules route to that agent.

## Development

See [DEVELOPMENT.md](DEVELOPMENT.md) for building, testing and releasing.
