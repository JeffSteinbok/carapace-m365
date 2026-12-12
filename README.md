# 🐚 📧 📅 ✅ 📁 Carapace Microsoft 365

[![npm](https://img.shields.io/npm/v/carapace-m365?style=flat&logo=npm)](https://www.npmjs.com/package/carapace-m365) [![ClawHub](https://img.shields.io/badge/ClawHub-catalog-blue?style=flat)](https://clawhub.ai/jeffsteinbok/plugins/carapace-m365) [![CI](https://github.com/JeffSteinbok/carapace-m365/actions/workflows/ci.yml/badge.svg?branch=main)](https://github.com/JeffSteinbok/carapace-m365/actions/workflows/ci.yml) [![Release](https://github.com/JeffSteinbok/carapace-m365/actions/workflows/release.yml/badge.svg)](https://github.com/JeffSteinbok/carapace-m365/actions/workflows/release.yml) [![Publish](https://github.com/JeffSteinbok/carapace-m365/actions/workflows/publish.yml/badge.svg)](https://github.com/JeffSteinbok/carapace-m365/actions/workflows/publish.yml)

Microsoft 365 tools for Outlook mail, calendars, Microsoft To Do, and OneDrive
through Microsoft Graph.

The package is `carapace-m365` and the plugin ID is `m365`.

## Upgrading from 1.7 to 2.0

**Breaking change.** All 43 tools now use `m365_<resource>_<action>`. The 11
feature inputs use Graph spelling. There are no aliases. Change the plugin,
broker, policies, prompts and scheduled jobs together. Keep each account's
existing capabilities and grants. Check each scheduled message and its
`payload.toolsAllow` together. When upgrading from before 1.7.1, also review
[local file transfers](#local-file-transfers). The rename never enables
local transfers or grants permission to attach published reports.

Open this checkout in VS Code, select **M365 migration** in the Agent picker
and ask “Preview the 1.7 to 2.0 migration for the files I list. Do not apply.”
For another assistant, point it at the
[local agent](.github/agents/m365-migrate.agent.md) and ask it to follow the
same instructions. The [2.0.0 agent permalink](https://github.com/JeffSteinbok/carapace-m365/blob/v2.0.0/.github/agents/m365-migrate.agent.md)
is for use after release. Until then, use the reviewed checkout and the
[local mapping](migration/v2.json). No published 2.0 package is required.

For an offline preview from the checkout, run Node 24 against explicitly
selected files in a private staging directory.

```sh
node migration/migrate.mjs --root "$STAGING" --config openclaw.json --env broker.env --text AGENTS.md
```

Run the [read-only scheduler audit](.github/agents/m365-migrate.agent.md#read-only-scheduler-audit)
separately for exports containing encoded `job_json` rows. Affected jobs
require scheduler-supported updates and a fresh export. List independent
tools with overlapping prefixes by exact name in a verified `--other-tools`
inventory. Stop on mixed scripts or ambiguous wildcards.

The [agent guide](.github/agents/m365-migrate.agent.md) covers supported inputs,
wildcards, explicit approval, verification and rollback. Keep the reviewed
commit, original artifacts and plan ID until you verify the full cutover.

## Multiple accounts: one agent per family member

Since 1.5.0, a single install can serve several Microsoft accounts, each mapped
to its own OpenClaw agents. A household can give each person their own agent,
connected only to that person's Outlook mail, calendar, To Do and OneDrive:

- **Separate accounts:** each account has its own sign-in, refresh token, Graph
  webhook subscription, mail rules and notification channel in the token broker.
- **Strict mapping:** an agent mapped to an account uses only that account.
  Once accounts are mapped, agents that aren't assigned to one are refused.
- **Shared family calendars:** these can be shared across agents, with read and
  write rules for each agent ([Calendar access control](#calendar-access-control)).
  Private events on shared calendars are masked.

Setup and an example config are in
[Multiple broker accounts](#multiple-broker-accounts).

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
npm run login -- --client-id YOUR_CLIENT_ID --tenant consumers --device-code --token-file ./m365-refresh-token.private
```

Open Microsoft's verification address shown by the script
([microsoft.com/link](https://www.microsoft.com/link) for personal accounts), enter
the displayed code, and sign in to the intended account. Use a new token file
for each login. Keep it private and outside version control. For browser
sign-in, omit `--device-code` and retain `--token-file`. See [security notes](SECURITY.md).

The default feature list is `Calendars.ReadWrite,Mail.ReadWrite,Mail.Send,Tasks.ReadWrite`.
OneDrive and Outlook Inbox rules are separate opt-ins.

```powershell
npm run login -- --client-id YOUR_CLIENT_ID --tenant consumers --token-file ./m365-refresh-token.private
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

### 3. Install and configure the plugin

```sh
openclaw plugins install clawhub:carapace-m365
```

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
path with `directTokenStatePath`, `M365_DIRECT_TOKEN_STATE_PATH`, or
Once present, the state token takes precedence over configuration and
environment values. Multiple plugin
processes must use broker mode so only one process owns refresh-token rotation.

## Least-privilege permissions

Choose the narrowest delegated permission that supports the desired operation.

| Feature | Desired capability | Minimum Microsoft Graph delegated permission |
|---|---|---|
| `Mail.Read` | List, search, read mail; download attachments; inbox webhook | `Mail.Read` |
| `Mail.ReadWrite` | Move or flag mail; also enables mail reads | `Mail.ReadWrite` |
| `Mail.Send` | Send, reply, or forward mail | `Mail.Send` |
| `MailboxSettings.Read` | List and inspect Outlook Inbox rules | `MailboxSettings.Read` |
| `MailboxSettings.ReadWrite` | Manage Inbox rules and enable reads | `MailboxSettings.ReadWrite` and `MailboxSettings.Read` |
| `Calendars.Read` | Read calendars/events | `Calendars.Read` |
| `Calendars.ReadWrite` | Create, update, delete events or meetings; also enables reads | `Calendars.ReadWrite` |
| `Tasks.Read` | Read Microsoft To Do lists/tasks | `Tasks.Read` |
| `Tasks.ReadWrite` | Create, update, complete, or delete tasks; also enables reads | `Tasks.ReadWrite` |
| `Files.Read` | List, search, inspect, read text, or download OneDrive content | `Files.Read` |
| `Files.ReadWrite` | Upload, create, move, rename, or delete OneDrive content; also enables reads | `Files.ReadWrite` |
| Login-only | Receive a reusable refresh token during login | `offline_access` |

A ReadWrite feature enables the corresponding read tools. Login requests
both scope names. `Mail.Send` stays independent. Feature spelling is
case-insensitive. The local mail store search requires the `Mail.Read`
feature and a configured store but uses no Graph token. That search and
meeting creation remain default-account only. Mailbox settings grants
extend beyond Inbox rules. Local sender and approval checks, calendar
ACLs and file restrictions remain separate from OAuth consent.

Permissions are enforced in three independent layers:

1. the plugin registers only tools enabled by its configured `features`;
2. the broker rejects scopes outside its own `M365_FEATURES` allowlist before
   contacting Microsoft;
3. Microsoft issues tokens only for delegated scopes actually consented by the
   signed-in account.

Configure the same feature list in the plugin and broker. The broker does not
trust the plugin's list, and neither configuration can expand Microsoft consent.
Unknown features and unrecognized broker scopes fail closed.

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

| Plugin field | Environment | Purpose |
|---|---|---|
| `clientId` | `M365_CLIENT_ID` | Azure application/client ID |
| `clientSecret` | `M365_CLIENT_SECRET` | Optional confidential-client secret |
| `refreshToken` | `M365_REFRESH_TOKEN` | Direct-mode refresh token |
| `directTokenStatePath` | `M365_DIRECT_TOKEN_STATE_PATH`, then `~/.openclaw/state/m365-direct-token.json` | Direct-mode durable token state |
| `tenant` | `M365_TENANT`, then `consumers` | OAuth tenant such as `consumers`, `common`, or a tenant ID |
| `tokenBrokerUrl` | `M365_TOKEN_BROKER_URL` | Broker `/token` URL |
| `tokenBrokerSecret` | `M365_TOKEN_BROKER_SECRET` | Broker bearer secret |
| `features` | `M365_FEATURES`, then `Calendars.ReadWrite,Mail.ReadWrite,Mail.Send,Tasks.ReadWrite` | Enabled tool capabilities; use the same list in the broker |
| `personalCalendarNames` | `M365_PERSONAL_CALENDAR_NAMES` | Extra comma-separated personal calendar names |
| `familyCalendarNames` | `M365_FAMILY_CALENDAR_NAMES` | Extra comma-separated family calendar names |
| `mailAttachmentAccess` | Off | [Allowlisted report paths for an agent](#attaching-published-reports) |
| `localTransfers` | Off | [Per-account local file permissions](#local-file-transfers) |
| `access` | — | Optional per-calendar read/write access control (see below) |

### Calendar deletion and attachment storage

OpenClaw requests capability consent at install. Microsoft Graph delegated
permissions and the plugin's [feature settings](#least-privilege-permissions)
control which account operations are available.

- Calendar event deletion and cancellation are off by default. Set
  `allowCalendarDeletion: true` for the assigned account only if it needs
  those operations. The tool requires one Graph event ID, the same ID as
  `confirm_event_id` to check the intended target, and calendar write access
  when an ACL is configured. Obtain explicit user confirmation before calling
  the tool. Deleting an organizer's event may notify attendees.
- To let an account save Outlook attachments locally, set
  `attachmentSaveDirectory` to an existing private absolute directory
  controlled by the gateway operator, on a filesystem that supports hard
  links. Use a distinct directory for each account. On Unix, set mode `0700`
  to keep attachment names and contents private. The tool saves new files only and reports existing
  names it skipped. Omit `output_dir` or pass that same configured directory.

Set these options on the plugin config for the default account or in the
corresponding `accounts.<account-id>` entry for a mapped account.

### Local file transfers

**Migration for 1.7.1.** Local draft attachments, sent attachments, OneDrive
uploads and OneDrive downloads start disabled. Existing `localFileRoots` entries
are ignored. For recurring reports, keep using absolute paths in `attachment`
after configuring [mail attachment access](#attaching-published-reports).
For other files, migrate jobs to host-issued references. Mail without attachments and cloud-only OneDrive tools keep their
existing feature checks. No new Microsoft scopes or sign-in are needed for the
local controls. Outlook attachment saving retains its separate setting above.

Set only the needed keys under the default plugin config or the selected
`accounts.<id>` entry. Mapped accounts inherit no transfer permissions.
Each `localTransfers` root enables one operation. Outbound references also
need `approvalDirectory`. For example, an account with all four operations uses

```json
{
  "localTransfers": {
    "draftRoot": "/srv/transfers/a/drafts",
    "sendRoot": "/srv/transfers/a/send",
    "uploadRoot": "/srv/transfers/a/upload",
    "downloadRoot": "/srv/transfers/a/download",
    "approvalDirectory": "/srv/transfers/a/approvals"
  }
}
```

Create each directory first with its canonical absolute path and a different,
non-nested location across all operations and accounts. Use owner-only
directories (Unix mode `0700`, owned by the gateway user) including any
subdirectories. Use an equivalent private ACL on Windows. Keep all directories
and their ancestors under operator control, outside workspaces, media,
configuration, secrets, mail stores and executable or watched directories.
Do not use symlinks, hidden paths or shared mounts. Only stage reviewed
copies of files for export. The host must supply an agent identity and an
existing absolute workspace. That workspace grants no local file access.

**Approving an outbound file.** The trusted operator reviews the file and
destination, then runs the packaged helper as the gateway user outside the
agent environment. Keep the helper, approval directory and gateway shell
inaccessible to agents. Never pipe model-generated JSON directly to the helper.
For a send from the default account, run this from the package directory

```sh
node dist/approve-transfer.js <<'JSON'
{
  "account": "default",
  "agent": "main",
  "action": "send",
  "root": "/srv/transfers/a/send",
  "approvalDirectory": "/srv/transfers/a/approvals",
  "file": "report.pdf",
  "destination": { "to": ["reader@example.invalid"], "cc": [] }
}
JSON
```

Give only the resulting opaque reference to the intended agent. Each reference
covers one file and its SHA-256 digest, expires after five minutes and can be
used once. For a mapped account use e.g. `"account": "accounts.partner"`.
Use forward slashes for relative names. A failed attempt may consume references
even if delivery fails. Check delivery before retrying with fresh approval.
Remove unused expired records from the private approval directory.

- For `m365_mail_send` and `m365_mail_save_draft`, pass references as
  `attachment: ["<reference>"]`. Use action `send` or `draft` and its matching
  root. Supply the exact ordered, trimmed To and CC arrays, including empty
  arrays. Approval covers the file transfer to those recipients. Review
  message text separately. Up to 10 files are allowed, with limits of 2 MiB
  each, 3 MiB total and 4 MiB for the full JSON request including base64.
  Encoding and message overhead reduce the usable total. Duplicate files are
  rejected even with separate references. A gateway runtime processes one
  attached message per account and four across accounts at a time. A busy
  response leaves the references available until expiry. An interrupted
  response releases the slot without resending. Check Sent Items or Drafts
  before requesting fresh approval because Graph may have accepted the request.
- For `m365_files_upload`, replace `local_path` with `file_ref`. Use action
  `upload`, the upload root and a destination such as
  `{"parent_id":"","parent_path":"Reports","name":"report.pdf","overwrite":false}`.
  Include both parent fields and leave unused values empty. Pass matching
  tool parameters. The limit is 4 MiB.
- For `m365_files_download`, supply a relative `output_path` such as
  `reports/report.pdf` under the download root. Omit `overwrite`. The parent
  directory must exist and the filesystem must support hard links. The
  result reports the relative name. Treat downloaded contents as untrusted.

### Attaching published reports

For a recurring report, configure `mailAttachmentAccess` on the default account
or one `accounts.<id>` entry. This grants one named agent standing read access
for the listed Outlook actions. No staging, per-file approval or
`localTransfers` setting is needed. For example, a host that publishes weekly
PDFs and Markdown snapshots can use this account configuration fragment

```json
{
  "mailAttachmentAccess": {
    "agent": "main",
    "actions": ["draft", "send"],
    "directories": [
      "/Users/operator/.openclaw/published-reports/api-cost",
      "/Users/operator/.openclaw/published-reports/finance-snapshot"
    ],
    "senderGroup": "reviewer",
    "sessionKey": "agent:main:imessage:direct:reviewer"
  }
}
```

Replace the example paths, agent, trusted sender group and exact session
key with your host's values. Use `["draft"]` to permit drafts alone. Existing
account routing, `Mail.ReadWrite` for drafts and `Mail.Send` for sends still apply.
Pass the original absolute path in either tool, for example

```json
{
  "attachment": [
    "/Users/operator/.openclaw/published-reports/api-cost/2026-01-05/2026-01-05.pdf"
  ]
}
```

- For ordinary directories such as `/srv/reports/published`, use dedicated
  private directories outside the agent workspace, with the same isolation and
  permission requirements as transfer roots. All visible regular files in those
  directories and their private subdirectories are eligible. Keep private
  originals elsewhere. If omitted for ordinary directories, `senderGroup` and
  `sessionKey` impose no additional restrictions on the named agent.
- Inside OpenClaw state, the only eligible directories are individual
  `published-reports/<collection>` directories. These require both a verified
  sender group and an exact direct session matching the agent and channel.
  Only private dated files named `YYYY-MM-DD/YYYY-MM-DD.pdf` or `.md` with
  matching dates qualify. The publication index, metadata, shared media and
  other state remain inaccessible. Use canonical paths without `~` or links.
- The same count, byte, encoding and concurrency limits apply to report paths
  and references combined. This grant allows reuse with any mail recipients
  otherwise permitted by the host. Use single-use references instead if each
  destination needs approval. No local writes or OneDrive permissions are
  granted. Remove the account’s `mailAttachmentAccess` to revoke path access.

### Calendar access control

Add an `access` block to restrict which agents and verified senders can read
or write each calendar. The calendar ids are `personal` (the default calendar)
and `family`. The rules come from
[carapace-plugin-sdk](https://github.com/JeffSteinbok/carapace-plugin-sdk#call-context-and-access-control-v31):

- **A grant** is `"*"` or `{ "agent": ..., "sender": ... }`. Every field in a grant must match, and any one matching grant allows the call.
- **`agent`** is an OpenClaw agent id.
- **`sender`** names an OpenClaw root-config `accessGroups` entry (`type: "message.senders"`), or the special name `"owner"`.
- **Turns with no sender** (cron, `openclaw agent`, heartbeat) match only grants with no `sender` field.
- **No `access` block** allows everything, the same as before.
- **Default-deny** applies once `access.calendars` exists. An unlisted calendar, or an op with no grant list, is denied.

```json
{
  "accessGroups": {
    "jeff": { "type": "message.senders", "members": { "imessage": ["+14255550100", "jeff@example.com"], "discord": ["123456789012345678"] } }
  },
  "plugins": {
    "entries": {
      "m365": {
        "config": {
          "access": {
            "calendars": {
              "family":   { "read": ["*"], "write": ["*"] },
              "personal": { "read": [{ "agent": "main" }, { "sender": "jeff" }], "write": [{ "agent": "main" }] }
            }
          }
        }
      }
    }
  }
}
```

How each tool is checked:

| Tool | Check |
|---|---|
| `m365_calendars_fetch` | read on `calendar`. With `all` (the default), only readable calendars are returned, and `omitted_calendars` lists the rest. It errors only when none are readable |
| `m365_calendars_query_events` | read on `calendar` (`personal` when omitted), in every mode: date range, text, `uid`. An explicit `calendar` now scopes `uid` and text queries to that calendar |
| `m365_calendars_create_event` | write on `calendar` (default `personal`) |
| `m365_calendars_create_meeting` | write on `personal` |
| `m365_calendars_update_event`, `m365_calendars_delete_event` | Deletion and cancellation additionally require the safeguards above. The event's calendar is looked up first (`GET /me/events/{id}/calendar`), then write is required on it. Events on any other calendar are checked as `other:<name>` and are denied unless granted. The lookup only runs when `access.calendars` is set |

A denial is returned as a tool error, for example
`Access denied: agent "family" / sender +14255550100 may not read calendar "personal"`.
It carries no event data and is logged once through the plugin logger. The
standalone CLI reads config from the environment, so it never has an `access`
block and is not restricted.

## Tools

### Outlook mail, calendar, and task tools

The generated CLI uses these names with hyphens in place of underscores.

- Mail: `m365_mail_list_inbox`, `m365_mail_search`, `m365_mail_read`,
  `m365_mail_save_attachments`, `m365_mail_send`, `m365_mail_reply`,
  `m365_mail_forward`, `m365_mail_move`, `m365_mail_flag`,
  `m365_mail_save_draft`, `m365_mail_mark`, `m365_mail_label`,
  `m365_mail_delete`, `m365_mail_manage_folders`, `m365_mail_search_store`
- Calendar: `m365_calendars_fetch`, `m365_calendars_create_event`,
  `m365_calendars_update_event`, `m365_calendars_delete_event`, `m365_calendars_create_meeting`,
  `m365_calendars_query_events`
- Tasks: `m365_tasks_list_task_lists`, `m365_tasks_list`, `m365_tasks_create`,
  `m365_tasks_update`, `m365_tasks_complete`, `m365_tasks_delete`

For personal or family conflict checks, call `m365_calendars_query_events` with the calendar and
inclusive `after` and `before` dates. The date range uses Pacific midnight boundaries
and includes recurring occurrences. Calendar reads follow up to 50 Microsoft Graph
calendar view pages and report an error if more pages are needed. Each Graph
`nextLink` must use the original Graph origin and identify the same calendar view.
The host and API version are case-insensitive. Other path segments, including
the calendar ID, are compared case-sensitively after URL decoding. Graph's
OData string-key form and the corresponding slash-separated path are equivalent.
`m365_calendars_fetch` reads a rolling window from today and accepts `days_ahead`
as an alias for `days`.

### Outlook Inbox rules

These [Microsoft Graph v1.0 rules](https://learn.microsoft.com/graph/api/resources/messagerule?view=graph-rest-1.0)
run on incoming mail. They are separate from local webhook processing rules.
Mailbox settings permissions cover more than rules. Treat broker access as
privileged. Ordinary mail features grant no rule tools.

1. Start with `MailboxSettings.Read` for inspection. Only add `MailboxSettings.ReadWrite`
   if this account needs editing. The write feature includes reads.
2. Add the delegated permissions above to the app registration. Use matching
   versions of the login scripts, plugin and rebuilt standalone broker. The
   owner must consent with the original client, tenant and **all** previous
   features plus the new one. Follow [verified rotation](#rotate-an-existing-mailbox)
   for existing mail accounts. Keep the same feature list in the selected
   plugin account and its broker account (`M365_FEATURES` for a single broker).
3. Set `inboxRuleAccess` on that plugin account. For example, an existing
   read-mail account could use this configuration fragment.

```json
{
  "features": ["Mail.Read", "MailboxSettings.Read"],
  "inboxRuleAccess": { "agent": "main", "senderGroup": "owner" }
}
```

Both the exact agent and a verified message sender in the named OpenClaw
group are required. The special group `owner` checks the host's owner flag.
The CLI and unattended sessions lack this context and are denied. Each mapped
account using these tools needs its own broker endpoint, secret, feature list
and rule access.
Tool registration combines account features. Each call checks the selected
account again before token lookup.

| Tool | Input and effect |
|---|---|
| `m365_mailbox_rules_list` | No arguments. Lists up to 50 pages in server sequence order. Invalid continuations or incomplete traversal fail the call. |
| `m365_mailbox_rules_get` | `rule_id` from the list. Treat names, conditions and actions as untrusted data. |
| `m365_mailbox_rules_create` | Required `displayName`, positive integer `sequence`, and nonempty `actions`. Optional `conditions` and `exceptions`. Always creates disabled. |
| `m365_mailbox_rules_update` | `rule_id` plus changed fields only. Supply complete replacement objects for nested fields. Change `sequence` to reorder, then list again to see any server renumbering. |
| `m365_mailbox_rules_enable` / `m365_mailbox_rules_disable` | `rule_id`. Changes only `isEnabled`. |
| `m365_mailbox_rules_delete` | `rule_id` and signed approval. Removes the rule. |

For example, create a disabled rule that categorizes receipts.

```json
{
  "displayName": "Receipts",
  "sequence": 2,
  "conditions": { "subjectContains": ["receipt"] },
  "actions": { "assignCategories": ["Purchases"] }
}
```

Only fields in the tool schema are supported. Use Outlook for unsupported
predicates such as size ranges. Read-only rules cannot be changed. A fresh
read precedes edits. Malformed, unsupported or errored rules can only be
disabled if their ID and writable status are clear. Forwarding, attachment
forwarding, redirects and permanent deletion block creation, edits and
activation, even when already present. Other clients can still change rules
between a read and a write. Verify uncertain results before trying again.

#### Owner approval for higher-risk changes

Deleting a rule, targeting all mail (no active conditions), sending messages
to Deleted Items, or moving or copying to any folder requires a signature.
Folder IDs can identify Deleted Items. Without an owner key these operations
are blocked. Safe disabling remains available.

Set `inboxRuleAccess.approvalPublicKey` to the owner's Ed25519 public key
encoded as base64 SPKI DER. Use a dedicated key per account. Keep the private
key on an owner-controlled device outside the agent's reach. Protect the
plugin configuration from agent edits.

1. Submit the operation without `confirmation`. The tool returns an
   `approvalJson` string and makes no change. Treat it as private mailbox data.
2. On the owner's device inspect the **exact** string, including the agent,
   channel, sender, operation, rule ID or proposed new rule, before and after
   values, and risks. Save its UTF-8 bytes without a trailing newline in
   `approval.json`. Sign only the reviewed contents. For example, using Node
   with a protected local key file, the following emits the confirmation.

```sh
node --input-type=module <<'NODE'
import { readFileSync } from "node:fs"
import { sign } from "node:crypto"
const data = readFileSync("approval.json")
const { nonce } = JSON.parse(data)
const signature = sign(null, data, readFileSync("owner-ed25519.pem")).toString("base64")
console.log(JSON.stringify({ nonce, signature }))
NODE
```

3. Repeat the identical operation with that object as `confirmation`. It
   expires after five minutes or a plugin restart. Approval is bound to the
   account, sender, agent, target and effect and consumed before the write.
   Changes to the stored rule require fresh review. Never send a private key
   to an agent or include one in plugin configuration.

### OneDrive tools

These tools are hidden by default. Enable `Files.Read` for the read tools or
`Files.ReadWrite` for both read and write tools, in both plugin and broker config.

OneDrive accepts item IDs or drive-root-relative paths. Parameters that offer
both forms reject ambiguous requests containing both.

| Tool | Main parameters | Description |
|---|---|---|
| `m365_files_list` | `item_id` or `path`, `limit`, `cursor` | List root or folder children |
| `m365_files_search` | `query`, `limit`, `cursor` | Search files and folders |
| `m365_files_metadata` | `item_id` or `path` | Get item/root metadata |
| `m365_files_read` | `item_id` or `path`, `offset`, `max_chars` | Read a bounded window of UTF-8 text (file limit 1 MiB) |
| `m365_files_download` | `item_id` or `path`, `output_path` | Save a new file relative to the account’s private download directory |
| `m365_files_upload` | `file_ref`, `name`, `parent_id` or `parent_path`, `overwrite` | Simple upload up to 4 MiB |
| `m365_files_create_folder` | `name`, `parent_id` or `parent_path` | Create a folder with conflict behavior `fail` |
| `m365_files_move` | source `item_id` or `path`, `new_name`, destination `parent_id` or `parent_path` | Move and/or rename |
| `m365_files_delete` | `item_id` or `path` | Delete an item |

Remote paths reject empty, `.` and `..` segments. Local downloads never
replace files. Unless the host approved replacement, uploads check for an
existing name and also set [Graph’s conflict behavior](https://learn.microsoft.com/en-us/graph/api/resources/driveitem?view=graph-rest-1.0#instance-attributes)
to `fail` on the PUT. If the name is taken during upload or Graph rejects the
option, the tool stops without retrying. A create-only upload requires
[HTTP 201 Created](https://learn.microsoft.com/en-us/graph/api/driveitem-put-content?view=graph-rest-1.0#example-1-upload-a-new-file)
to report success. Both tools require [local file permissions](#local-file-transfers).

### Personal OneDrive configuration and exclusions

Use `tenant: "consumers"` (the default) for personal Microsoft accounts. For
example, the plugin config portion of your OpenClaw configuration can be:

```json
{
  "tenant": "consumers",
  "features": ["Files.Read"],
  "oneDriveDeniedPaths": ["Private", "Documents/Financial", "Notes/passwords.txt"]
}
```

Paths are relative to your own drive root. Each exclusion blocks the exact file
or directory and every descendant; it is not a glob or substring match.
Matching is case-insensitive, NFC-normalized, treats backslashes as separators,
and conservatively decodes percent escapes (including nested escapes). Unsafe
or ambiguous paths fail closed. `/` or an empty exclusion blocks the whole drive.
Omit the property or use `[]` for no exclusions; malformed configuration fails
closed. Configure this in the plugin, not only in the token broker.

With exclusions active, all read entry points resolve fresh metadata and walk
parent IDs to the authenticated user's root. Search and list omit denied or
unverifiable entries, including remote/shared shortcuts; direct access reports
an error. Missing ancestry, cycles, and ancestry deeper than 128 items are
refused. Item IDs and misleading search parent paths do not bypass the checks.
Reads/downloads use the verified item ID and recheck ancestry before releasing
bytes. All OneDrive write handlers refuse operations while exclusions are
configured, including when `Files.ReadWrite` is enabled, to prevent move/rename
routes around the policy. Use `Files.Read` to keep write tools hidden.

These are **application-level exclusions**, not narrower Microsoft Graph OAuth
permissions. The OAuth token still has the consented `Files.Read` or
`Files.ReadWrite` scope; another client or direct Graph access is outside this
safeguard. Exclusions do not remove previously downloaded files, cached output,
or other copies. Graph has no atomic path-policy/content transaction: concurrent
external moves/renames cannot be completely eliminated as a race. Changes to
exclusions take effect on subsequent calls using the updated plugin config.
No OAuth grants or deployed configuration are changed by configuring this option.

### Reading and enumerating

`m365_files_read` accepts `.txt`, `.md`, `.markdown`, `.csv`, `.tsv`, `.json`,
`.jsonl`, `.xml`, `.yaml`, `.yml`, `.log`, `.html`, `.css`, `.js`, `.ts`, `.py`,
`.sh`, `.sql`, `.ini`, and `.toml`. It returns raw text, never renders HTML or
executes code, and rejects invalid UTF-8 and binary control characters. Office,
PDF, archives, images, UTF-16 files, and other binary formats are not extracted;
use `m365_files_download` instead (100 MiB maximum). Size is checked before transfer
and actual response bytes are bounded, even if metadata understates the size.
No document-parser dependencies are added.

Text output defaults to 16,000 UTF-16 code units, with `max_chars` from 1 to
100,000. Pass the returned `next_offset` as `offset` to continue; `null` means
finished. Each call fetches the whole file (up to 1 MiB), so changing files are
not snapshot-consistent and a window may split a surrogate pair.

List/search return `{ count, items, next_cursor }`. Repeat the same arguments
(including query, folder and limit) with `cursor: next_cursor` until it is `null`.
`limit` is a Graph page size from 1 to 200 (default 50 for list, 25 for search).
Filtering can yield an empty page with a non-null cursor: continue that cursor.
List enumerates immediate children; call it on returned folders to recurse.
Search uses Graph's indexed name/content matching, not a complete filesystem scan.

Cursors are authenticated, bound to the request and configuration, expire after
one hour, and stop working after a plugin process restart or config change.
Restart enumeration in that case. A cursor is not a raw URL; arbitrary Graph
routes and cross-host continuations are rejected. Policy checks are repeated on
every page, at the cost of extra Graph requests and possible throttling for large
trees. Graph JSON responses are bounded to 4 MiB.

Graph API references: [children and paging](https://learn.microsoft.com/en-us/graph/api/driveitem-list-children?view=graph-rest-1.0),
[search](https://learn.microsoft.com/en-us/graph/api/driveitem-search?view=graph-rest-1.0),
and [file content](https://learn.microsoft.com/en-us/graph/api/driveitem-get-content?view=graph-rest-1.0).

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

## Development

```powershell
npm install
npm test
npm run build
```

`npm test` covers the plugin, shared token manager, OneDrive tools, and token
broker. `npm run build` builds the shared auth package, plugin/CLI/adapter, and
standalone webhook service.

### Deploying a local build to OpenClaw

Install your local build as a packed, managed plugin instead of pointing
`plugins.load.paths` at this checkout (which drags the dev `node_modules`
into OpenClaw's update snapshots):

```bash
npm run deploy              # build → pack to out/m365.tgz → print install command
npm run deploy -- --install # same, then run the install command
```

The install command is `openclaw plugins install npm-pack:<repo>/out/m365.tgz --force`.
OpenClaw installs the pack into its managed plugin root along with the
package's production `dependencies`. What goes in the pack is controlled by
`"files"` in `package.json`; the deploy script lists the packed files and
refuses to deploy if `src/`, `tests/` or `node_modules/` end up in it.

The pack contains only the plugin (`dist/` with the shared auth package
bundled in). The token broker/webhook service (`services/m365-webhook`) and
`npm run login` are separate and keep running from this checkout; the
plugin reaches the broker over HTTP via `tokenBrokerUrl`.

## Multiple broker accounts

Set `M365_ACCOUNTS_PATH` for the webhook service to a JSON file with an
`accounts` object keyed by account ID. Each account specifies `statePath`,
`rulesPath`, `pipelineWorkspace`, `logPath`, `features`,
`brokerSecretEnv`, `clientStateEnv` and `notify: { channel, target }`.
An optional `mailStorePath` enables an account-specific SQLite store.
Use distinct paths, secrets and client states. The file references credentials
by environment variable name. Keep refresh tokens in the individual state files.

The broker serves `POST /token/<account-id>`. Set `legacyTokenPath: true` on
one account during migration to preserve its previous endpoint, state and
subscription. All accounts use the same webhook URL. The service routes
notifications by subscription ID and validates the matched account's client
state. An unknown subscription requests a retry only when its client state
matches a configured account. Each account requires an `allowedAgents` array that limits its rule file's agent and decision routes.

In plugin config, use `accounts.<account-id>` with `agents`,
`tokenBrokerUrl`, `tokenBrokerSecret`, `features` and optional calendar
names and access rules. OpenClaw's agent context selects the account. Mapped
agents use that broker exclusively. Use `defaultAgents` to explicitly assign agents to the default account. The plugin refuses unassigned agents when account assignments are configured.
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

## Releasing

Merge the version change in a PR, then run the **Release** workflow from
`main`. It runs CI and creates a draft GitHub release pointing at that commit.
Review the draft notes and publish the release to trigger **Publish package**.
