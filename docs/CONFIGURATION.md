# Configuration

> **v3 breaking change.** Start with the [migration guide](MIGRATION.md). The only plugin config key is `accounts`. Every field below belongs on an individual named account. Environment values in this table apply only to the single-user standalone CLI. OpenClaw may resolve configured secret references.

| Account field | Single-user CLI | Purpose |
|---|---|---|
| `accounts` key | `M365_ACCOUNT_ALIAS` | Public label in tools and results. In environment mode it is display-only |
| `agents` | Unavailable | Agent ID to feature list. Omission grants nothing |
| `toolAgents` | Unavailable | Additional restrictions keyed by exact tool name |
| `mailStorePath` | `M365_MAIL_STORE_PATH` | Absolute path of this account’s private SQLite store |
| `inboxRuleAccess` | Unavailable | Exact Inbox rule agent, sender group and owner approval key |
| `clientId` | `M365_CLIENT_ID` | Azure application/client ID |
| `clientSecret` | `M365_CLIENT_SECRET` | Optional confidential-client secret |
| `refreshToken` | `M365_REFRESH_TOKEN` | Direct-mode refresh token |
| `directTokenStatePath` | `M365_DIRECT_TOKEN_STATE_PATH`, then `~/.openclaw/state/m365-direct-token.json` | Direct-mode durable token state |
| `tenant` | `M365_TENANT`, then `consumers` | OAuth tenant such as `consumers`, `common`, or a tenant ID |
| `tokenBrokerUrl` | `M365_TOKEN_BROKER_URL` | Broker `/token` URL |
| `tokenBrokerSecret` | `M365_TOKEN_BROKER_SECRET` | Broker bearer secret |
| `features` | `M365_FEATURES`, then `Calendars.ReadWrite,Mail.ReadWrite,Mail.Send,Tasks.ReadWrite` | Enabled tool capabilities; use the same list in the broker |
| `optionalTools` | `M365_OPTIONAL_TOOLS` (CLI) | Individual [additional tools](#optional-tools), all off by default |
| `oneDriveDeniedPaths` | `M365_ONE_DRIVE_DENIED_PATHS` (CLI JSON array) | Block [OneDrive paths and descendants](TOOLS.md#personal-onedrive-configuration-and-exclusions) and disable file writes |
| `personalCalendarNames` | `M365_PERSONAL_CALENDAR_NAMES` | Extra comma-separated personal calendar names |
| `familyCalendarNames` | `M365_FAMILY_CALENDAR_NAMES` | Extra comma-separated family calendar names |
| `familyCalendarIdHash` | `M365_FAMILY_CALENDAR_ID_HASH` | Require the first configured family name and the SHA-256 digest of its Graph ID |
| `maskPrivateFamilyEvents` | `M365_MASK_PRIVATE_FAMILY_EVENTS` (CLI) | Mask private family entries, including missing sensitivity, and protect them against targeted changes |
| `mailSignature` | `M365_MAIL_SIGNATURE` (CLI JSON) | Optional [account signature](#mail-signatures) |
| `mailAttachmentAccess` | Off | [Allowlisted report paths for an agent](#attaching-published-reports) |
| `localTransfers` | Off | [Per-account local file permissions](#local-file-transfers) |
| `access` | — | Optional per-calendar read/write access control (see below) |

## Optional tools

List each [optional tool](TOOLS.md#optional-mail-contacts-and-to-do-tools)
by its full underscore name inside the relevant
`accounts.<id>`. Omitted lists enable none. Mapped accounts inherit no
opt-ins. For example, a read-only account could use this fragment.

```json
{
  "features": ["Contacts.Read", "Mail.Read"],
  "optionalTools": ["m365_contacts_search", "m365_mail_thread"]
}
```

For the standalone CLI set `M365_FEATURES=Contacts.Read,Mail.Read` and
`M365_OPTIONAL_TOOLS=m365_contacts_search,m365_mail_thread` in that
account's environment. Run `carapace-m365 m365-contacts-search --query Sam --json`
to search. Each account still needs matching features on its broker and
complete delegated grants. To add `Contacts.Read`, update the app registration
and follow [owner consent and rotation](../README.md#rotate-an-existing-mailbox)
with all required features. Tool names belong only in the plugin or CLI.
Removing a name disables that tool without revoking the underlying permissions.

For [calendar](TOOLS.md#optional-calendar-tools) and
[mailbox settings](TOOLS.md#optional-mailbox-settings) operations, add only
the individual names you need. Keep existing features when extending an
account. New permissions need matching delegated consent, login and broker
configuration. `Calendars.ReadBasic` is independent of calendar reads and
writes. A profile with just this feature can use masked free/busy without
exposing the full event tools. Mailbox settings permissions also cover Inbox
rules. Review agent assignments and rule policy before enabling them.

For personal [OneDrive history and sharing](TOOLS.md#optional-onedrive-history-and-sharing)
and [OneNote](TOOLS.md#optional-onenote-tools), a read-only profile could use
the following settings. Preserve any existing exclusions and other required
features when extending a profile.

```json
{
  "features": ["Files.Read", "Notes.Read"],
  "oneDriveDeniedPaths": ["Private"],
  "optionalTools": [
    "m365_files_versions", "m365_files_sharing", "m365_notes_notebooks",
    "m365_notes_sections", "m365_notes_pages", "m365_notes_read", "m365_notes_search"
  ]
}
```

For the CLI, supply the same exclusions as a JSON array in
`M365_ONE_DRIVE_DENIED_PATHS`, for example `'["Private"]'` in a POSIX shell.
Each CLI process uses its own environment. OneDrive exclusions cover file
tools only. OneNote has independent delegated access to notebook content.
Leave OneNote disabled if these grants would expose restricted material.
To create pages, add `Notes.Create` and `m365_notes_create`. To append, add
`Notes.ReadWrite` and `m365_notes_append`. Use the same features for
[login and the broker](../README.md#least-privilege-permissions).

## Mail signatures

Set `mailSignature` inside the individual `accounts.<alias>` entry. Omit the setting to leave a mailbox unsigned.
Choose one source per mailbox.

| Source | Example setting |
|---|---|
| Text | `"mailSignature": { "text": "Sam Lee\nCustomer support" }` |
| HTML fragment | `"mailSignature": { "html": "<strong>Sam Lee</strong><br>Customer support" }` |
| Private UTF-8 file | `"mailSignature": { "file": "/srv/signatures/sam.html", "contentType": "html" }` |

File content defaults to text regardless of extension. The gateway reads the
file each time the signature is needed. Use a canonical absolute path to a
nonempty regular file of at most 64 KiB. Keep the file and its directory
private to the gateway user (Unix modes `0600` and `0700`, or equivalent
private ACLs on Windows). Use visible names, with no symlinks or hard links.
Keep all ancestors under operator control. Store signatures outside agent
workspaces, host state, credentials, report directories, local transfer roots
and Outlook attachment directories for **all** accounts. A file error stops
the operation before authentication or draft creation. Tools cannot select a
file path.

Use only content intended for recipients. HTML is included as supplied.
For the standalone CLI, set `M365_MAIL_SIGNATURE` to the JSON object itself,
for example `export M365_MAIL_SIGNATURE='{"text":"Sam Lee"}'`. See
[per-message controls](TOOLS.md#mail-signatures) to override or skip it.
No additional Graph permissions are required.

## Account routing

Use public aliases of 1–32 ASCII letters, digits, underscores or hyphens
beginning with a letter. Avoid JavaScript object member names. Aliases must
be distinct even when lowercased. Supply their exact spelling in calls.
The following plugin configuration gives `shared` two calendar choices and
a single inbox. Only `main` can read a full message.

```json
{
  "accounts": {
    "alex": {
      "tokenBrokerUrl": "https://broker.example.invalid/token",
      "tokenBrokerSecret": "<alex-secret>",
      "features": ["Calendars.ReadWrite", "Mail.Read"],
      "agents": { "main": ["*"], "shared": ["Calendars.Read", "Mail.Read"] },
      "toolAgents": { "m365_mail_read": ["main"] },
      "access": {
        "calendars": {
          "personal": { "read": ["*"], "write": [{ "agent": "main", "sender": "owner" }] }
        }
      }
    },
    "sam": {
      "tokenBrokerUrl": "https://broker.example.invalid/token/partner",
      "tokenBrokerSecret": "<sam-secret>",
      "features": ["Calendars.Read"],
      "agents": { "shared": ["Calendars.Read"] }
    }
  }
}
```

- Set `features` explicitly, using [canonical names](TOOLS.md#feature-and-tool-matrix). An empty list disables the account. Unknown features, unknown tool restrictions, legacy fields, mixed auth modes and shared credentials or routes block startup.
- For each operation the plugin intersects account and agent features after expanding implied reads. `["*"]` includes all present and future enabled account features. Use it alone. It does not bypass the operation’s required scopes, optional opt-ins, host tool policy or resource checks. An omitted agent and `[]` both grant nothing.
- `toolAgents` restricts a named operation to listed account members. An empty list disables that tool. Other tools follow the feature policy. Review related operations separately, including local store search, attachment access and optional mail readers.
- Each tool schema shows eligible aliases only. Execution checks permissions again. With one choice, `account` is optional. With multiple choices, name one explicitly. A denied account, sender, path or calendar never triggers a fallback. Results identify the selection, for example `"account": {"alias":"alex","access":"Mail.Read"}`.
- Configure both broker fields, or set a unique absolute direct state path. Each named account owns its credentials, signature and resource settings. Never reuse a broker route, secret, direct state, local mail store or writable directory. Use separate approval keys, keep the state paths stable through upgrades and reload tools after policy changes.
- A shared agent can access both accounts for every participant unless a trusted control restricts the operation. Keep per-person consent in host policy, including approval for destructive operations. Caller-supplied agent and sender fields are rejected.

Direct login with the bundled client supports `consumers` only. Other tenants
require a custom registration and a dedicated `directTokenStatePath`.
Keep work and personal configuration, refresh tokens and state files separate.
For a shared broker, configure [account apps](../services/m365-webhook/README.md#account-apps).

## Calendar deletion and attachment storage

OpenClaw requests capability consent at install. Microsoft Graph delegated
permissions and the plugin's [feature settings](../README.md#least-privilege-permissions)
control which account operations are available.

- Calendar event deletion and cancellation are off by default. Set
  `allowCalendarDeletion: true` for the assigned account only if it needs
  those operations. The tool requires one Graph event ID, the same ID as
  `confirm_event_id` to check the intended target, and calendar write access
  on the selected named account. Obtain explicit user confirmation before calling
  the tool. Deleting an organizer's event may notify attendees.
- To let an account save Outlook attachments locally, set
  `attachmentSaveDirectory` to an existing private absolute directory
  controlled by the gateway operator, on a filesystem that supports hard
  links. Use a distinct directory for each account. On Unix, set mode `0700`
  to keep attachment names and contents private. The tool saves new files only and reports existing
  names it skipped. Omit `output_dir` or pass that same configured directory.
  The tool checks up to 50 pages of metadata (1 MiB each, 1,000 entries total) and downloads
  matching files up to 25 MiB each, 50 MiB total and 20 files per call.
  Check `truncated` and `warnings` for skipped sizes or limits.

Set these options under `accounts.<alias>`.

## Local file transfers

**Migration for 1.7.1.** Local draft attachments, sent attachments, OneDrive
uploads and OneDrive downloads start disabled. Remove retired `localFileRoots` entries before loading v3. For recurring reports, keep using absolute paths in `attachment`
after configuring [mail attachment access](#attaching-published-reports).
For other files, migrate jobs to host-issued references. Mail without attachments and cloud-only OneDrive tools keep their
existing feature checks. No new Microsoft scopes or sign-in are needed for the
local controls. Outlook attachment saving retains its separate setting above.

Set only the needed keys under the selected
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
existing absolute workspace.

For downloads only, set `"localTransfers": { "downloadRoot": "scratch/onedrive" }`
on the selected account to use a directory inside the calling agent's workspace.
Pre-create that private directory (mode `0700`) in each permitted workspace.
Keep it separate from host state and all other transfer directories. Every
agent authorized to download with that account can use its own workspace.
Absolute download roots must still be outside the workspace.

**Approving an outbound file.** The trusted operator reviews the file and
destination, then runs the packaged helper as the gateway user outside the
agent environment. Keep the helper, approval directory and gateway shell
inaccessible to agents. Never pipe model-generated JSON directly to the helper.
For a send from the `alex` account, run this from the package directory

```sh
node dist/approve-transfer.js <<'JSON'
{
  "account": "accounts.alex",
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
used once. The approval uses `accounts.<alias>` and the tool call uses the bare alias.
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
  result echoes the supplied path. Workspace downloads also accept an absolute
  path inside the configured folder. The limit is 100 MiB. Treat downloaded
  contents as untrusted.

## Attaching published reports

For a recurring report, configure `mailAttachmentAccess` inside one `accounts.<id>` entry. This grants one named agent standing read access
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

## Calendar access control

Keep personal and family names distinct. The plugin checks the whole calendar
list on every call, even without access rules or private-event masking. It
matches configured names first, then the built-in names `Calendar` and
`Personal` for personal calendars and `Family V2`, `Your Family` and `Family`
for family calendars. Matching ignores case and surrounding whitespace.

If any name matches both roles, an ID has conflicting names, or Outlook's
default calendar matches a family name, all calendar tools stop before
reading event details or changing events. This includes lower-priority
matches. Remove overlapping aliases or rename the calendars in Outlook.
Queries without a calendar and meeting invitations use Outlook's actual
default ID. If the list doesn't identify it, the plugin checks
`GET /me/calendar?$select=id`. An unverifiable default stops the call.

For a shared calendar, set `familyCalendarIdHash` separately on each account.
Independently verify the intended share and hash the exact Graph ID as UTF-8
without a newline. Use lowercase hexadecimal. Keep the digest private. Put
the expected display name first in `familyCalendarNames`. Every calendar
operation then requires that exact pair, a unique inventory, and agreement
between the first personal match, the single listed default and
`GET /me/calendar?$select=id`. A rename, missing share or replacement blocks
even personal operations until you verify the mapping again. Other aliases
still count for collision checks. Pinned accounts reject event parents
outside these two calendars even with an `other:` grant or no CLI ACL.
Omit the digest to keep the name priority behavior above. A CLI profile
must contain its own pins because it replaces environment configuration.

Add an `access` block to restrict which agents and verified senders can read
or write each calendar. The calendar ids are `personal` (the default calendar)
and `family`. The rules come from
[carapace-plugin-sdk](https://github.com/JeffSteinbok/carapace-plugin-sdk#call-context-and-access-control-v31):

- **A grant** is `"*"` or `{ "agent": ..., "sender": ... }`. Every field in a grant must match, and any one matching grant allows the call.
- **`agent`** is an OpenClaw agent id.
- **`sender`** names an OpenClaw root-config `accessGroups` entry (`type: "message.senders"`), or the special name `"owner"`.
- **Turns with no sender** (cron, `openclaw agent`, heartbeat) match only grants with no `sender` field.
- **No `access` block** on a named account allows eligible reads on personal and family calendars. Writes need explicit grants. Private family details are masked by default.
- **Default-deny** applies once `access.calendars` exists. An unlisted calendar, or an op with no grant list, is denied.

```json
{
  "accessGroups": {
    "trusted": { "type": "message.senders", "members": { "imessage": ["+14255550100", "owner@example.com"], "discord": ["123456789012345678"] } }
  },
  "plugins": {
    "entries": {
      "m365": {
        "config": {
          "accounts": {
            "alex": {
              "features": ["Calendars.ReadWrite"],
              "agents": { "main": ["Calendars.ReadWrite"], "family": ["Calendars.Read"] },
              "tokenBrokerUrl": "https://broker.example.invalid/token/alex",
              "tokenBrokerSecret": "<alex-secret>",
              "access": {
                "calendars": {
                  "family":   { "read": ["*"], "write": ["*"] },
                  "personal": { "read": [{ "agent": "main" }, { "sender": "trusted" }], "write": [{ "agent": "main" }] }
                }
              }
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
| `m365_calendars_fetch` | read on `calendar`. With `all` (the default), only readable calendars are returned, and `omitted_calendars` lists the rest. Access is denied when none are readable |
| `m365_calendars_free_busy`, `m365_calendars_instances` | read on the selected calendar |
| `m365_calendars_edit`, `m365_calendars_cancel`, `m365_calendars_rsvp` | write on the selected calendar, verified against the event parent. Cancellation also requires `allowCalendarDeletion` |
| `m365_calendars_query_events` | read on `calendar` (`personal` when omitted), in every mode: date range, text, `uid`. An explicit `calendar` now scopes `uid` and text queries to that calendar |
| `m365_calendars_create_event` | write on `calendar` (default `personal`) |
| `m365_calendars_create_meeting` | write on `personal` |
| `m365_calendars_update_event`, `m365_calendars_delete_event` | Always verify the parent via `GET /me/events/{id}/calendar` and require write access to that calendar. With access rules, other calendars require an explicit `other:<name>` grant. Deletion and cancellation also require the safeguards above |

Denials omit the sender, agent and unrelated calendar names. The standalone
CLI uses [operator configuration](CLI.md) without a host identity. It cannot
select an agent or supply trusted sender information.
