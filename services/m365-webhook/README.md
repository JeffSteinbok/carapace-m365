# Microsoft 365 webhook and token broker

This standalone process owns Microsoft Graph webhook delivery and token
brokering. It:

- receives Microsoft Graph inbox change notifications;
- runs messages through `carapace-mail-runtime`;
- owns and rotates the Microsoft OAuth refresh token;
- exposes authenticated `POST /token` to the root plugin;
- persists refresh-token and subscription state atomically;
- reuses/renews subscriptions across restarts.

Normal shutdown deliberately does **not** delete a valid Graph subscription.

## Plugin v3 and broker policy

A v3 plugin alias is independent of the existing broker account ID. Keep the
original `/token` or `/token/<id>` route, private bearer secret, application,
token state, subscription, client state, mail store and notification rules.
For example, public alias `sam` can continue using `/token/partner`.
Do not copy plugin `agents` maps into the service. Broker `allowedAgents`
still controls inbound dispatch. It does not grant interactive tools.

Use `review[].brokerFeatures` from the [offline migration report](../../docs/MIGRATION.md)
to compare each route’s explicit feature list with the broker’s independent
configuration. Include the broker lists in the inventory to flag missing or
excess scopes. The shared feature policy derives the allowed Graph scopes,
including implied reads. The service checks requested scopes and bearer
credentials independently. It never accepts a caller-supplied agent or
plugin feature list on the token endpoint. Protect the secret as authority
over all enabled account scopes. Review broker changes independently.
Changing a plugin alias alone needs no new subscription or OAuth grant.

## Build and run

CI runs on Node 24 with TypeScript 7 and Vitest 5. The optional SQLite mail
cache uses [node:sqlite](https://nodejs.org/api/sqlite.html). Node 22.5–22.12 requires the experimental SQLite flag.

From the `carapace-m365` repository root:

```bash
npm install
npm run build
node services/m365-webhook/dist/index.js
```

## Environment

| Variable | Default / fallback | Purpose |
|---|---|---|
| `M365_CLIENT_ID` | — | App registration client ID |
| `M365_CLIENT_SECRET` | — | Optional confidential-client secret |
| `M365_TENANT` | `consumers` | OAuth tenant such as `common` or a tenant ID |
| `M365_REFRESH_TOKEN` | — | Initial token, used when state has no token |
| `M365_FEATURES` | `Calendars.ReadWrite,Mail.ReadWrite,Mail.Send,Tasks.ReadWrite` | Authoritative comma-separated broker scope allowlist |
| `M365_TOKEN_BROKER_SECRET` | — | Required bearer secret for `/token` |
| `M365_TOKEN_BROKER_BIND` | `127.0.0.1` | HTTP bind address |
| `M365_TOKEN_BROKER_PORT` | `18790` | Shared broker/webhook port |
| `M365_TOKEN_BROKER_PATH` | `/token` | Token endpoint path |
| `M365_WEBHOOK_PORT` | `18790` | Shared broker/webhook port fallback |
| `M365_WEBHOOK_PATH` | `/m365/webhook` | Local Graph webhook path. The service also accepts Graph POST requests on `/`. |
| `M365_WEBHOOK_URL` | — | Required public HTTPS notification URL |
| `M365_WEBHOOK_CLIENT_STATE` | — | Required Graph notification validation secret |
| `M365_WEBHOOK_STATE_PATH` | `~/.openclaw/state/m365-webhook.json` | Token/subscription state |
| `M365_WEBHOOK_CONFIG_PATH` | `~/.openclaw/services/m365-webhook-config.json` | Mail-runtime rules |
| `M365_PIPELINE_WORKSPACE` | `~/.openclaw/services/mail-runtime` | Mail-runtime workspace |
| `NOTIFY_TARGET` | none | Required OpenClaw notification target |
| `NOTIFY_CHANNEL` | `discord` | OpenClaw notification channel |

Notifications and agent replies both go to `NOTIFY_CHANNEL`/`NOTIFY_TARGET`. A
rule action that hands an email to an agent (`prompt_email`) runs
`openclaw agent --deliver` with `--reply-channel` and `--reply-to` set to these,
so it works for a dedicated agent with no channel bindings of its own.
The webhook uses the account notification route for all `prompt_email` rules
and logs a warning on config load if a rule sets `reply_channel` or `reply_to`.

Use long independently generated values for `M365_TOKEN_BROKER_SECRET` and
`M365_WEBHOOK_CLIENT_STATE`. Neither is logged.

Set `M365_FEATURES` to the exact same normalized feature list used by the
plugin. Supported values are `Contacts.Read`, `Mail.Read`, `Mail.ReadWrite`, `Mail.Send`,
`Calendars.ReadBasic`, `Calendars.Read`, `Calendars.ReadWrite`, `Tasks.Read`, `Tasks.ReadWrite`,
`Files.Read`, `Files.ReadWrite`, `Notes.Create`, `Notes.Read`, `Notes.ReadWrite`,
`MailboxSettings.Read` and `MailboxSettings.ReadWrite`.
Contact access is off by default. Add delegated `Contacts.Read` and obtain
owner consent on the intended account before enabling contact search.
The plugin's [optionalTools](../../docs/CONFIGURATION.md#optional-tools) list
is local to the plugin. Never send tool names as broker scopes. Linked tasks
request `Mail.Read` and `Tasks.ReadWrite` together. Draft submission requests
`Mail.Read` and `Mail.Send` together. Both scopes must be allowed by the same
broker account. Protect its secret since a bearer can request allowed scopes
directly, outside plugin tool and confirmation checks.

Add `Calendars.ReadBasic` separately for personal and family free/busy.
Category and automatic reply operations use the existing mailbox settings
permissions and independent plugin opt-ins.

OneDrive history and sharing use only `Files.Read`. Each [OneNote tool](../../docs/TOOLS.md#optional-onenote-tools)
requests one delegated scope. Allow `Notes.Create` for creating pages,
`Notes.Read` for reading or searching and `Notes.ReadWrite` for appending.
Notebook and section discovery request `Notes.Create` when enabled or
`Notes.Read` on a read-only profile. No other scope is tried on failure.
OneNote features are independent and off by default. The Microsoft
`Notes.ReadWrite` grant itself permits changes beyond appending, so protect
the token endpoint even on a profile with only the append tool enabled.

Outside OneNote, write features imply their matching read
feature. `Mail.Send` is independent. OneDrive and mailbox settings scopes are denied
unless explicitly enabled. The latter cover more than Inbox rules. Keep
the separate plugin agent, sender and approval controls. Broker permission
does not enable tools or grant Microsoft consent.

The service creates and renews Inbox subscriptions and processes incoming
notifications only for accounts with `Mail.Read` or `Mail.ReadWrite`. After removal
of these features, existing subscriptions expire without renewal. A notification
must match both the stored subscription ID and the configured client state.
Graph message responses are limited to 8 MiB and attachment responses to
72 MiB including base64 encoding. Downloads allow 20 attachments, 25 MiB
per attachment and 50 MiB total per action.

For the older 1.7 to 2.0 migration, upgrade the broker, plugin, per-account `features`, `M365_FEATURES`
and consumers together. Follow the [checkout migration agent](../../.github/agents/m365-migrate.agent.md).

## Trusted forwarders

If another mail service forwards into this mailbox, Exchange often reports
`dmarc=fail` for unsigned mail. The forwarder rewrites the envelope sender
(SRS), so SPF no longer lines up with the From domain. The forwarder usually
checked the mail itself first, and Exchange keeps that verdict as
`Authentication-Results-Original`.

List the forwarder in the runtime config to use its verdict for `dkim_pass` and
`dmarc_pass` rule conditions:

```json
{
  "trusted_forwarders": [
    { "srs_domain": "srs.forwarder.example", "authserv_id": "forwarder.example" }
  ],
  "mail_rules": []
}
```

- `srs_domain`: the envelope sender domain the forwarder uses when relaying.
- `authserv_id`: the domain in the forwarder's own `Authentication-Results`
  headers. Subdomains such as `mx1.forwarder.example` match.

The forwarder's verdict is used only when Exchange's SPF check passed for
`srs_domain`, so a message sent directly to this mailbox can't claim it. Only the
forwarder's own leading headers count; copies written by the sender further down
are ignored. Without a matching forwarder, Exchange's verdict is used. Changes
are picked up on config reload.

## Account apps

With [multiple accounts](../../README.md#multiple-broker-accounts), each
entry in the `M365_ACCOUNTS_PATH` file can include an `app` object. For a
work account with a public client, add this field to the account entry.

```json
{
  "app": { "tenant": "organizations", "clientId": "YOUR_WORK_APP_ID" }
}
```

Use the same tenant and client ID as login. Set `tenant` to `consumers` for
the bundled personal app. For a confidential client, add
`"clientSecretEnv": "WORK_APP_SECRET"` inside `app` and provide that variable
to the service. Both `tenant` and `clientId` are required in an explicit app.
Omitting `clientSecretEnv` selects a public client even when the global
environment contains a secret. Without `app`, existing entries keep using
the service-wide client and tenant settings.

Keep a separate `statePath`, broker secret, notification client state and
feature list per account. Seed each account's own private state from its
sign-in. Multi-account mode never uses the global refresh token.

## Token endpoint

The plugin calls:

```http
POST /token
Authorization: Bearer <M365_TOKEN_BROKER_SECRET>
Content-Type: application/json

{"scopes":["Mail.Read"]}
```

Successful responses contain an access token, expiry and requested `scope`
names. Supply only `scopes` in the body. The authenticated route determines
the account. Query parameters and additional fields are refused. The endpoint accepts
only authenticated requests and delegated scope-name syntax, then checks every
scope case-insensitively against its own `M365_FEATURES` allowlist. Disallowed
or unknown scopes return JSON HTTP 403 without contacting Microsoft. Loopback
HTTP is the default; use HTTPS for any non-loopback broker URL.

All refreshes are serialized across scope sets. The broker checks reported
grants before saving a rotated `refresh_token` atomically. A rejected grant,
including a partial scope grant, returns HTTP 403 with `grant_denied`. Both
broker and client discard the cached token for that scope set. Check delegated
consent and sign in again if needed. A transient outage can still use an
unexpired token, but cannot restore one discarded after a denial.

This is one of three enforcement layers: plugin feature configuration controls
tool registration, this service independently controls broker scopes, and
Microsoft consent controls what the refresh token can actually obtain. None of
the layers expands either of the others.

## State

State JSON contains:

```json
{
  "refreshToken": "...",
  "subscriptionId": "...",
  "expirationDateTime": "...",
  "notificationUrl": "https://example.test/m365/webhook",
  "clientState": "..."
}
```

Writes use a same-directory temporary file and atomic rename. The service
requests mode `0600` for state files and `0700` for newly created directories
where supported. If `M365_MAIL_STORE_PATH` enables the optional SQLite cache,
the service restricts the database and its SQLite sidecar files to `0600` on
startup and creates missing parent directories with mode `0700`. Cached
messages are retained indefinitely.
The service never logs `clientState`. A changed notification URL or client
state causes the old subscription to be removed best-effort and replaced.

Once state contains `refreshToken`, it is authoritative over environment
variables. For incremental consent, stop the service and replace that field
while preserving subscription metadata, then restart.

## Proxy routing

Keep the public Graph webhook path unauthenticated at the proxy because Graph
validates through `validationToken` and `clientState`. Do **not** expose `/token`
through that unauthenticated route.

Example routing:

```json
{
  "path": "/m365/webhook",
  "target": "http://127.0.0.1:18790",
  "auth": "none"
}
```

The root plugin should call `http://127.0.0.1:18790/token` directly.

## Migration from openclaw-hub

Old executable:

```text
~/git/openclaw-hub/services/outlook-webhook/dist/index.js
```

New executable:

```text
~/git/carapace-m365/services/m365-webhook/dist/index.js
```

No change to `openclaw-hub` is required in this repository task. Update the
deployed service (systemd unit on Linux, LaunchAgent on macOS) separately after
this repository is installed and built.

### Linux (systemd --user)

Example user unit:

```ini
[Unit]
Description=OpenClaw Microsoft 365 Webhook and Token Broker
After=network.target

[Service]
ExecStart=/usr/bin/node %h/git/carapace-m365/services/m365-webhook/dist/index.js
Restart=on-failure
RestartSec=10
EnvironmentFile=%h/.openclaw/.env

[Install]
WantedBy=default.target
```

Then, outside this repository change:

```bash
systemctl --user daemon-reload
systemctl --user enable --now m365-webhook
systemctl --user status m365-webhook
```

### macOS (launchd)

Use a LaunchAgent in `~/Library/LaunchAgents/` (for example
`com.openclaw.m365-webhook.plist`) whose `ProgramArguments` are
`node --env-file=$HOME/.openclaw/.env $HOME/git/carapace-m365/services/m365-webhook/dist/index.js`
written out as absolute paths, with `RunAtLoad` and `KeepAlive` set and
`StandardOutPath`/`StandardErrorPath` pointing at a log file such as
`~/Library/Logs/openclaw-m365-webhook.log`. Then:

```bash
launchctl bootstrap gui/$(id -u) ~/Library/LaunchAgents/com.openclaw.m365-webhook.plist
launchctl kickstart -k gui/$(id -u)/com.openclaw.m365-webhook   # restart
launchctl print gui/$(id -u)/com.openclaw.m365-webhook          # status
```

Do not run multiple services with the same refresh token; competing rotation can
invalidate one process.
