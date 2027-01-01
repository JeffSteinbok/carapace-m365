# Use Carapace M365 without OpenClaw

Run Outlook, calendar, Microsoft To Do and OneDrive commands from a terminal or script. You need Node.js and a Microsoft account. A single user can sign in directly without a Gateway, token broker, webhook or OpenClaw configuration.

This walkthrough uses Bash on macOS or Linux and Node.js 24. It reads your inbox. The command prints private mail data, so use a private terminal and keep the output out of logs.

## Build and discover commands

Use a source checkout for the login helper. Run the examples from the repository root.

```bash
git clone https://github.com/JeffSteinbok/carapace-m365.git
cd carapace-m365
npm install
npm run build
export M365_FEATURES=Mail.Read
node dist/bin/m365.js --help
npm run login -- --list-features
```

The generated CLI lives at `dist/bin/m365.js`. The package also exposes it as `carapace-m365` when installed on your PATH. Use the full command name first and put flags after it. Help lists commands for the enabled features. It does not check Microsoft consent.

## Sign in directly with a personal account

Use a fresh shell without broker settings or other Microsoft credentials. The bundled public client uses the `consumers` tenant. For a custom app, see [app registration](custom-app-registration.md) and use the same `M365_CLIENT_ID` and `M365_TENANT` for login and subsequent commands.

### First run

Use a new private directory for this account. If you already have a state file, skip to [Later runs](#later-runs). The login helper opens a browser on this computer and listens on localhost. Confirm the account in the browser before consenting to mail read access.

```bash
(
  set -eu
  umask 077
  dir="$HOME/.config/carapace-m365/personal"
  mkdir -p "$dir"
  chmod 700 "$dir"
  export M365_DIRECT_TOKEN_STATE_PATH="$dir/state.json"
  export M365_FEATURES=Mail.Read
  test ! -e "$dir/state.json" || { echo "State already exists"; exit 1; }
  npm run login -- --features "$M365_FEATURES" --token-file "$dir/seed"
  M365_REFRESH_TOKEN="$(cat "$dir/seed")" \
    node dist/bin/m365.js m365-mail-list-inbox --json
  test -s "$dir/state.json" && rm "$dir/seed"
)
```

For sign-in from another device, add `--device-code` after the npm argument separator (`--`) with a client that supports public client flows.

The seed contains a raw refresh token. The CLI saves it in a private JSON state file and updates that file when Microsoft rotates the token. **Both files contain plaintext credentials.** Keep them outside Git and shared or synced folders. Avoid shell tracing. The state file takes precedence over a new seed. Never use the seed as the state file.

### Later runs

```bash
export M365_FEATURES=Mail.Read
export M365_DIRECT_TOKEN_STATE_PATH="$HOME/.config/carapace-m365/personal/state.json"
node dist/bin/m365.js m365-mail-list-inbox --json
```

Expect a JSON object with a `messages` array, a count and a truncation indicator. An empty inbox is valid. Check the process exit status before consuming output. Use one process at a time per direct state file. Give each account its own state path. Without an explicit path the default is `~/.openclaw/state/m365-direct-token.json`, even for the standalone CLI.

## Use an existing broker instead

For concurrent scheduled jobs or a mailbox already managed by the webhook service, let one broker handle refreshes. A script needs its account's broker URL, matching secret and enabled features. Supply the secret through your runner's private environment. Do not pass refresh tokens to broker clients.

```bash
export M365_TOKEN_BROKER_URL=https://broker.example.org/token/personal
export M365_FEATURES=Calendars.Read
: "${M365_TOKEN_BROKER_SECRET:?Supply this account’s broker secret first}"
node dist/bin/m365.js m365-calendars-fetch personal 7 --json
```

Replace the example URL with your account route. See [broker setup](../services/m365-webhook/README.md). Use a separate environment for each account. This CLI selects one account per invocation from its configuration. It does not inherit an OpenClaw agent's identity, allowlist or approval hooks. Keep credentials away from untrusted callers. Operations that require a trusted sender cannot be authorized by a CLI flag.

## Troubleshooting

- **Missing command** — Check `M365_FEATURES` and [optional tool settings](CONFIGURATION.md#optional-tools). For example, contact search needs both `Contacts.Read` and `M365_OPTIONAL_TOOLS=m365_contacts_search`. Run help again.
- **Access denied** — Check consent, the requested account and any broker allowlist. Enabling a feature locally does not grant access. For new direct consent use a fresh private profile, verify it, then retire the old credentials.
- **Login interrupted** — Check whether the seed or state file exists before starting over. Login refuses to overwrite an existing seed. Keep the state file if rotation already occurred.
- **Unexpected account** — Stop before making changes. Check for inherited broker variables and a reused state path. Never print secrets to diagnose routing.

See the [tool reference](TOOLS.md) for operations and [configuration](CONFIGURATION.md) for calendar names, file exclusions and optional capabilities.
