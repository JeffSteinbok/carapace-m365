# Registering your own Microsoft 365 app

The current published client ID remains available, and the repository/app can be
renamed later without changing the plugin identity. Use your own Microsoft Entra app
registration when you need work/school accounts, a consent screen you control,
or a confidential-client deployment. The bundled app accepts only `consumers`.
For work, use the same custom app and tenant for login and refresh. A
[multi-account broker](../services/m365-webhook/README.md#account-apps)
can use a different registration and state file for each account.

## Public PKCE or confidential client

| | Public client + PKCE (recommended for local CLI use) | Confidential client |
|---|---|---|
| Client secret | None | Required |
| Redirect platform | Mobile and desktop application | Web |
| Redirect URI | `http://localhost` | `http://localhost` |
| Login | `npm run login -- --client-id ...` | Authorization-code flow with secret |
| Best fit | Desktop, CLI, personal server | Locked-down server able to protect a secret |

A public client ID is not a secret. A refresh token and token-broker secret are
sensitive and must be protected.

## Create the app registration

1. Open **Microsoft Entra ID → App registrations → New registration**.
2. Choose the supported account audience:
   - personal accounts only: login tenant `consumers`;
   - work/school and personal: login tenant `common`;
   - one organization: use that tenant ID.
3. Copy the **Application (client) ID**.
4. For public PKCE:
   - **Authentication → Add a platform → Mobile and desktop applications**;
   - add `http://localhost`;
   - enable **Allow public client flows**.
5. For a confidential client:
   - add `http://localhost` as a Web redirect;
   - create a secret under **Certificates & secrets** and protect its value.

## Add only the delegated permissions you want

Under **API permissions → Add a permission → Microsoft Graph → Delegated
permissions**, select only the capabilities you intend to use:

| Feature | Capability | Delegated permission |
|---|---|---|
| `Contacts.Read` | Search Outlook contacts when enabled in [optional tools](CONFIGURATION.md#optional-tools) | `Contacts.Read` |
| `Mail.Read` | Read mail and receive inbox webhooks | `Mail.Read` |
| `Mail.ReadWrite` | Move/flag/manage mail; also enables reads | `Mail.ReadWrite` |
| `Mail.Send` | Send/reply/forward | `Mail.Send` |
| `MailboxSettings.Read` | Inspect Inbox rules, master categories and automatic replies | `MailboxSettings.Read` |
| `MailboxSettings.ReadWrite` | Change rules, categories and automatic replies | `MailboxSettings.ReadWrite` and `MailboxSettings.Read` |
| `Calendars.ReadBasic` | Masked personal and family availability | `Calendars.ReadBasic` |
| `Calendars.Read` | Read calendars | `Calendars.Read` |
| `Calendars.ReadWrite` | Modify calendars; also enables reads | `Calendars.ReadWrite` |
| `Tasks.Read` | Read To Do tasks | `Tasks.Read` |
| `Tasks.ReadWrite` | Modify To Do tasks; also enables reads | `Tasks.ReadWrite` |
| `Files.Read` | Read/download OneDrive, inspect versions and sharing | `Files.Read` |
| `Files.ReadWrite` | Modify OneDrive; also enables reads | `Files.ReadWrite` |
| `Notes.Create` | Discover notebooks and sections and create pages | `Notes.Create` |
| `Notes.Read` | Discover notebooks, sections and pages, read and search text | `Notes.Read` |
| `Notes.ReadWrite` | Append text to existing pages | `Notes.ReadWrite` |
| Login-only | Issue refresh tokens during login | `offline_access` |

Version 2 uses these names for local feature selection. Login requests both
ReadWrite and Read for each writer outside OneNote. Select each Notes scope
individually for the [OneNote tools](TOOLS.md#optional-onenote-tools).
Mail.Send stays independent. Consent
does not replace per-account tool policy or local authorization. Mailbox
settings grants apply more broadly than Inbox rules.

Add `Calendars.ReadBasic` explicitly for masked free/busy even if you
already use `Calendars.Read`.

Do not add `.All` application permissions. This integration uses delegated
permissions as the signed-in user.

Adding permissions in Azure only makes them available for consent. It does
**not** grant access to an existing refresh token. After adding a permission,
run login again with the matching feature/scopes, complete consent, and replace
the broker-owned refresh token in its state file.

Work/school tenant policy may require administrator consent. Personal Microsoft
accounts usually allow user consent for these delegated permissions.

The default feature list is
`Calendars.ReadWrite,Mail.ReadWrite,Mail.Send,Tasks.ReadWrite`. It enables the core
behavior; OneDrive tools and broker scopes remain disabled until explicitly
configured.

## Public-client login examples

Choose one example and a new private output file for each sign-in. Login
refuses to save a partial grant, including a missing implied read scope.

```powershell
$env:M365_CLIENT_ID = "your-client-id"

# Mail only
npm run login -- --tenant common --token-file "$HOME/m365-new.private" --features Mail.ReadWrite,Mail.Send

# Calendar read-only
npm run login -- --tenant common --token-file "$HOME/m365-new.private" --features Calendars.Read

# OneDrive read-only
npm run login -- --tenant common --token-file "$HOME/m365-new.private" --features Files.Read

# Full OneDrive
npm run login -- --tenant common --token-file "$HOME/m365-new.private" --features Files.ReadWrite

# Existing Outlook features plus OneDrive
npm run login -- --tenant common --token-file "$HOME/m365-new.private" --features Calendars.ReadWrite,Mail.ReadWrite,Mail.Send,Tasks.ReadWrite,Files.ReadWrite
```

For personal-account-only apps, omit `--tenant common` or use
`--tenant consumers`. Exact delegated scopes can be requested with `--scopes`.

The resulting value should normally be owned by the webhook/token broker:

```text
M365_CLIENT_ID=your-client-id
M365_REFRESH_TOKEN=returned-refresh-token
M365_FEATURES=Calendars.ReadWrite,Mail.ReadWrite,Mail.Send,Tasks.ReadWrite
M365_TOKEN_BROKER_SECRET=long-random-bearer-secret
```

Use the same list in the plugin:

```json
{
  "features": ["Calendars.ReadWrite", "Mail.ReadWrite", "Mail.Send", "Tasks.ReadWrite"]
}
```

The list participates in three independent enforcement layers: plugin tool
registration, the broker's authoritative scope allowlist, and Microsoft
consent. Configure the same features in the first two layers, then consent to
their scopes. Unknown features and scopes fail closed.

## Confidential-client authorization

Use the same feature-specific scope list, plus `offline_access` and `openid`, in
the authorization request:

```text
https://login.microsoftonline.com/common/oauth2/v2.0/authorize
  ?client_id=YOUR_CLIENT_ID
  &response_type=code
  &redirect_uri=http%3A%2F%2Flocalhost
  &response_mode=query
  &scope=Mail.ReadWrite+Mail.Send+offline_access+openid
```

Exchange the code at:

```text
POST https://login.microsoftonline.com/common/oauth2/v2.0/token
Content-Type: application/x-www-form-urlencoded

client_id=YOUR_CLIENT_ID
client_secret=YOUR_CLIENT_SECRET
code=THE_AUTHORIZATION_CODE
redirect_uri=http://localhost
grant_type=authorization_code
scope=Mail.ReadWrite Mail.Send offline_access openid
```

Configure `M365_CLIENT_SECRET` in the broker. The
shared token module omits `client_secret` entirely for public clients.

## Incremental consent and broker state

When expanding permissions:

1. Add only the delegated permissions needed by the selected account.
   For Inbox rule writes request both mailbox settings scope names. Microsoft
   supports these permissions on [personal accounts](https://learn.microsoft.com/graph/api/mailfolder-post-messagerules?view=graph-rest-1.0).
2. Build the plugin and standalone broker with the same feature policy. Back up
   private state and stop all token writers before rotating an existing account.
3. Use the same client and tenant. Have the account owner complete interactive
   login with the full previous feature list plus the new feature. A list given
   to `--features` replaces the defaults. `--scopes` takes precedence.
4. For an existing mail account, follow the
   [verified rotation instructions](../README.md#rotate-an-existing-mailbox).
   This path needs mail read access to
   verify the expected Inbox. It checks every delegated grant before replacing
   the env seeds and active broker state, then expires the cached subscription
   so the broker renews it. For a new account use a new private token file.
5. Align the account's plugin and broker features and restart the broker.
   Check subscription renewal, existing tools and account isolation. Keep
   other accounts and their grants unchanged. To undo a change, disable the
   added capability and restore compatible versions and configuration.
   Follow the private backup instructions before restarting any writer.
   Revoking a Microsoft grant is separate and can disrupt existing access.

The plugin must not keep a separate refresh token when broker mode is enabled.
That prevents competing refresh-token rotations.

Direct mode is only supported for a single plugin process. It owns a separate
durable token state file. Set `directTokenStatePath` explicitly for each named account. Deployments with multiple plugin
processes must use the broker so refresh-token rotation has one owner.
