# Moving from v2 to v3

> [!WARNING]
> **3.0.0 breaks plugin configuration and agent permissions.** Keep the pinned v2 plugin and broker running while you validate private copies. Never load both plugin versions. The validator cannot authorize deployment, consent or account expansion.

## Compare complete examples offline

The [v2 configuration](examples/v2.json) and [equivalent v3 configuration](examples/v3.json) include the OpenClaw wrapper, an explicit primary, a second broker route, calendar restrictions and fake secrets. The [inventory](examples/inventory.json) includes a job, unassigned agents and a separate copy of each broker's features. Run from a built checkout with Node 24.

```sh
npm install
npm run build
npm test
node scripts/migrate-v3.mjs docs/examples/v2.json alex docs/examples/v3.json docs/examples/inventory.json
```

The command accepts a plugin config or an enabled `plugins.entries.m365.config` wrapper. Supply the old config, a public alias for the former primary, an optional proposed v3 file and an optional inventory. Use `-` for the third argument to see just the mechanical conversion. For a private report use a new filename in a private directory.

```sh
umask 077
node scripts/migrate-v3.mjs old.json alex - inventory.json > review.json
node scripts/migrate-v3.mjs old.json alex proposed.json inventory.json
```

The equivalent checkout command is `npm run --silent migrate:v3 -- old.json alex proposed.json inventory.json`. The command reads JSON and checks filesystem paths for overlap. It never signs in, queries Graph, updates credentials or writes configuration. Exit 0 means no detected policy change, 1 means invalid input, and 2 means review required. Always check the report, even on exit 0.

- `template` converts the v2 primary and each additional account into peers. It keeps the old keys for additional accounts, takes the primary alias from the command and discards display-only `accountAlias`. An alias change appears as removal and addition. The broker URL can keep its old route. The tool removes retired `localFileRoots` and retains explicit account policies. It replaces credential fields with distinct placeholders. **Restore the original secret references privately.** No result compares the underlying secret values. Treat reports as sensitive because they contain paths, policies, names and signatures.
- `rows` lists potential operations before and after for every agent/account pair, with additions, removals and matching job names. Missing assignments get empty lists. The model includes feature implications, opt-ins, configured calendar roles, deletion switches, local directories, OneDrive write exclusions and Inbox rule agents. Sender conditions and approvals may still deny calls. Check the complete `access`, `mailAttachmentAccess` and `inboxRuleAccess` blocks and each job's actual context. An operation can gain recipients, calendars or local paths while keeping the same name.
- `review` lists changed policy fields, wildcard assignments, implied scopes and proposed broker features. Compare the independently maintained broker lists via `inventory.brokerFeatures` keyed by plugin alias. Check `brokerDiff.missing` and `brokerDiff.excess` against the correct broker route. An omitted inventory does not check broker parity. Never expand broker scopes to make a comparison pass.
- The converter preserves legacy privacy settings, including the historical unmasked default. It writes explicit agent grants for formerly unrestricted personal and family calendar writes. `verifyCalendars` identifies accounts where v2 also allowed arbitrary event parents. Review every other calendar separately before proceeding. The converter adds no feature wildcard. A previously primary-only meeting tool is enabled only on the converted primary with calendar writes. If v2 used `M365_MAIL_STORE_PATH`, supply its absolute path as `inventory.mailStorePath` for the former primary.

## Prepare an accurate baseline

1. Materialize the effective v2 feature lists and nonsecret settings in a private input copy, including inherited calendar names, tenant, direct state path or broker URL. Use distinct reference placeholders for secrets. Do not paste tokens into examples or issue reports. The validator refuses implicit features, ambiguous v2 assignments and incomplete account routes. For a formerly unrestricted primary provide a complete `inventory.agents` roster. Review this conversion because future agents lose implicit access.
2. Include scheduled and senderless jobs in `inventory.jobs` as job name to trusted agent ID. Compare host tool allowlists, denied tools, approval hooks, exec permissions, sender groups and any custom wrappers separately. The report models plugin policy only. Check incoming mail dispatch and partner mail processing independently of agent tool access.
3. Review a mechanical conversion before proposing any wider access. A common shared-chat grant is `"shared": ["Calendars.Read"]` on both accounts. Change jobs with two eligible accounts to supply `account`. Keep the account with any cursor, event or draft ID, confirmation and retry decision. Reissue outbound approvals for `accounts.<alias>`. Stop and verify an uncertain write.
4. Review `["*"]` as an explicit grant of present and future features. Audit external sends, invitations, deletion, mailbox settings, OneDrive writes, local file access and Inbox rules individually. Keep hard approval gates. Calendar writes also need resource grants. A conversation prompt cannot enforce per-person consent.

## Check callers and shared calendars

If you wrapped tools with account-specific names, replace each wrapper call with the corresponding v3 operation. For example, an agent allowed to query two accounts must pass `account` to `m365_calendars_query_events`. With only one eligible account, the plugin can infer it. Remove obsolete wrapper names from prompts and tool lists. Check the scripts your scheduled jobs launch. A job that still launches the same script can keep its command and schedule.

For shared calendars, check the actual default and intended share separately in each mailbox. Multiple names can match different calendars. Without a pin, removing the preferred calendar can cause another match to take its place. To prevent this, put the intended name first in `familyCalendarNames` and set [`familyCalendarIdHash`](CONFIGURATION.md) for each account. Use the SHA-256 digest of that mailbox’s verified calendar ID, encoded as UTF-8 without a trailing newline, in lowercase hex. Keep the digest private. The offline validator cannot verify the ID with Microsoft.

Test each [standalone CLI](CLI.md) profile separately. Profiles need their own pins. A missing, renamed or replaced pinned calendar blocks even personal calendar operations. If that happens, verify the share again before changing the pin.

## Cutover and rollback

After separate approval, capture protected copies of the old package, configuration, service settings and subscription metadata. Keep current refresh-token state in place. Use one active plugin and one writer per state file. Verify broker URLs, mailbox identities and incoming routes, then check real multi-page reads with the authorized consumer after reload. Exercise writes only with fixtures. Broker upgrades and new Microsoft grants are separate operations.

If verification fails, stop the changed consumer, restore the previous pinned package and matching configuration, and reload once. Restore any independently changed components in reverse order. Verify the original tool sets, subscription identities, incoming dispatch and representative reads. Keep rotated credentials current. Revert the development PR to roll back the code. A Git revert does not revoke Microsoft consent or restore live configuration.
