# Security

## Reporting a vulnerability

To report a vulnerability privately, open this repository’s **Security** tab on GitHub
and select [Report a vulnerability](https://github.com/JeffSteinbok/carapace-m365/security/advisories/new).
Do not disclose vulnerabilities in public issues.

## Permissions and credentials

The app uses Microsoft Graph delegated permissions for the signed-in account.
The login and single-user CLI defaults request `Mail.ReadWrite`, `Mail.Send`,
`Calendars.ReadWrite`, and `Tasks.ReadWrite`. Read-only features request
`Mail.Read`, `Calendars.Read`, `Tasks.Read`, or `Files.Read`. OneDrive write
access requires `Files.ReadWrite`. Interactive login adds `offline_access` and
`openid`. Select only the features needed for each account, and mirror those
features in the broker and plugin configuration.

Use the login script's `--token-file` argument to save the initial refresh token
to a new private file. For rotation, use the verified in-place update described in
the README. Login requires a file destination and never prints the refresh token. Keep token files, terminal output, and service credentials out of
version control. The broker persists rotated refresh tokens in its state file,
one file per configured account. Named direct accounts require distinct absolute
state paths and one writer per file. These state files are protected by filesystem permissions where
supported. Access tokens are cached in process memory.

Keep broker endpoints private. Expose only the Graph webhook route through your
public HTTPS reverse proxy. The broker checks a bearer secret and enforces
its configured scope allowlist before returning access tokens. The webhook
matches the subscription and checks its client state before dispatch. Configure
separate secrets, client state, and storage for each account.

OpenClaw supplies the agent and sender. Named accounts deny unassigned agents.
A tool accepts `account` only among its caller’s eligible aliases. Shared-agent
grants are shared by all callers subject to sender and resource checks.
Use host policy for per-person consent, external sends, deletion and other
sensitive actions. A shell with access to a broker secret or private CLI
profile can bypass agent restrictions. Keep those files, token state and rules
outside agent-accessible filesystems and shells. The gateway and broker
operator retain access to the credentials for the accounts they manage.

Calendar deletion or cancellation requires a per-account operator opt-in,
the same event ID in the target and confirmation fields, and the existing
calendar write grant. The confirmation field checks the target
selected by the caller. Per-call human approval requires a host policy. Ask
the user to confirm the action before invoking the tool. Event IDs are validated
and encoded as a single Graph path segment.

Outlook attachment saving is off until an operator configures an existing
absolute directory. The tool pins its canonical path for each call. Keep
that directory and its ancestors under operator control and use a different directory for each account. The tool stages each attachment privately, then publishes the complete file
under a new name with owner-only permissions where supported. Existing files and
symlinks at the destination name are skipped.

## Local transfers

The [migration guide](docs/CONFIGURATION.md#local-file-transfers) describes separate,
default-off account grants for draft attachments, sent attachments, OneDrive
uploads and local downloads. Cloud read permission alone cannot enable local
writes. The host identifies the agent and the plugin verifies the selected account.
The workspace and shared media directory have no implicit authority.

The optional [mail attachment allowlist](docs/CONFIGURATION.md#attaching-published-reports)
authorizes direct paths for one account, agent and named mail actions.
It grants standing access to every eligible report in each listed directory,
including future publications. It does not bind recipients. Limit the grant
to trusted publishers and senders, and keep private originals outside the
listed directories. State access is limited to dated PDF and Markdown
publications in named collections with a verified sender and direct session.
This exception never applies to uploads, downloads or local writes.

For other exports the host issues short-lived random references in a private directory. Anyone
who can write approval records, change the plugin configuration or run commands
as the gateway user can authorize exports. Isolate the gateway from agent
shells, file tools and untrusted local users. Keep roots, mount points and
ancestors stable. Use local filesystems with reliable file identities, exclusive
creation, rename and hard links. Use separate OS accounts or sandboxes if
agents can otherwise access these files. Clear outstanding approvals before
reassigning an agent, account or broker. Approval authorizes the specified
file and destination, independently of any wider message or action review.

Before transfer the plugin checks canonical paths, rejects hidden components,
symlinks and multiply linked sources, verifies opened descriptors and budgets
the full attachment batch before reading file data. For single-use references,
it verifies the approved digest and claims each reference before requesting a token. Downloads are staged
privately and published with a no-replacement hard link in the verified parent.
After an interrupted process, inspect and remove abandoned private staging
directories and claimed or expired records. Never execute downloaded files
automatically.

## Release verification and rescans

For the [1.5.3 audit](https://clawhub.ai/jeffsteinbok/plugins/carapace-m365/security-audit?version=1.5.3),
track MCP01 against outbound approval, isolation and limits, and MCP07 against
download isolation and atomic publication. For the
[1.7.0 attachment memory finding](https://clawhub.ai/jeffsteinbok/plugins/carapace-m365/security-audit?version=1.7.0),
verify count limits in both tool schemas and handlers, bounded descriptor
reads, aggregate and serialized sizes, duplicate file rejection, and concurrent
requests. The cap spans sends and drafts through completion in one gateway
JavaScript runtime. Budget separately for independent processes or isolates.
The 1.7.1 candidate requires fresh scan evidence. Record the reviewed commit, tag, build workflow, package version
and tarball SHA-512. Verify npm provenance against the repository, workflow,
commit and digest, and compare the distributed artifact with the reviewed
package. Review install permissions and Microsoft consent separately.

Run AIG and ClawScan on the exact packaged candidate and record the version,
digest, date, findings and results. Recheck purpose, credentials, persistence,
instruction scope and installation against the shipped manifest, code and
README. Retry the failed Endor scan separately. Failed or unavailable scans
remain inconclusive. Local tests do not establish a clean external scan.
