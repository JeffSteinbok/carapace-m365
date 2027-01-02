# Changelog

## Unreleased

### 3.0.0 breaking changes · 2027-01-01 (Pacific)

- Replace primary and additional account routing with named accounts, explicit
  agent feature grants and one tool per operation. Existing OpenClaw configs
  must migrate. See the [validator and rollback guide](docs/MIGRATION.md).
- Require calendar write ACLs on named accounts, mask private family events
  by default and isolate direct state, broker credentials, mail stores and
  optional meeting invitations. Reject excluded OneDrive paths before auth.
- Add private operator profiles and `--account` to the generated CLI. Single
  account environment use remains available.
- Optionally pin a shared calendar by name and ID digest and verify the
  personal default on every call. See [calendar access](docs/CONFIGURATION.md#calendar-access-control).

### Other changes

- 2027-01-01 (Pacific) — Add separate opt-ins for OneDrive version history
  and caller-visible sharing summaries without sharing URLs. Recheck folder
  exclusions on each page. Add OneNote discovery, bounded text search and
  reading, page creation and append with independent delegated permissions.
  Existing accounts keep their current tools and grants.

- 2027-01-01 (Pacific) — Block calendar reads and changes when personal and
  family names resolve to the same ID, including Outlook's default calendar.
  Verify the parent calendar on every event update and deletion.

- 2027-01-01 (Pacific) — Require an exact CLI command before authorization.
  Add separate opt-ins for contact phones, read-only follow-up reply checks,
  masked Pacific availability, recurring event exceptions,
  targeted edits, cancellation, RSVP, categories and scheduled automatic
  replies.

- 2027-01-01 (Pacific) — Add per-account opt-ins for Outlook contacts,
  conversations across folders, dated follow-ups, mail-linked To Do tasks,
  checklists and reviewed draft edits and sends. Check revisions, recipients
  and attachments again before submission. Report delivery as pending.

- Discard cached tokens on both sides of the broker when Microsoft denies
  a refresh or grants only part of the requested access.
- Filter tools for the assigned Microsoft 365 account, reject ambiguous
  routes and support optional public account labels. Configure separate
  personal and work apps in the broker. Login checks all requested grants.
- Report truncated lists and searches, support multiple OneDrive pages per
  CLI call and summarize Inbox rules. Reject account and sender overrides
  before contacting Microsoft.

- Add optional [per-account signatures](docs/CONFIGURATION.md#mail-signatures)
  for new messages, replies and drafts. Use inline text, HTML or a private
  file and override or skip the signature on individual messages (#72).

## 2.0.5 (2026-12-17)

- Fix CLI argument parsing so `m365-mail-list-inbox inbox 3 --json` accepts
  the numeric limit. The CLI also validates booleans, arrays and objects
  while preserving message IDs as text.
- Handle null token responses without exposing authentication details.

## 2.0.4 (2026-12-17)

- Report Graph errors instead of empty mail or successful writes. Retry transient
  Graph reads, evict locally cached tokens on HTTP 401 and omit private error details.
- Fix reply and reply-all requests, reject unsafe IDs and unknown task lists, and
  include the optional SQLite mail store in the distributed plugin.
- Harden login and state handling. The standalone webhook now checks mail access
  and subscription IDs for every account and limits message and attachment sizes.
  Rebuild and restart the service to pick up these changes.

## 2.0.3 (2026-12-16)

- Mail attachment saves filter metadata before downloading files and enforce
  limits of 25 MiB per file, 50 MiB and 20 downloads per call. Mail and
  calendar Graph JSON responses now default to an 8 MiB limit.

## 2.0.2 (2026-12-13)

- Webhook decision gates now send only the subject by default. A positive
  `body_chars` still opts into a body excerpt. Set each gate's `fields` to
  restore other inputs or use `[]` for no mail data. Service and JSONL gate
  records now omit mail content and transport errors. Update the standalone
  webhook service to pick up these changes. Actions still receive the message
  (#77, #78).
- The README covers installation from ClawHub, npm or a local clone and how
  to restart the gateway. The package description drops the leading emoji (#79).
- ClawHub publication now waits up to about ten minutes for missing npm
  tarballs or attestations. A failed ClawHub run can be retried independently
  without publishing to npm again (#80).

## 2.0.1 (2026-12-13)

- Add `m365_mail_save_reply_draft` and `m365_mail_save_reply_all_draft` for unsent threaded replies with text or HTML, an optional per-message signature and the quoted conversation. Both use `Mail.ReadWrite` alone and never send mail (#59).
- Update the Microsoft 365 logo and package icon.
- Reorganize the README, link the tool and configuration references and clarify the upgrade from 1.7 to 2.0.
- Document private vulnerability reporting and add GitHub forms for bug reports and feature requests.
- Skip duplicate npm publications and update the development build tool tsup to 9.

## 2.0.0 (2026-12-12)

- Rename all 43 tools under `m365_` and use Graph spelling for all 11 feature selectors. Previous names no longer work.
- Add a [migration agent](.github/agents/m365-migrate.agent.md), offline preview and rollback for coordinated plugin, broker and consumer upgrades.

## 1.7.1 (unreleased)

- **Breaking change for local transfers.** Local transfers are disabled by default. Migrate from workspace paths and `localFileRoots` to [private per-account directories and host-issued references](docs/CONFIGURATION.md#local-file-transfers).
- Keep absolute report paths for Outlook drafts and sends with an explicit [per-account agent allowlist](docs/CONFIGURATION.md#attaching-published-reports). Other outbound files require host-issued approvals.
- Bound Outlook attachments before buffering, including batches with both reports and approved files.
- Restrict OneDrive downloads to new relative names with private staging and atomic publication.
- Enforce the approved OneDrive conflict policy on the upload itself. Release attachment slots on interrupted responses without automatically resending mail.

## 1.7.0

- Add opt-in Outlook Inbox rule tools with separate delegated read and write grants, agent and sender checks, disabled creation and signed owner approval for higher-risk changes.
- Check the complete delegated grant before saving a new token for rule access.

## 1.6.0

- Rotate credentials in private env and webhook state files with inbox checks, backups and rollback. Login now requires an output destination.

## 1.5.7

- Retry failed webhook deliveries up to three times and record a notification as processed before starting delivery.

## 1.5.6

- Preserve non-ASCII text across HTTP chunks, save colliding attachment names separately, and protect the optional webhook mail cache with owner-only file permissions.

## 1.5.3

- Fixed Outlook search so free-text queries search message subjects and bodies, sender and subject filters work with received-time sorting, and `before` includes the entire UTC date.
- Combined searches apply sender, subject, and received-date filters to Graph's full-text hits before limiting results. Graph supplies up to 1,000 full-text hits in sent-time order.
- Outlook search now reports Microsoft Graph errors instead of returning an empty result.
