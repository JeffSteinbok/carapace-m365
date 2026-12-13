---
name: M365 migration
description: Rename carapace-m365 1.7 tools and feature settings to their 2.0 equivalents.
---

# Microsoft 365 rename map

Replace exact names in the requested files using the tables below. Preserve account routing, permissions, and existing Microsoft grants. Leave unrelated names such as `outlook_work_calendar_fetch` unchanged. Flag ambiguous wildcards and scheduler-managed records for review.

[Source mapping](../../migration/v2.json) · [Preview checker](../../migration/migrate.mjs) · [Migration and rollback guide](../../migration/README.md)

## Tool names

| 1.7 | 2.0 |
| --- | --- |
| `onedrive_create_folder` | `m365_files_create_folder` |
| `onedrive_delete` | `m365_files_delete` |
| `onedrive_download` | `m365_files_download` |
| `onedrive_list` | `m365_files_list` |
| `onedrive_metadata` | `m365_files_metadata` |
| `onedrive_move` | `m365_files_move` |
| `onedrive_read` | `m365_files_read` |
| `onedrive_search` | `m365_files_search` |
| `onedrive_upload` | `m365_files_upload` |
| `outlook_calendar_fetch` | `m365_calendars_fetch` |
| `outlook_complete_task` | `m365_tasks_complete` |
| `outlook_create_event` | `m365_calendars_create_event` |
| `outlook_create_task` | `m365_tasks_create` |
| `outlook_delete` | `m365_mail_delete` |
| `outlook_delete_event` | `m365_calendars_delete_event` |
| `outlook_delete_task` | `m365_tasks_delete` |
| `outlook_flag` | `m365_mail_flag` |
| `outlook_folders` | `m365_mail_manage_folders` |
| `outlook_forward` | `m365_mail_forward` |
| `outlook_inbox` | `m365_mail_list_inbox` |
| `outlook_inbox_rules_create` | `m365_mailbox_rules_create` |
| `outlook_inbox_rules_delete` | `m365_mailbox_rules_delete` |
| `outlook_inbox_rules_disable` | `m365_mailbox_rules_disable` |
| `outlook_inbox_rules_enable` | `m365_mailbox_rules_enable` |
| `outlook_inbox_rules_get` | `m365_mailbox_rules_get` |
| `outlook_inbox_rules_list` | `m365_mailbox_rules_list` |
| `outlook_inbox_rules_update` | `m365_mailbox_rules_update` |
| `outlook_label` | `m365_mail_label` |
| `outlook_mark` | `m365_mail_mark` |
| `outlook_meeting` | `m365_calendars_create_meeting` |
| `outlook_move` | `m365_mail_move` |
| `outlook_query_events` | `m365_calendars_query_events` |
| `outlook_read` | `m365_mail_read` |
| `outlook_reply` | `m365_mail_reply` |
| `outlook_save_attachments` | `m365_mail_save_attachments` |
| `outlook_save_draft` | `m365_mail_save_draft` |
| `outlook_search` | `m365_mail_search` |
| `outlook_search_store` | `m365_mail_search_store` |
| `outlook_send` | `m365_mail_send` |
| `outlook_task_lists` | `m365_tasks_list_task_lists` |
| `outlook_tasks` | `m365_tasks_list` |
| `outlook_update_event` | `m365_calendars_update_event` |
| `outlook_update_task` | `m365_tasks_update` |

## Feature settings

| 1.7 | 2.0 |
| --- | --- |
| `mail-read` | `Mail.Read` |
| `mail-write` | `Mail.ReadWrite` |
| `mail-send` | `Mail.Send` |
| `inbox-rules-read` | `MailboxSettings.Read` |
| `inbox-rules-write` | `MailboxSettings.ReadWrite` |
| `calendar-read` | `Calendars.Read` |
| `calendar-write` | `Calendars.ReadWrite` |
| `tasks-read` | `Tasks.Read` |
| `tasks-write` | `Tasks.ReadWrite` |
| `onedrive-read` | `Files.Read` |
| `onedrive-write` | `Files.ReadWrite` |
