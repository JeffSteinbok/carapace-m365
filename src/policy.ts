import { draftTools } from "./drafts.js";
import { calendarTools } from "./calendar-tools.js";
import { mailboxTools } from "./mailbox-tools.js";
import { oneNoteTools } from "./onenote.js";
import { toolScopes, type ToolScopes } from "./optional-tool.js";
import { mailAndTaskTools } from "./mail-and-tasks.js";
import { driveHistoryTools } from "./onedrive.js";
import { effectiveM365Features, type M365Feature } from "@carapace/m365-graph-auth";

export const optionalTools = [...mailAndTaskTools, ...draftTools, ...calendarTools, ...mailboxTools, ...driveHistoryTools, ...oneNoteTools];
const optionalFeatures = Object.fromEntries(optionalTools.map(t => [t.name, t.scopes])) as
  Record<typeof optionalTools[number]["name"], ToolScopes>;
export const optionalNames = [...Object.keys(optionalFeatures), "m365_calendars_create_meeting"];

export const TOOL_REQUIRED_FEATURE = {
  ...optionalFeatures,
  m365_mail_list_inbox: "Mail.Read",
  m365_mailbox_rules_create: "MailboxSettings.ReadWrite",
  m365_mailbox_rules_delete: "MailboxSettings.ReadWrite",
  m365_mailbox_rules_disable: "MailboxSettings.ReadWrite",
  m365_mailbox_rules_enable: "MailboxSettings.ReadWrite",
  m365_mailbox_rules_get: "MailboxSettings.Read",
  m365_mailbox_rules_list: "MailboxSettings.Read",
  m365_mailbox_rules_update: "MailboxSettings.ReadWrite",
  m365_mail_search: "Mail.Read",
  m365_mail_read: "Mail.Read",
  m365_mail_save_attachments: "Mail.Read",
  m365_mail_save_draft: "Mail.ReadWrite",
  m365_mail_save_reply_draft: "Mail.ReadWrite",
  m365_mail_save_reply_all_draft: "Mail.ReadWrite",
  m365_mail_send: "Mail.Send",
  m365_mail_reply: "Mail.Send",
  m365_mail_forward: "Mail.Send",
  m365_mail_move: "Mail.ReadWrite",
  m365_mail_flag: "Mail.ReadWrite",
  m365_mail_mark: "Mail.ReadWrite",
  m365_mail_label: "Mail.ReadWrite",
  m365_mail_delete: "Mail.ReadWrite",
  m365_mail_manage_folders: "Mail.ReadWrite",
  m365_tasks_list_task_lists: "Tasks.Read",
  m365_tasks_list: "Tasks.Read",
  m365_tasks_create: "Tasks.ReadWrite",
  m365_tasks_update: "Tasks.ReadWrite",
  m365_tasks_complete: "Tasks.ReadWrite",
  m365_tasks_delete: "Tasks.ReadWrite",
  m365_calendars_fetch: "Calendars.Read",
  m365_calendars_create_event: "Calendars.ReadWrite",
  m365_calendars_update_event: "Calendars.ReadWrite",
  m365_calendars_delete_event: "Calendars.ReadWrite",
  m365_calendars_create_meeting: "Calendars.ReadWrite",
  m365_calendars_query_events: "Calendars.Read",
  m365_files_read: "Files.Read",
  m365_files_list: "Files.Read",
  m365_files_search: "Files.Read",
  m365_files_metadata: "Files.Read",
  m365_files_download: "Files.Read",
  m365_files_upload: "Files.ReadWrite",
  m365_files_create_folder: "Files.ReadWrite",
  m365_files_move: "Files.ReadWrite",
  m365_files_delete: "Files.ReadWrite",
  m365_mail_search_store: "Mail.Read",
} as const satisfies Record<string, M365Feature | ToolScopes>;

export type Mode = "plugin" | "profile" | "environment";
export interface AccountPolicy {
  features: string[];
  agents?: Record<string, string[]>;
  toolAgents?: Record<string, string[]>;
  optionalTools?: string[];
  inboxRuleAccess?: { agent: string };
  mailStorePath?: string;
}

export function operationGrant(account: AccountPolicy, agent: string | undefined, name: string, mode: Mode) {
  const required = TOOL_REQUIRED_FEATURE[name as keyof typeof TOOL_REQUIRED_FEATURE];
  if (!Object.hasOwn(TOOL_REQUIRED_FEATURE, name)) return;
  const plugin = mode === "plugin";
  if (plugin) {
    if (!agent || !account.agents || !Object.hasOwn(account.agents, agent)) return;
    const allowed = account.toolAgents?.[name];
    if (allowed && !allowed.includes(agent)) return;
  }
  if (name.startsWith("m365_mailbox_rules_") && (!plugin || account.inboxRuleAccess?.agent !== agent)) return;
  if (name === "m365_mail_search_store" && !account.mailStorePath) return;
  if (name === "m365_calendars_create_meeting" && mode !== "environment" &&
      !account.optionalTools?.includes(name)) return;
  if (typeof required !== "string" && !account.optionalTools?.includes(name)) return;
  const features = effectiveM365Features(account.features, plugin ? account.agents![agent!] : ["*"]);
  const scopes = toolScopes(typeof required === "string" ? [required] : required, features);
  if (scopes) return { features, access: scopes.join(" + ") };
}

export function eligible<T extends AccountPolicy>(
  accounts: Record<string, T>, agent: string | undefined, name: string, mode: Mode,
) {
  return Object.entries(accounts).flatMap(([alias, account]) => {
    const grant = operationGrant(account, agent, name, mode);
    return grant ? [{ alias, account, ...grant }] : [];
  });
}
