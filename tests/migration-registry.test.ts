import { fixture } from "./account-fixture.js";
import { readFileSync } from "node:fs";
import { expect, it, vi } from "vitest";
import { createEntry, TOOL_REQUIRED_FEATURE } from "../src/index.js";
import { M365_FEATURES, parseM365Features } from "@carapace/m365-graph-auth";
import v2 from "../migration/v2.json";
import previous from "./fixtures/registry-1.7.json";

// Captured through createEntry().register() at 1f32e59, once with defaults
// and once per 1.7 feature. Keep this independent of the migration table.
function registered(features?: string[], optionalTools: string[] = []) {
  const names: string[] = [];
  createEntry().register({
    pluginConfig: fixture({ ...(features && { features }), optionalTools,
      tokenBrokerUrl: "https://broker.invalid/token", tokenBrokerSecret: "fake-secret",
      mailStorePath: "/private/test/mail.sqlite", inboxRuleAccess: { agent: "test", senderGroup: "owner" },
    }),
    registerTool(_tool, opts) { names.push(opts!.name!); },
  });
  return names.sort();
}

const optional = [
  "m365_calendars_cancel",
  "m365_calendars_edit",
  "m365_calendars_free_busy",
  "m365_calendars_instances",
  "m365_calendars_rsvp",
  "m365_contacts_lookup_phone",
  "m365_contacts_search",
  "m365_files_sharing",
  "m365_files_versions",
  "m365_mail_check_reply",
  "m365_mail_edit_draft",
  "m365_mail_follow_up",
  "m365_mail_review_draft",
  "m365_mail_send_draft",
  "m365_mail_thread",
  "m365_mailbox_categories_create",
  "m365_mailbox_categories_delete",
  "m365_mailbox_categories_list",
  "m365_mailbox_categories_update",
  "m365_mailbox_disable_auto_replies",
  "m365_mailbox_get_auto_replies",
  "m365_mailbox_schedule_auto_replies",
  "m365_notes_append",
  "m365_notes_create",
  "m365_notes_notebooks",
  "m365_notes_pages",
  "m365_notes_read",
  "m365_notes_search",
  "m365_notes_sections",
  "m365_tasks_checklist_create",
  "m365_tasks_checklist_delete",
  "m365_tasks_checklist_list",
  "m365_tasks_checklist_update",
  "m365_tasks_create_from_mail",
];
const newDraftTools = ["m365_mail_save_reply_all_draft", "m365_mail_save_reply_draft"];

it("covers the 1.7 registry and new tools in the manifest, policy and full registry", () => {
  const old = [...new Set(Object.values(previous).flat())].sort();
  const names = Object.values(v2.tools).sort();
  expect(old).toHaveLength(43);
  expect(Object.keys(v2.tools).sort()).toEqual(old);
  expect(new Set(names).size).toBe(43);
  names.push(...newDraftTools);
  expect(registered([...M365_FEATURES])).toEqual(names.sort());
  names.push(...optional);
  names.sort();
  expect(names.every(name => /^m365_(mail|contacts|calendars|files|tasks|mailbox|notes)_[a-z_]+$/.test(name))).toBe(true);
  expect(Object.keys(TOOL_REQUIRED_FEATURE).sort()).toEqual(names);
  expect(createEntry().contracts?.tools.slice().sort()).toEqual(names);
  expect(registered([...M365_FEATURES], optional)).toEqual(names);
  expect(registered([])).toEqual([]);
  const reference = readFileSync("docs/TOOLS.md", "utf8");
  for (const name of names) expect(reference).toContain("`" + name + "`");
});

it("preserves the default and each individual capability without accepting old spellings", () => {
  vi.stubEnv("M365_FEATURES", "");
  try {
    expect([...Object.values(v2.features), "Contacts.Read", "Calendars.ReadBasic",
      "Notes.Create", "Notes.Read", "Notes.ReadWrite"].sort()).toEqual([...M365_FEATURES].sort());
    expect(M365_FEATURES).toHaveLength(16);
    for (const [key, oldNames] of Object.entries(previous)) {
      const feature = v2.features[key as keyof typeof v2.features];
      if (key !== "default") {
        expect(() => parseM365Features([key])).toThrow(/Unknown/);
        expect(() => registered([key])).toThrow(/Unknown/);
        expect(parseM365Features([feature.toLowerCase()])).toEqual([feature]);
      }
      const additions = key === "default" || feature === "Mail.ReadWrite" ? newDraftTools : [];
      expect(registered(feature ? [feature] : undefined)).toEqual(
        [...oldNames.map(name => v2.tools[name as keyof typeof v2.tools]), ...additions].sort(),
      );
    }
  } finally {
    vi.unstubAllEnvs();
  }
});
