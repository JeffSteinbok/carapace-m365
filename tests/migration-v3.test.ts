import { expect, it } from "vitest";
import { spawnSync } from "node:child_process";
import { migrationReport } from "../src/migration.js";
import { createEntry } from "../src/plugin.js";
import previous from "../docs/examples/v2.json";
import next from "../docs/examples/v3.json";
import inventory from "../docs/examples/inventory.json";

const old = previous.plugins.entries.m365.config;
const candidate = next.plugins.entries.m365.config;

it("validates the documented migration offline with all agents, jobs and no credential material", () => {
  const child = spawnSync(process.execPath, ["scripts/migrate-v3.mjs", "docs/examples/v2.json", "alex",
    "docs/examples/v3.json", "docs/examples/inventory.json"], { encoding: "utf8" });
  expect(child.status, child.stderr).toBe(0);
  expect(child.stdout + child.stderr).not.toMatch(/fake-(alex|sam)-secret/);
  const report = JSON.parse(child.stdout);
  expect(report.rows).toHaveLength(10);
  expect(report.template.accounts.alex.agents.alex).toEqual(old.features);
  expect(report.rows.find(row => row.alias === "alex" && row.agent === "digest")).toMatchObject({
    jobs: ["daily-summary"], added: [], removed: [],
  });
  for (const row of report.rows) expect(row.after).toEqual(row.before);
  const tools: string[] = [];
  createEntry().register({ pluginConfig: candidate, registerTool(_, opts) { tools.push(opts!.name!); } });
  expect(tools).toContain("m365_calendars_create_meeting");
  expect(report.review[0].allowedScopes).toEqual(["Mail.ReadWrite", "Calendars.ReadWrite", "Mail.Read", "Calendars.Read"]);
});

it("flags a separately proposed expansion and permission reductions, including resource gates", () => {
  const alex = { ...candidate.accounts.alex, features: [...old.features, "Mail.Send"],
    agents: { alex: ["Mail.Read"], shared: ["*"] }, access: { calendars: { family: { write: [{ agent: "shared" }] } } } };
  const report = migrationReport(old, "alex", { accounts: { alex } }, { ...inventory, brokerFeatures: { alex: old.features } });
  expect(report.requiresReview).toBe(true);
  const shared = report.rows.find(row => row.alias === "alex" && row.agent === "shared")!;
  expect(shared.added).toContain("m365_mail_send");
  expect(shared.added).toContain("m365_calendars_create_event");
  expect(shared.added).not.toContain("m365_calendars_delete_event");
  expect(report.review[0]).toMatchObject({ addedScopes: ["Mail.Send"], brokerDiff: { missing: ["Mail.Send"] }, wildcardAgents: ["shared"] });
  expect(report.rows.find(row => row.alias === "sam" && row.agent === "sam")!.removed).toContain("m365_mail_read");
});

function driveDelta(before: string[], after: string[], extra = {}) {
  const account = { tokenBrokerUrl: "https://broker.invalid/token", tokenBrokerSecret: "fixture",
    features: ["Files.Read"], ...extra };
  const legacy = { ...account, defaultAgents: ["reader"], oneDriveDeniedPaths: before };
  const alex = { ...account, agents: { reader: account.features }, oneDriveDeniedPaths: after };
  return migrationReport(legacy, "alex", { accounts: { alex } }).rows[0];
}

const reads = ["m365_files_list", "m365_files_metadata", "m365_files_read", "m365_files_search"];
it.each(["/", "", "  ", " // ", "\\", "%2F", "%255C", "%252f"])(
  "counts all four OneDrive reads when adding or removing a root exclusion (%j)", root => {
    expect(driveDelta([root], [])).toMatchObject({ before: [], after: reads, added: reads, removed: [] });
    expect(driveDelta([], [root])).toMatchObject({ before: reads, after: [], added: [], removed: reads });
    expect(driveDelta(["/"], ["Private", root])).toMatchObject({ before: [], after: [], added: [], removed: [] });
  },
);

it("keeps reads outside a narrower exclusion but blocks writes until all exclusions are gone", () => {
  const extra = { features: ["Files.ReadWrite", "Mail.Send"], localTransfers: { downloadRoot: "downloads" },
    optionalTools: ["m365_files_versions", "m365_files_sharing"] };
  const allReads = [...reads, "m365_files_download", ...extra.optionalTools].sort();
  const narrow = ["%2FPrivate%2F"];
  expect(driveDelta(["/"], narrow, extra)).toMatchObject({ before: ["m365_mail_forward", "m365_mail_reply", "m365_mail_send"], added: allReads, removed: [] });
  expect(driveDelta(narrow, ["/"], extra)).toMatchObject({ after: ["m365_mail_forward", "m365_mail_reply", "m365_mail_send"], added: [], removed: allReads });
  expect(driveDelta(narrow, [], extra).added).toEqual(["m365_files_create_folder", "m365_files_delete", "m365_files_move"]);
});

it("requires an inventory for unbounded access, rejects ambiguous routes and redacts direct seeds", () => {
  const direct = { features: ["Mail.Read"], directTokenStatePath: "/private/fixture.json",
    clientSecret: "synthetic-client-secret", refreshToken: "synthetic-refresh" };
  expect(() => migrationReport(direct, "alex")).toThrow(/inventory/);
  const report = migrationReport(direct, "alex", undefined, { agents: inventory.agents });
  expect(JSON.stringify(report)).not.toContain("synthetic");
  expect(report.requiresReview).toBe(true);
  expect(() => migrationReport({ ...old, defaultAgents: ["sam"] }, "alex")).toThrow(/Ambiguous/);
  expect(() => migrationReport(old, "sam")).toThrow(/conflicts/);
});
