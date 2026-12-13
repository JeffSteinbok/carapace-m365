import { spawnSync } from "node:child_process";
import {
  chmodSync, linkSync, mkdtempSync, readFileSync, readdirSync, realpathSync, rmSync,
  statSync, symlinkSync, writeFileSync,
} from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, beforeEach, expect, it } from "vitest";
import { rewrite } from "../migration/rewrite.mjs";
import mapping from "../migration/v2.json" with { type: "json" };

let root;
const file = name => join(root, name);
const read = name => readFileSync(file(name), "utf8");
const put = (name, value) => writeFileSync(file(name), value, { mode: 0o600 });
const secret = "DO_NOT_PRINT_this_material";
beforeEach(() => { root = realpathSync(mkdtempSync(join(tmpdir(), "m365-upgrade-"))); });
afterEach(() => rmSync(root, { force: true, recursive: true }));

function run(status, ...args) {
  const { status: actual, stdout, stderr } = spawnSync(process.execPath,
    ["migration/migrate.mjs", "--root", root, ...args], { encoding: "utf8", env: {} });
  expect(stdout + stderr).not.toContain(secret);
  expect(actual, stdout + stderr).toBe(status);
  return stdout + stderr;
}
const planId = output => output.match(/Plan ID ([a-f0-9]{64})/)[1];

it("previews, applies, validates and rolls back a staged mixed consumer without reading environment settings", () => {
  const account = {
    agents: ["outlook_send"], tokenBrokerSecret: secret, features: ["mail-send"],
    access: { calendars: { family: { write: [{ agent: "outlook_send" }] } } },
    inboxRuleAccess: { agent: "outlook_send" }, allowCalendarDeletion: false,
  };
  const plugin = { features: ["tasks-read"], accounts: { other: account } };
  const config = {
    plugins: { entries: { m365: { config: plugin }, other: { config: { features: ["mail-read"] } } } },
    tools: { deny: ["outlook_inbox_rules_*"], alsoAllow: ["outlook_work_calendar_fetch"] },
    agents: { list: [{ id: "outlook_send", tools: { allow: ["outlook_*", "weather"], deny: ["outlook_send"] } }] },
    env: { vars: { M365_FEATURES: "tasks-read", M365_REFRESH_TOKEN: secret } },
  };
  const data = {
    "config.json": JSON.stringify(config, null, 2),
    "broker.json": '{"accounts":{"one":{"features":"mail-read,mail-send","allowedAgents":["outlook_read"]}}}',
    "cron.json": '{"jobs":[{"payload":{"message":"call outlook_task_lists"},"toolName":"onedrive_list"}]}',
    ".env": "TOKEN=" + secret + "\r\nexport M365_FEATURES='MAIL-READ,onedrive-read' # keep\r\n",
    "AGENTS.md": "Use `outlook_calendar_fetch` and outlook_meeting.\n",
    "jobs.sh": "carapace-m365 onedrive-read\nnpm run login -- --features inbox-rules-write\n",
    "others.json": '["weather","outlook_work_calendar_fetch"]',
  };
  for (const [name, value] of Object.entries(data)) put(name, value);
  chmodSync(file("jobs.sh"), 0o700);
  const args = ["--config", "config.json", "--config", "broker.json", "--config", "cron.json",
    "--env", ".env", "--text", "AGENTS.md", "--script", "jobs.sh", "--other-tools", "others.json"];
  const id = planId(run(0, ...args));
  expect(planId(run(1, ...args, "--check"))).toBe(id);
  expect(readdirSync(root).sort()).toEqual(Object.keys(data).sort());
  for (const [name, value] of Object.entries(data)) expect(read(name)).toBe(value);
  run(0, ...args, "--apply", id);
  const backup = ".m365-v2-" + id;
  expect(statSync(file(backup)).mode & 0o777).toBe(0o700);
  expect(statSync(file(backup + "/3")).mode & 0o777).toBe(0o600);
  expect(statSync(file("jobs.sh")).mode & 0o777).toBe(0o700);
  const changed = JSON.parse(read("config.json"));
  expect(changed.plugins.entries.m365.config).toEqual({
    features: ["Tasks.Read"], accounts: { other: { ...account, features: ["Mail.Send"] } },
  });
  expect(changed.plugins.entries.other).toEqual(config.plugins.entries.other);
  expect(changed.env.vars).toEqual({ M365_FEATURES: "Tasks.Read", M365_REFRESH_TOKEN: secret });
  expect(changed.tools.deny).toHaveLength(7);
  expect(changed.tools.alsoAllow).toEqual(["outlook_work_calendar_fetch"]);
  const agent = changed.agents.list[0];
  expect(agent.id).toBe("outlook_send");
  expect(agent.tools.allow).toHaveLength(36);
  expect(agent.tools.allow).toContain("outlook_work_calendar_fetch");
  expect(agent.tools.deny).toEqual(["m365_mail_send"]);
  expect(read("broker.json")).toContain('"features":"Mail.Read,Mail.Send","allowedAgents":["outlook_read"]');
  expect(read("cron.json")).toContain('"message":"call m365_tasks_list_task_lists"');
  expect(read("cron.json")).toContain('"toolName":"m365_files_list"');
  expect(read(".env")).toBe("TOKEN=" + secret + "\r\nexport M365_FEATURES='Mail.Read,Files.Read' # keep\r\n");
  expect(read("AGENTS.md")).toBe("Use `m365_calendars_fetch` and m365_calendars_create_meeting.\n");
  expect(read("jobs.sh")).toBe("carapace-m365 m365-files-read\nnpm run login -- --features MailboxSettings.ReadWrite\n");
  expect(run(0, ...args, "--check")).toContain("Clean");
  expect(run(0, ...args, "--apply", id)).toContain("Clean");
  run(0, ...args, "--rollback", id);
  run(0, ...args, "--rollback", id);
  for (const [name, value] of Object.entries(data)) expect(read(name)).toBe(value);
});

it("preserves each allow and deny match set, including non-M365 tools", () => {
  const other = new Set(["outlook_work_calendar_fetch", "weather", "other_delete"]);
  const universe = [...Object.keys(mapping.tools), ...other];
  const renamed = name => mapping.tools[name] ?? name;
  const effective = (patterns, names) => names.filter(name => patterns.some(pattern =>
    new RegExp("^" + pattern.replaceAll("*", ".*") + "$", "i").test(name))).sort();
  for (const allow of [["OUTLOOK_*"], ["*"], ["onedrive_*", "weather"], ["outlook_*_task", "outlook_read"]]) {
    const policy = { allow, deny: ["outlook_inbox_rules_*", "onedrive_delete", "other_delete"] };
    const migrated = JSON.parse(rewrite("config", JSON.stringify({ tools: policy }), other).after).tools;
    for (const key of ["allow", "deny"]) {
      expect(effective(migrated[key], universe.map(renamed))).toEqual(effective(policy[key], universe).map(renamed).sort());
    }
  }
});

it("covers every literal reference, preserves formatting and treats CLI spelling in context", () => {
  expect(rewrite("text", "**outlook_read**").after).toBe("**m365_mail_read**");
  const names = Object.keys(mapping.tools);
  expect(rewrite("text", names.join(" ")).after).toBe(Object.values(mapping.tools).join(" "));
  const source = names.map(n => "carapace-m365 " + n.replaceAll("_", "-")).join("\n");
  expect(rewrite("script", source).after).toBe(Object.values(mapping.tools)
    .map(n => "carapace-m365 " + n.replaceAll("_", "-")).join("\n"));
  expect(rewrite("env", "M365_FEATURES=" + Object.keys(mapping.features)).after)
    .toBe("M365_FEATURES=" + Object.values(mapping.features));
  expect(rewrite("config", '{ "big":9007199254740993, "allow" : ["outlook_\\u0072ead"] }').after)
    .toBe('{ "big":9007199254740993, "allow" : ["m365_mail_read"] }');
});

it.each([
  ["config", '{"allow":["outlook_*"]}'],
  ["config", '{"allow":["m365_*"]}'],
  ["config", '{"allow":["outlook_read","m365_mail_send"]}'],
  ["config", '{"features":["mail-read"],"allow":["m365_mail_send"]}'],
  ["config", '{"custom":{"deny":["outlook_send"]}}'],
  ["config", '{"allow":["outlook_?ead"]}'],
  ["config", '{"deny":["outlook_unknown"]}'],
  ["config", '{"allow":["outlook_read"],"allow":[]}'],
  ["config", '{"features":["unknown"]}'],
  ["config", '{"features":["mail-read,mail-send"]}'],
  ["config", '{"deny":"outlook_delete"}'],
  ["config", '{"token":"' + secret + '",}'],
  ["env", 'M365_FEATURES=${FEATURES}'],
  ["env", 'OTHER="multiline\nM365_FEATURES=mail-send\n"'],
  ["env", "M365_FEATURES=mail-read\nM365_FEATURES=mail-send"],
  ["text", "onedrive-read"],
  ["text", "outlook_*"],
  ["text", "outlook_" + "${suffix}"],
  ["text", "outlook_work_calendar_fetch"],
  ["script", 'use("outlook_" + action)'],
  ["script", "unrelated --features mail-read"],
  ["script", "carapace-m365 send"],
])("stops before writing on ambiguous %s input %#", (kind, value) => {
  put("consumer", value);
  run(2, "--" + kind, "consumer");
  expect(read("consumer")).toBe(value);
  expect(readdirSync(root)).toEqual(["consumer"]);
});

it("refuses stale previews, changed targets and corrupted recovery files", () => {
  const args = ["--text", "a", "--text", "b"];
  put("a", "outlook_search");
  put("b", "outlook_read");
  const id = planId(run(0, ...args));
  put("b", "outlook_send");
  run(2, ...args, "--apply", id);
  expect(read("a")).toBe("outlook_search");
  put("b", "outlook_read");
  run(0, ...args, "--apply", id);
  put("b", "drift");
  run(2, ...args, "--rollback", id);
  expect(read("a")).toBe("m365_mail_search");
  put("b", "m365_mail_read");
  put(".m365-v2-" + id + "/1", "outlook_send");
  run(2, ...args, "--rollback", id);
  expect(read("b")).toBe("m365_mail_read");
});

it("rejects escapes, symlinks, aliases, insecure permissions and inventory collisions", () => {
  put("consumer", "outlook_send");
  put("names", '["m365_mail_send"]');
  run(2, "--text", "consumer", "--other-tools", "names");
  run(2, "--text", "consumer", "--text", "consumer");
  symlinkSync(file("consumer"), file("link"));
  symlinkSync(root, file("dir"));
  for (const path of ["link", "dir/consumer", "../consumer", file("consumer")]) run(2, "--text", path);
  chmodSync(file("consumer"), 0o666);
  run(2, "--text", "consumer");
  chmodSync(file("consumer"), 0o600);
  linkSync(file("consumer"), file("alias"));
  run(2, "--text", "consumer");
  expect(read("consumer")).toBe("outlook_send");
});

it("keeps per-provider and sender rules distinct and leaves local controls alone", () => {
  const policy = {
    tools: { byProvider: { a: { deny: ["outlook_send"] }, b: { allow: ["outlook_read"] } } },
    channels: { any: { toolsBySender: { owner: { alsoAllow: ["outlook_move"] } } } },
    access: { calendars: { personal: { read: ["*"] } } },
    localFileRoots: ["outlook_read"], oneDriveDeniedPaths: ["outlook_send"],
  };
  expect(JSON.parse(rewrite("config", JSON.stringify(policy)).after)).toEqual({
    ...policy, tools: { byProvider: { a: { deny: ["m365_mail_send"] }, b: { allow: ["m365_mail_read"] } } },
    channels: { any: { toolsBySender: { owner: { alsoAllow: ["m365_mail_move"] } } } },
  });
});

it("links the discoverable checkout agent and its local dependencies from the README", () => {
  const agentPath = ".github/agents/m365-migrate.agent.md";
  const agent = readFileSync(agentPath, "utf8");
  expect(readFileSync("README.md", "utf8")).toContain("](migration/1_7_to_2_0.md)");
  expect(readFileSync("migration/README.md", "utf8")).toContain("](1_7_to_2_0.md)");
  expect(agent).toContain("](../../migration/1_7_to_2_0.md)");
  const guide = readFileSync("migration/1_7_to_2_0.md", "utf8");
  expect(guide).toContain("# Upgrade from 1.7 to 2.0");
  const rows = [...agent.matchAll(/^\| `([^`]+)` \| `([^`]+)` \|$/gm)].map(match => match.slice(1));
  expect(rows).toEqual([...Object.entries(mapping.tools), ...Object.entries(mapping.features)]);
  expect(new Set(Object.values(mapping.tools)).size).toBe(43);
  expect(agent).toMatch(/^---\nname: M365 migration\ndescription: .+\n---/);
  expect(guide).toContain("](../" + agentPath + ")");
  expect(agent).toContain("/blob/v2.0.0/" + agentPath);
  for (const path of ["migration/migrate.mjs", "migration/v2.json"]) {
    expect(agent).toContain("../../" + path);
    expect(guide).toContain(path.replace("migration/", ""));
    expect(statSync(path).isFile()).toBe(true);
  }
});

const otherNames = ["outlook_work_calendar_fetch", "weather"];
const allOld = [...Object.keys(mapping.tools), ...otherNames];
const translated = name => mapping.tools[name] ?? name;
const allNew = allOld.map(translated);
function matchesAny(name, patterns) {
  return patterns.some(pattern => new RegExp("^" + pattern.replaceAll("*", ".*") + "$", "i").test(name));
}

// Denies take precedence at every level. Unlike a policy allow list, an
// explicit empty runtime cap denies every tool.
function effective(names, policies, cap) {
  return names.filter(name => policies.every(({ allow, deny }) =>
    (!allow?.length || matchesAny(name, allow)) && !matchesAny(name, deny ?? [])) &&
    (cap === undefined || matchesAny(name, cap)));
}

it("keeps provider and sender denials for IDs named like structural keys through apply and restore", () => {
  const ids = ["access", "plugins", "accounts", "byProvider", "toolsBySender", "toolsAllow"];
  const rules = tool => Object.fromEntries(ids.map(id => [id, { deny: [tool] }]));
  const local = {
    features: ["mail-read"], access: { calendars: { family: { read: [{ agent: "outlook_send" }] } } },
    localTransfers: { uploadRoot: "/private/outlook_send" },
    mailAttachmentAccess: { agent: "outlook_send", actions: ["draft"], directories: ["/private/reports"] },
  };
  const original = {
    tools: { allow: ["outlook_*"], byProvider: rules("outlook_send") },
    channels: { example: { toolsBySender: rules("outlook_delete") } },
    plugins: { allow: ["outlook_read"], entries: {
      m365: { config: { accounts: { access: local, plugins: local, accounts: local } } },
      other: { config: { tools: { deny: ["outlook_read"] } } },
    } },
  };
  const args = ["--config", "policy", "--other-tools", "other"];
  put("policy", JSON.stringify(original));
  put("other", JSON.stringify(otherNames));
  const id = planId(run(1, ...args, "--check"));
  run(0, ...args, "--apply", id);
  const next = JSON.parse(read("policy"));
  for (const key of ids) {
    const policies = data => [data.tools, data.tools.byProvider[key], data.channels.example.toolsBySender[key]];
    const permitted = effective(allNew, policies(next));
    expect(permitted).toEqual(effective(allOld, policies(original)).map(translated));
    expect(permitted).not.toContain("m365_mail_send");
    expect(permitted).not.toContain("m365_mail_delete");
    expect(permitted).toContain("outlook_work_calendar_fetch");
  }
  expect(next.plugins.allow).toEqual(original.plugins.allow);
  expect(next.plugins.entries.other).toEqual(original.plugins.entries.other);
  for (const account of Object.values(next.plugins.entries.m365.config.accounts)) {
    expect(account).toEqual({ ...local, features: ["Mail.Read"] });
  }
  run(0, ...args, "--check");
  run(0, ...args, "--rollback", id);
  expect(read("policy")).toBe(JSON.stringify(original));
});

it("translates explicit agentTurn caps and messages together, preserving effective restrictions", () => {
  const caps = [["outlook_read"], ["outlook_*", "weather"], [], ["*"], undefined];
  const original = JSON.stringify({ jobs: caps.map(toolsAllow => ({
    payload: { kind: "agentTurn", message: "Use outlook_read", toolsAllow },
  })) });
  put("cron", original);
  put("other", JSON.stringify(otherNames));
  const args = ["--config", "cron", "--other-tools", "other"];
  const id = planId(run(0, ...args));
  expect(read("cron")).toBe(original);
  run(0, ...args, "--apply", id);
  const { jobs } = JSON.parse(read("cron"));
  for (const [i, { payload }] of jobs.entries()) {
    expect(payload.message).toBe("Use m365_mail_read");
    expect(effective(allNew, [], payload.toolsAllow)).toEqual(effective(allOld, [], caps[i]).map(translated));
  }
  expect(jobs[0].payload.toolsAllow).toEqual(["m365_mail_read"]);
  expect(jobs[2].payload.toolsAllow).toEqual([]);
  expect(jobs[3].payload.toolsAllow).toEqual(["*"]);
  expect(jobs[4].payload).not.toHaveProperty("toolsAllow");
  run(0, ...args, "--check");
  run(0, ...args, "--rollback", id);
  expect(read("cron")).toBe(original);
});

it.each([
  { payload: { kind: "agentTurn", toolsAllow: ["m365_*"] } },
  { payload: { kind: "agentTurn", toolsAllow: ["*_send"] } },
  { payload: { kind: "agentTurn", toolsAllow: "outlook_read" } },
  { payload: { kind: "agentTurn", toolsAllow: ["outlook_read"], toolsAllowIsDefault: true } },
  { payload: { kind: "agentTurn", toolsAllow: ["outlook_read"] }, runtimeAuthority: {} },
  { payload: { kind: "agentTurn", toolsAllow: ["outlook_read"] }, scheduledToolPolicy: {} },
  { payload: { kind: "script", toolsAllow: ["outlook_read"] } },
  { custom: { payload: { kind: "agentTurn", toolsAllow: ["outlook_read"] } } },
  { custom: { toolsAllow: ["outlook_read"] } },
  { tools: { byProvider: { access: { unexpected: { deny: ["outlook_send"] } } } } },
  { toolsBySender: { plugins: { unexpected: { deny: ["outlook_send"] } } } },
  { tools: { byProvider: { plugins: { deny: ["m365_*"] } } } },
])("refuses unknown layouts, managed cron and newly matching caps before any write %#", value => {
  const args = ["--text", "instructions", "--config", "policy", "--other-tools", "other"];
  put("instructions", "Use outlook_read");
  put("policy", JSON.stringify(value));
  put("other", JSON.stringify(otherNames));
  run(2, ...args);
  run(2, ...args, "--check");
  run(2, ...args, "--apply", "a".repeat(64));
  expect(read("instructions")).toBe("Use outlook_read");
  expect(read("policy")).toBe(JSON.stringify(value));
  expect(readdirSync(root).sort()).toEqual(["instructions", "other", "policy"]);
});

it("previews the actual onedrive-read feature and command changes even in one file", () => {
  const env = "M365_FEATURES=onedrive-read\n";
  const command = "carapace-m365 onedrive-read\n";
  put("broker.env", env);
  put("script", env + command);
  const args = ["--env", "broker.env", "--script", "script"];
  const preview = run(0, ...args);
  const [first, second] = preview.split("\n");
  expect(first.trim()).toBe("File 1 onedrive-read -> Files.Read");
  expect(second.trim()).toBe("File 2 onedrive-read -> Files.Read, onedrive-read -> m365-files-read");
  const id = planId(preview);
  run(0, ...args, "--apply", id);
  expect(read("broker.env")).toBe("M365_FEATURES=Files.Read\n");
  expect(read("script")).toBe("M365_FEATURES=Files.Read\ncarapace-m365 m365-files-read\n");
  run(0, ...args, "--check");
  run(0, ...args, "--rollback", id);
  expect(read("broker.env")).toBe(env);
  expect(read("script")).toBe(env + command);
});

function exportRow(payload, metadata = {}) {
  const job = { id: secret, enabled: false, payload, ...metadata };
  return {
    job_id: secret, enabled: Number(job.enabled), payload_kind: payload.kind,
    state_json: JSON.stringify({ status: secret }), job_json: JSON.stringify(job),
  };
}

it("audits all encoded rows with redacted diagnostics, including disabled commands and managed caps", () => {
  const provenance = { scheduledToolPolicy: { ownerSessionKey: secret }, toolsAllowProvenance: { source: secret } };
  const command = { kind: "command", argv: ["echo", secret] };
  const turn = { kind: "agentTurn", message: secret };
  const rows = [
    exportRow(command),
    exportRow({ ...command, toolsAllow: ["weather", "outlook_send"], toolsAllowIsDefault: true }, provenance),
    exportRow({ ...turn, message: secret + " outlook_read outlook_search", toolsAllow: ["*"] }),
    exportRow({ ...turn, toolsAllow: ["weather"], toolsAllowIsDefault: true }, provenance),
    exportRow({ ...turn, toolsAllow: ["onedrive_list", "weather"], toolsAllowIsDefault: true },
      { ...provenance, enabled: true }),
    exportRow({ ...turn, toolsAllow: [] }),
    exportRow({ ...command, argv: ["carapace-m365", "outlook-calendar-fetch"] }),
  ];
  const original = JSON.stringify(rows);
  put("export", original);
  const args = ["--config", "export"];
  const output = run(2, ...args);
  expect(output).toContain("Rows 7. Caps missing 2, universal 1, explicit 4, managed 3");
  expect(output).toContain("Row 2 disabled, command, managed, explicit cap, embedded references 0, affected cap entries 1");
  expect(output).toContain("Row 3 disabled, agentTurn, unmanaged, universal cap, embedded references 2, affected cap entries 0");
  expect(output).toContain("Row 5 enabled, agentTurn, managed, explicit cap, embedded references 0, affected cap entries 1");
  expect(output).toContain("Row 7 disabled, command, unmanaged, missing cap, embedded references 1");
  expect(output).not.toMatch(/Row (1|4|6) |Plan ID|Clean|weather|outlook_|onedrive_|echo/);
  expect(run(2, ...args, "--check")).toBe(output);
  expect(run(2, ...args, "--apply", "0".repeat(64))).toBe(output);
  expect(read("export")).toBe(original);
  expect(readdirSync(root)).toEqual(["export"]);
});

it("accepts an unaffected re-export for inspection only and keeps each independent cap equivalent", () => {
  const other = "outlook_work_calendar_fetch";
  const turn = { kind: "agentTurn", message: "Use **m365_mail_read** with " + other };
  const caps = [undefined, [], ["*"], ["outlook_read", other], ["weather"]];
  const rows = caps.map((cap, index) => exportRow({
    ...turn, toolsAllow: cap?.map(translated), ...(index === 3 ? { toolsAllowIsDefault: true } : {}),
  }, { enabled: index === 3, ...(index === 3 ? { scheduledToolPolicy: { ownerSessionKey: secret } } : {}) }));
  put("inventory", JSON.stringify(otherNames));
  const args = ["--config", "export", "--other-tools", "inventory"];
  for (const data of [rows, { jobs: rows }, { rows }, { cron_jobs: rows, version: 1 }]) {
    const original = JSON.stringify(data);
    put("export", original);
    run(2, "--config", "export", "--check");
    expect(run(0, ...args, "--check")).toContain("Rows 5. Caps missing 1, universal 1, explicit 3, managed 1");
    expect(run(2, ...args, "--apply", "f".repeat(64))).toContain("read-only");
    expect(read("export")).toBe(original);
  }
  for (const [index, row] of rows.entries()) {
    const job = JSON.parse(row.job_json);
    expect(job.enabled).toBe(index === 3);
    expect(effective(allNew, [], job.payload.toolsAllow)).toEqual(effective(allOld, [], caps[index]).map(translated));
  }
  expect(readdirSync(root).sort()).toEqual(["export", "inventory"]);
});

it("prevents a mixed batch from altering any file and supports a separate, reversible consumer migration", () => {
  const job = exportRow({ kind: "agentTurn", message: secret, toolsAllow: ["weather"] });
  const original = JSON.stringify(job);
  put("export", original);
  const prompt = "Use outlook_read and outlook_work_calendar_fetch";
  put("prompt", prompt);
  put("tools", JSON.stringify(otherNames));
  const args = ["--text", "prompt", "--other-tools", "tools"];
  const id = planId(run(0, ...args));
  run(2, ...args, "--config", "export", "--apply", id);
  expect(read("prompt")).toBe(prompt);
  expect(readdirSync(root).sort()).toEqual(["export", "prompt", "tools"]);
  run(0, ...args, "--apply", id);
  expect(read("prompt")).toBe("Use m365_mail_read and outlook_work_calendar_fetch");
  run(0, ...args, "--rollback", id);
  expect(read("prompt")).toBe(prompt);
  expect(read("export")).toBe(original);
});

it.each([
  '{"job_json":null}', '{"job_json":"not json"}', '{"job_json":{}}', '{"job_json":"[]"}',
  JSON.stringify({ job_json: JSON.stringify({ payload: { kind: "unknown" } }) }),
  JSON.stringify({ job_json: '{"payload":{"kind":"agentTurn","message":"outlook_read","mess\\u0061ge":"safe"}}' }),
  '{"job_json":"{}","job\\u005fjson":"{}"}',
  '{"state_json":"{}","payload":{"message":"outlook_read"}}',
  JSON.stringify({ job_json: JSON.stringify({ job_json: "{}", payload: { kind: "heartbeat" } }) }),
  JSON.stringify({ ...exportRow({ kind: "heartbeat" }), enabled: true }),
  JSON.stringify({ ...exportRow({ kind: "heartbeat" }), tools: { deny: ["outlook_send"] } }),
  JSON.stringify({ rows: [exportRow({ kind: "heartbeat" })], jobs: [] }),
  JSON.stringify([exportRow({ kind: "heartbeat" }), { payload: { kind: "heartbeat" } }]),
  ...[["m365_*"], ["*_send"], ["outlook_*"], ["*", "weather"], ["outlook_unknown"], [42], "weather"].map(
    toolsAllow => JSON.stringify(exportRow({ kind: "agentTurn", message: secret, toolsAllow }))),
])("refuses ambiguous encoded data or policy %# without mutation", source => {
  put("export", source);
  put("inventory", JSON.stringify(otherNames));
  const args = ["--config", "export", "--other-tools", "inventory"];
  expect(run(2, ...args, "--check")).not.toContain("Clean");
  run(2, ...args, "--apply", "a".repeat(64));
  expect(read("export")).toBe(source);
  expect(readdirSync(root).sort()).toEqual(["export", "inventory"]);
});

it("rejects inventory bypasses, disguised exports, unmanaged edits to provenance and mixed scripts", () => {
  put("policy", '{"tools":{"allow":["outlook_*"]}}');
  for (const names of [["outlook_*"], ["outlook_read"], ["m365_mail_read"], ["outlook-read"], ["weather", "weather"]]) {
    put("inventory", JSON.stringify(names));
    run(2, "--config", "policy", "--other-tools", "inventory");
  }
  put("inventory", JSON.stringify(otherNames));
  for (const [kind, value] of [
    ["text", "Use outlook_*"],
    ["text", "*outlook_work_calendar_fetch*"],
    ["text", "Use *_send"],
    ["config", JSON.stringify(exportRow({ kind: "agentTurn", message: "Use *outlook_work_calendar_fetch" }))],
    ["config", JSON.stringify({ payload: { kind: "command", argv: ["carapace-m365", "outlook-read"] } })],
    ["text", JSON.stringify(exportRow({ kind: "agentTurn", message: "Use outlook_read" }))],
    ["script", "carapace-m365 outlook-read\nrun_other_code"],
    ["script", "carapace-m365 outlook-read | other"],
    ["script", "carapace-m365 outlook-read\necho outlook_work_calendar_fetch"],
    ["config", JSON.stringify({ scheduledToolPolicy: { toolName: "outlook_read" } })],
    ["config", JSON.stringify({ payload: { kind: "agentTurn", message: "outlook_read" }, runtimeAuthority: {} })],
  ]) {
    put("input", value);
    run(2, "--" + kind, "input", "--other-tools", "inventory", "--check");
    expect(read("input")).toBe(value);
  }
});
