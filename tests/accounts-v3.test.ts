import { afterEach, expect, it, vi } from "vitest";
import { mkdtempSync, readFileSync, rmSync } from "node:fs";
import { resolve } from "node:path";
import type { HostToolContext, PluginTool } from "carapace-plugin-sdk";
import { createEntry } from "../src/plugin.js";
import { effectiveM365Features } from "@carapace/m365-graph-auth";
import { mockHttpsSeq, type MockResponse } from "./mock-https.js";

const read = "Calendars.Read";
const write = "Calendars.ReadWrite";
const query = "m365_calendars_query_events";
const create = "m365_calendars_create_event";
const shared = { agentId: "shared" };
const range = { after: "2027-01-01", before: "2027-01-01" };
const event = { subject: "Test", start: "2027-01-01T08:00" };
const json = (body: unknown, status = 200): MockResponse => [JSON.stringify(body), status];
const grant = (scope: string, access_token = "fake-access") => json({ scope, access_token });
const calendars = json({ value: [{ id: "C", name: "Calendar", isDefaultCalendar: true }] });
let sequence = 0;
const broker = () => ({
  tokenBrokerUrl: "https://mock.invalid/token/route-" + ++sequence,
  tokenBrokerSecret: "mock-broker-secret-" + sequence,
});
function example() {
  return { accounts: {
    alpha: { ...broker(), features: [write], agents: { shared: [read], solo: ["*"] } },
    beta: { ...broker(), features: [write], agents: { shared: ["*"] },
      access: { calendars: { personal: { read: ["*"], write: [{ agent: "shared", sender: "owner" }] } } } },
    hidden: { ...broker(), features: [write], agents: { admin: ["*"] } },
  } };
}
type Factory = ((host?: HostToolContext) => PluginTool | null) & PluginTool;
function register(pluginConfig: Record<string, unknown>) {
  const tools: Record<string, Factory> = {};
  createEntry().register({ pluginConfig, registerTool(factory, opts) {
    const name = opts!.name!;
    expect(tools[name]).toBeUndefined();
    tools[name] = factory as Factory;
  } });
  return tools;
}
const execute = async (tool: PluginTool, args = {}) => (await tool.execute("id", args)).details;
afterEach(() => { vi.restoreAllMocks(); vi.unstubAllEnvs(); });

it("selects per operation and contacts only the chosen broker for identical queries", async () => {
  const config = example();
  const tools = register(config);
  const both = tools[query](shared)!;
  expect(both.parameters).toMatchObject({ properties: { account: { enum: ["alpha", "beta"] } }, required: ["account"] });
  expect(JSON.stringify(both)).not.toMatch(/hidden|route-|mock-broker/);
  const solo = tools[query]({ agentId: "solo" })!;
  expect(solo.parameters).toMatchObject({ properties: { account: { enum: ["alpha"] } } });
  expect(tools[create](shared)!.parameters).toMatchObject({ properties: { account: { enum: ["beta"] } } });
  const wire = mockHttpsSeq(grant(read, "alpha-access"), calendars, json({ value: [] }),
    grant(read, "beta-access"), calendars, json({ value: [] }));
  expect(await execute(solo, range)).toMatchObject({ account: { alias: "alpha" }, events: [] });
  expect(await execute(both, { ...range, account: "beta" })).toMatchObject({ account: { alias: "beta" }, events: [] });
  expect(wire.mock.calls.map(([url]) => url).filter(url => String(url).startsWith("https://mock.")))
    .toEqual([config.accounts.alpha.tokenBrokerUrl, config.accounts.beta.tokenBrokerUrl]);
  expect(wire.mock.calls[2][0]).toBe(wire.mock.calls[5][0]);
  for (const [index, token] of [[2, "alpha-access"], [5, "beta-access"]] as const) {
    expect(wire.mock.calls[index][1]).toMatchObject({ headers: { Authorization: "Bearer " + token } });
  }
});

it("denies ambiguity, overrides, stale grants, disabled tools and sender failures without a request", async () => {
  const config = example();
  const tools = register(config);
  const wire = mockHttpsSeq();
  const both = tools[query](shared)!;
  expect(tools[query]()).toBeNull();
  expect(tools[query]({ agentId: "unknown" })).toBeNull();
  expect(await execute(tools[query], { account: "alpha" })).toHaveProperty("error");
  expect(await execute(both, range)).toEqual({ error: "Specify account. Eligible accounts: alpha, beta" });
  for (const extra of [{ account: "hidden" }, { account: null }, { account: "alpha", agentId: "solo" },
    { account: "alpha", requesterSenderId: "owner" }, { account: "alpha", senderIsOwner: true }]) {
    const result = await execute(both, { ...range, ...extra });
    expect(result).toHaveProperty("error");
    expect(JSON.stringify(result)).not.toMatch(/hidden|alpha|beta/);
  }
  const writeTool = tools[create](shared)!;
  expect(await execute(writeTool, event)).toMatchObject({ error: expect.stringMatching(/denied/) });
  expect(await execute(writeTool, { ...event, account: "alpha" })).toHaveProperty("error");
  expect(await execute(tools[create]({ agentId: "solo" })!, event)).toHaveProperty("error");
  expect(tools.m365_calendars_create_meeting).toBeUndefined();
  const stale = tools[query]({ ...shared, getRuntimeConfig: () => ({ plugins: { entries: {} } }) })!;
  expect(await execute(stale, { ...range, account: "alpha" })).toHaveProperty("error");
  config.accounts.beta.agents.shared = [];
  expect(await execute(both, range)).toHaveProperty("error");
  expect(wire).not.toHaveBeenCalled();
});

it("rejects cached sends when live plugin authority disappears, even with a matching cached config", async () => {
  const config = { accounts: { alpha: { ...broker(), features: ["Mail.Send"], agents: { shared: ["*"] } } } };
  const entries = { m365: { enabled: true, config: structuredClone(config) } };
  const active = { plugins: { entries, allow: ["m365"] } };
  let runtime: unknown = active;
  const getRuntimeConfig = vi.fn(() => runtime);
  const factory = register(config).m365_mail_send;
  const send = factory({ ...shared, runtimeConfig: active, getRuntimeConfig })!;
  const message = { to: "user@example.invalid", subject: "Test", body: "Fixture" };
  const wire = mockHttpsSeq(grant("Mail.Send"), json({}, 202));
  for (const revoked of [
    undefined, null, {}, { plugins: {} }, { plugins: { enabled: false } },
    { plugins: { enabled: false, entries } }, { plugins: { entries: {} } },
    { plugins: { entries: { m365: { ...entries.m365, enabled: false } } } },
    { plugins: { entries: { m365: { config: { accounts: {} } } } } },
    { plugins: { entries, deny: ["M365"] } }, { plugins: { entries, allow: ["other"] } },
  ]) {
    runtime = revoked;
    expect(await execute(send, message)).toMatchObject({ error: expect.stringMatching(/permissions changed/) });
    expect(wire).not.toHaveBeenCalled();
  }
  getRuntimeConfig.mockImplementationOnce(() => { throw new Error("Config unavailable"); });
  expect(await execute(send, message)).toHaveProperty("error");
  for (const key of ["runtimeConfig", "config"] as const) {
    const host: HostToolContext = { ...shared, [key]: active };
    const cached = factory(host)!;
    host[key] = undefined;
    expect(await execute(cached, message)).toHaveProperty("error");
  }
  expect(wire).not.toHaveBeenCalled();
  runtime = active;
  getRuntimeConfig.mockClear();
  expect(await execute(send, message)).toMatchObject({ accepted: true });
  expect(getRuntimeConfig).toHaveBeenCalledTimes(1);
  expect(wire.mock.calls.map(([url]) => url)).toEqual([
    config.accounts.alpha.tokenBrokerUrl, "https://graph.microsoft.com/v1.0/me/sendMail",
  ]);
});

it("allows the only writable account for an authorized sender and never retries an uncertain write", async () => {
  const config = example();
  const tool = register(config)[create]({ ...shared, requesterSenderId: "trusted", senderIsOwner: true })!;
  const wire = mockHttpsSeq(grant(write), calendars, json({}, 503));
  expect(await execute(tool, event)).toMatchObject({ error: expect.stringMatching(/503/) });
  expect(wire.mock.calls[0][0]).toBe(config.accounts.beta.tokenBrokerUrl);
  expect(wire.mock.calls.map(([, options]) => options.method)).toEqual(["POST", "GET", "POST"]);
});

it("intersects implied reads and optional scopes, without combining grants between accounts", async () => {
  expect(effectiveM365Features([write, "Mail.ReadWrite", "Notes.ReadWrite"], ["*"]))
    .toEqual([write, "Mail.ReadWrite", "Notes.ReadWrite", read, "Mail.Read"]);
  const tasks = "m365_tasks_create_from_mail";
  const optionalTools = [tasks, "m365_notes_read", "m365_notes_notebooks", "m365_calendars_free_busy"];
  const a = { ...broker(), features: ["Mail.ReadWrite", "Tasks.ReadWrite", "Notes.ReadWrite", write, "Notes.Read", "Notes.Create"],
    agents: { shared: ["Mail.Read", "Tasks.Read", "Notes.ReadWrite", write, "Notes.Create"], other: ["*"] },
    optionalTools, toolAgents: { m365_mail_read: ["other"] } };
  const b = { ...broker(), features: ["Tasks.ReadWrite"], optionalTools, agents: { shared: ["Tasks.ReadWrite"] } };
  const tools = register({ accounts: { a, b } });
  for (const name of [tasks, "m365_notes_read", "m365_mail_read"]) expect(tools[name](shared)).toBeNull();
  expect(tools.m365_mail_send).toBeUndefined();
  expect(tools.m365_calendars_free_busy).toBeUndefined();
  const wire = mockHttpsSeq(grant("Notes.Create"), json({ value: [] }));
  await execute(tools.m365_notes_notebooks(shared)!, {});
  expect(JSON.parse(wire.mock.results[0].value.write.mock.calls[0][0])).toEqual({ scopes: ["Notes.Create"] });
});

it("uses independent direct OAuth state despite ambient broker credentials, and refuses shared state", async () => {
  const dir = mkdtempSync(resolve("tests", "direct-v3-"));
  try {
    vi.stubEnv("M365_TOKEN_BROKER_URL", "https://ambient.invalid/token");
    vi.stubEnv("M365_TOKEN_BROKER_SECRET", "ambient-secret");
    const direct = (alias: string) => ({ directTokenStatePath: resolve(dir, alias),
      refreshToken: "seed-" + alias, features: ["Mail.Read"], agents: { shared: ["*"] } });
    const a = direct("alpha"), b = direct("beta");
    const wire = mockHttpsSeq(json({ access_token: "direct", refresh_token: "rotated", scope: "Mail.Read" }), json({ value: [] }));
    expect(() => register({ accounts: { a, b: { ...b, directTokenStatePath: a.directTokenStatePath } } })).toThrow(/shared/);
    const tool = register({ accounts: { a, b } }).m365_mail_list_inbox(shared)!;
    for (const args of [{}, { account: "unknown" }]) expect(await execute(tool, args)).toHaveProperty("error");
    expect(wire).not.toHaveBeenCalled();
    expect(await execute(tool, { account: "b" })).toMatchObject({ count: 0 });
    expect(wire.mock.calls[0][0]).toContain("login.microsoftonline.com/consumers/");
    expect(String(wire.mock.results[0].value.write.mock.calls[0][0])).toContain("refresh_token=seed-beta");
    expect(JSON.parse(readFileSync(b.directTokenStatePath, "utf8"))).toEqual({ refreshToken: "rotated" });
    expect(() => readFileSync(a.directTokenStatePath)).toThrow();
  } finally { rmSync(dir, { recursive: true, force: true }); }
});

it("rejects legacy and mixed fields at startup with migration guidance and fails closed on unassigned accounts", () => {
  const a = example().accounts.alpha;
  expect(register({ accounts: { a: { ...a, agents: undefined } } })).toEqual({});
  for (const [input, path] of [
    [{ defaultAgents: ["old"] }, "config.defaultAgents"],
    [{ accounts: { a }, features: [read] }, "config.features"],
    [{ accounts: { a: { ...a, agents: ["old"] } } }, "config.accounts.a.agents"],
    [{ accounts: { a: { ...a, accountAlias: "old" } } }, "config.accounts.a.accountAlias"],
    [{ accounts: { a: { ...a, features: ["Bogus"] } } }, "config.accounts.a.features"],
    [{ accounts: { a: { ...a, agents: { shared: ["*", read] } } } }, "config.accounts.a.agents"],
    [{ accounts: { a: { ...a, toolAgents: { bad: ["shared"] } } } }, "config.accounts.a.toolAgents"],
  ] as const) {
    expect(() => register(input)).toThrow(path);
    expect(() => register(input)).toThrow(/MIGRATION/);
  }
});
