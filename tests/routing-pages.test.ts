import { afterEach, beforeEach, expect, it, vi } from "vitest";
import { run } from "carapace-plugin-sdk/cli";
import type { PluginTool } from "carapace-plugin-sdk";
import { createEntry } from "../src/plugin.js";
import { DirectTokenStateStore } from "../src/direct-token-state.js";
import { GRAPH_BASE } from "../src/graph-url.js";
import { mockHttpsSeq, type MockResponse } from "./mock-https.js";

const originalArgv = process.argv;
let sequence = 0;
const page = (value: object[], next?: string): MockResponse =>
  [JSON.stringify({ value, "@odata.nextLink": next }), 200];
const grant = (scope: string): MockResponse =>
  [JSON.stringify({ access_token: "synthetic-access", scope }), 200];
const next = (path: string) => GRAPH_BASE + path + "?%24skiptoken=Ab%2Bcd%3D";
const broker = () => ({
  tokenBrokerUrl: "https://broker.example.invalid/token/profile-" + ++sequence,
  tokenBrokerSecret: "synthetic-secret-" + sequence,
});
beforeEach(() => {
  vi.stubEnv("M365_TOKEN_BROKER_URL", "");
  vi.stubEnv("M365_TOKEN_BROKER_SECRET", "");
  vi.stubEnv("M365_FEATURES", "");
});
afterEach(() => {
  vi.restoreAllMocks();
  vi.unstubAllEnvs();
  process.argv = originalArgv;
});

function registered(config: object) {
  const tools: Record<string, ((host: { agentId: string }) => PluginTool | null) & PluginTool> = {};
  createEntry().register({
    pluginConfig: { ...config },
    registerTool(tool, options) { tools[options!.name!] = tool as typeof tools[string]; },
  });
  return tools;
}

async function cli(features: string, ...args: string[]) {
  const profile = broker();
  vi.stubEnv("M365_TOKEN_BROKER_URL", profile.tokenBrokerUrl);
  vi.stubEnv("M365_TOKEN_BROKER_SECRET", profile.tokenBrokerSecret);
  vi.stubEnv("M365_FEATURES", features);
  vi.stubEnv("M365_ACCOUNT_ALIAS", "Office");
  const output = vi.spyOn(console, "log").mockImplementation(() => {});
  const error = vi.spyOn(console, "error").mockImplementation(() => {});
  vi.spyOn(process, "exit").mockImplementation(() => { throw new Error(String(error.mock.lastCall?.[0])); });
  process.argv = ["node", "m365", ...args, "--json"];
  await run(createEntry(), { binName: "m365", envPrefix: "M365" });
  return JSON.parse(output.mock.lastCall![0]);
}

it("exposes only the selected agent's tools and safe label, rechecking access on each call", async () => {
  const office = { ...broker(), agents: ["a"], features: ["Mail.Read"], accountAlias: "Office" };
  const home = { ...broker(), agents: ["b"], features: ["Mail.Send"], accountAlias: "Home" };
  const tools = registered({ accounts: { privateId: office, sibling: home } });
  expect(tools.m365_calendars_fetch).toBeUndefined();
  expect(tools.m365_mail_search_store).toBeUndefined();
  expect(tools.m365_mail_send({ agentId: "a" })).toBeNull();
  expect(tools.m365_mail_list_inbox({ agentId: "b" })).toBeNull();
  const host = { agentId: "a" };
  const inbox = tools.m365_mail_list_inbox(host)!;
  host.agentId = "b";
  expect(inbox.description).toContain("Office");
  const wire = mockHttpsSeq(grant("Mail.Read"), page([]));
  for (const key of ["account", "accountId", "from", "sender", "senderIsOwner", "agentId", "tokenBrokerUrl"]) {
    expect((await inbox.execute("id", { [key]: "b" })).details).toHaveProperty("error");
  }
  expect(wire).not.toHaveBeenCalled();
  const response = await inbox.execute("id", {});
  expect(response.details).toMatchObject({ account: { alias: "Office", access: "Mail.Read" }, count: 0 });
  expect(JSON.stringify([response, inbox.description])).not.toMatch(/privateId|Home|sibling|synthetic|example.invalid/);
  expect(wire.mock.calls[0][0]).toBe(office.tokenBrokerUrl);
  expect(wire.mock.calls[0][1]).toMatchObject({ method: "POST", headers: { Authorization: "Bearer " + office.tokenBrokerSecret } });
  expect(wire.mock.calls[1][1]).toMatchObject({ method: "GET", headers: { Authorization: "Bearer synthetic-access" } });
  office.features = [];
  expect((await inbox.execute("id", {})).details).toHaveProperty("error");
  expect(wire).toHaveBeenCalledTimes(2);
});

it("rejects shared, ambiguous and missing mappings without using default authority", async () => {
  const a = { ...broker(), agents: ["a"], features: ["Mail.Read"] };
  const b = { ...broker(), agents: ["b"], features: ["Mail.Read"] };
  const wire = mockHttpsSeq();
  for (const override of [{ agents: ["a"] }, { tokenBrokerSecret: a.tokenBrokerSecret },
    { tokenBrokerUrl: a.tokenBrokerUrl.replace("broker.", "BROKER.") + "/" }]) {
    const tools = registered({ accounts: { a, b: { ...b, ...override } } });
    expect(tools.m365_mail_list_inbox({ agentId: "a" })).toBeNull();
    expect((await tools.m365_mail_list_inbox.execute("id", { agentId: "a" })).details).toHaveProperty("error");
  }
  expect(Object.keys(registered({ accounts: { bad: { ...a, features: undefined } } }))).toEqual([]);
  expect(wire).not.toHaveBeenCalled();
});

it.each(["--account", "--agent-id", "--sender", "--from", "--token-broker-url"])(
  "rejects CLI %s on send before broker access", async flag => {
    const wire = mockHttpsSeq();
    await expect(cli("Mail.Send", "m365-mail-send", "a@example.invalid", "subject", "body", flag, "other"))
      .rejects.toThrow(/Unknown or duplicate/);
    expect(wire).not.toHaveBeenCalled();
  },
);

it("passes CLI arrays as recipients and never retries a failed write", async () => {
  const wire = mockHttpsSeq(grant("Mail.Send"), ['{"error":{"message":"private"}}', 503]);
  const result = await cli("Mail.Send", "m365-mail-send", "--to", '["a@example.invalid","b@example.invalid"]',
    "--body", "body", "--subject", "subject");
  expect(result.error).toContain("HTTP 503");
  expect(result.error).not.toContain("private");
  expect(wire).toHaveBeenCalledTimes(2);
  expect(JSON.parse(wire.mock.results[1].value.write.mock.calls[0][0]).message.toRecipients).toHaveLength(2);
});

it("runs a paged CLI inbox read against only the configured broker and folder", async () => {
  const link = next("/me/mailFolders(%27inbox%27)/messages");
  const wire = mockHttpsSeq(grant("mail.read"), page([{ id: "a" }], link), page([{ id: "b" }, { id: "c" }]));
  expect(await cli("Mail.Read", "m365-mail-list-inbox", "inbox", "2")).toMatchObject({
    messages: [{ id: "a" }, { id: "b" }], count: 2, truncated: true, account: { alias: "Office", access: "Mail.Read" },
  });
  expect(JSON.parse(wire.mock.results[0].value.write.mock.calls[0][0])).toEqual({ scopes: ["Mail.Read"] });
  expect(wire.mock.calls[2][0]).toBe(link);
});

it("pages task-list lookup and filters completed tasks before limiting", async () => {
  const lists = next("/me/todo/lists");
  const tasks = next("/me/todo/lists('A%2FB=')/tasks");
  const wire = mockHttpsSeq(grant("Tasks.Read"), page([], lists), page([{ id: "A/B=", displayName: "Team" }]),
    page([{ status: "completed" }], tasks), page([{ title: "open" }]));
  const tool = registered({ ...broker(), features: ["Tasks.Read"] }).m365_tasks_list;
  expect((await tool.execute("id", { task_list: "Team", limit: 1 })).details)
    .toMatchObject({ count: 1, truncated: false, tasks: [{ title: "open" }] });
  expect(wire.mock.calls.map(call => call[0]).slice(2)).toEqual([lists,
    GRAPH_BASE + "/me/todo/lists/A%2FB%3D/tasks?$top=100", tasks]);
});

it.each(["/me/mailFolders/archive/messages", "/users/other/mailFolders/inbox/messages",
  "/me/mailFolders/x/../inbox/messages", "/me/mailFolders/inbox/messages/../messages"])(
  "refuses a changed or normalized inbox continuation %s", async resource => {
    const wire = mockHttpsSeq(grant("Mail.Read"), page([], next(resource)));
    const tools = registered({ ...broker(), features: ["Mail.Read"] });
    expect((await tools.m365_mail_list_inbox.execute("id", {})).details).toMatchObject({ error: expect.stringMatching(/continuation/) });
    expect(wire).toHaveBeenCalledTimes(2);
  },
);

it("stops OneDrive cycles across calls and denies cursor reuse by a sibling before token lookup", async () => {
  const a = { ...broker(), agents: ["a"], features: ["Files.Read"] };
  const b = { ...broker(), agents: ["b"], features: ["Files.Read"] };
  const tool = registered({ accounts: { a, b } }).m365_files_list;
  const link = next("/me/drive/root/children");
  const wire = mockHttpsSeq(grant("Files.Read"), page([], link), page([], link));
  const first = (await tool({ agentId: "a" })!.execute("id", {})).details as { next_cursor: string };
  expect(first).toMatchObject({ truncated: true, next_cursor: expect.any(String) });
  const args = { cursor: first.next_cursor };
  expect((await tool({ agentId: "b" })!.execute("id", args)).details).toHaveProperty("error");
  expect(wire).toHaveBeenCalledTimes(2);
  expect((await tool({ agentId: "a" })!.execute("id", args)).details).toMatchObject({ error: expect.stringMatching(/Repeated/) });
  expect(wire).toHaveBeenCalledTimes(3);
});

it("allows explicit CLI OneDrive paging within one process", async () => {
  const link = next("/me/drive/root/search(q='Team')");
  const wire = mockHttpsSeq(grant("Files.Read"), page([], link), page([{ id: "result" }]));
  expect(await cli("Files.Read", "m365-files-search", "--query", "Team", "--pages", "2"))
    .toMatchObject({ truncated: false, count: 1, next_cursor: null });
  expect(wire.mock.calls[2][0]).toBe(link);
});

it("denies the bundled app and personal state path for work before any request", async () => {
  const read = vi.spyOn(DirectTokenStateStore.prototype, "load").mockImplementation(() => { throw new Error("Unexpected state access"); });
  vi.stubEnv("M365_CLIENT_ID", "");
  vi.stubEnv("M365_DIRECT_TOKEN_STATE_PATH", "");
  const wire = mockHttpsSeq();
  for (const [clientId, message] of [["", "own Microsoft app"], ["work-app", "directTokenStatePath"]]) {
    const tools = registered({ tenant: "organizations", clientId, features: ["Mail.Read"] });
    expect((await tools.m365_mail_list_inbox.execute("id", {})).details)
      .toMatchObject({ error: expect.stringContaining(message) });
  }
  expect(read).not.toHaveBeenCalled();
  expect(wire).not.toHaveBeenCalled();
});

it("denies a partial broker grant before Graph, even when another feature is enabled", async () => {
  const wire = mockHttpsSeq(grant("Mail.Read"));
  const tools = registered({ ...broker(), features: ["Mail.Read", "Tasks.Read"] });
  expect((await tools.m365_tasks_list_task_lists.execute("id", {})).details)
    .toMatchObject({ error: expect.stringMatching(/incomplete scopes/) });
  expect(wire).toHaveBeenCalledTimes(1);
});

it("preserves calendar scope for paged calendar lookup and UID results", async () => {
  const calendars = next("/me/calendars");
  const events = next("/me/calendars(%27other=%27)/events");
  const wire = mockHttpsSeq(grant("Calendars.Read"), page([{ name: "Calendar", id: "C", isDefaultCalendar: true }], calendars),
    page([{ name: "Family", id: "other=" }]),
    page([], events), page([{ id: "event" }]));
  const tool = registered({ ...broker(), features: ["Calendars.Read"] }).m365_calendars_query_events;
  const result = await tool.execute("id", { calendar: "family", uid: "uid" });
  expect(result.details).toMatchObject({ events: [{ id: "event" }], truncated: false });
  expect(wire.mock.calls[2][0]).toBe(calendars);
  expect(wire.mock.calls[4][0]).toBe(events);
});

it("reads later mail folders and refuses a looping continuation", async () => {
  const link = next("/me/mailFolders");
  const wire = mockHttpsSeq(grant("Mail.ReadWrite"), page([], link), page([{ id: "2", displayName: "Folder" }]),
    page([], link), page([], link));
  const tool = registered({ ...broker(), features: ["Mail.ReadWrite"] }).m365_mail_manage_folders;
  expect((await tool.execute("id", {})).details).toMatchObject({ folders: [{ id: "2" }], truncated: false });
  expect((await tool.execute("id", {})).details).toMatchObject({ error: expect.stringMatching(/pagination/) });
  expect(wire).toHaveBeenCalledTimes(5);
});
