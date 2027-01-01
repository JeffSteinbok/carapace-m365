import { generateKeyPairSync, sign } from "node:crypto";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { createEntry } from "../src/index.js";
import * as handlers from "../src/handlers.js";
import { GRAPH_BASE, RULE_COLLECTION } from "../src/graph-url.js";

const endpoint = GRAPH_BASE + RULE_COLLECTION;
const { privateKey, publicKey } = generateKeyPairSync("ed25519");
const access = {
  agent: "main", senderGroup: "owner",
  approvalPublicKey: publicKey.export({ format: "der", type: "spki" }).toString("base64"),
};
const context = { agentId: "main", messageChannel: "test", requesterSenderId: "caller", senderIsOwner: true };
const config = {
  features: ["MailboxSettings.ReadWrite"], inboxRuleAccess: access,
  tokenBrokerUrl: "http://127.0.0.1:18790/token", tokenBrokerSecret: "default-secret",
};
const mapped = {
  agents: ["other"], features: ["MailboxSettings.Read"], inboxRuleAccess: { ...access, agent: "other" },
  tokenBrokerUrl: "http://127.0.0.1:18790/token/partner", tokenBrokerSecret: "other-secret",
};
const rule = {
  id: "AA+abc=", sequence: 2, displayName: "Receipts", isReadOnly: false, hasError: false,
  isEnabled: false, actions: { markAsRead: true }, conditions: { subjectContains: ["receipt"] },
};
const target = { rule_id: rule.id };
const create = {
  displayName: rule.displayName, sequence: rule.sequence, actions: rule.actions, conditions: rule.conditions,
};
const graph = vi.fn<typeof fetch>();
function reply(value: unknown, status = 200) {
  graph.mockResolvedValueOnce(status === 204 ? new Response(null, { status }) : Response.json(value, { status }));
}

function setup(pluginConfig: Record<string, unknown> = config) {
  const tools: Record<string, any> = {};
  createEntry().register({
    pluginConfig,
    registerTool(tool, options) { tools[options!.name!] = tool; },
  });
  return {
    tools,
    async call(op: string, args: unknown = {}, host: object = context) {
      const tool = tools["m365_mailbox_rules_" + op](host);
      return (await tool.execute("call", args)).details;
    },
  };
}
function approve(preview: { approvalJson: string }) {
  return {
    nonce: JSON.parse(preview.approvalJson).nonce,
    signature: sign(null, Buffer.from(preview.approvalJson), privateKey).toString("base64"),
  };
}
beforeEach(() => {
  graph.mockReset().mockRejectedValue(new Error("unmocked request"));
  vi.stubGlobal("fetch", graph);
  vi.spyOn(handlers, "getGraphAccessToken").mockImplementation(async (_, scopes) => scopes[0]);
});
afterEach(() => {
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
  vi.useRealTimers();
});

describe("Inbox rule access", () => {
  it("does not imply mail access or expose writes to a reader", () => {
    expect(Object.keys(setup({ features: ["MailboxSettings.Read"] }).tools).sort())
      .toEqual(["m365_mailbox_rules_get", "m365_mailbox_rules_list"]);
    expect(Object.keys(setup().tools)).toHaveLength(7);
  });

  it("denies missing, forged, wrong and ambiguous contexts before token lookup", async () => {
    const { call } = setup();
    for (const host of [{}, { ...context, agentId: "family" }, { ...context, senderIsOwner: false },
      { ...context, requesterSenderId: "" }, { ...context, messageChannel: "" }]) {
      expect(await call("list", {}, host)).toHaveProperty("error");
    }
    expect(await setup({ features: config.features }).call("list")).toHaveProperty("error");
    expect(await call("list", { agentId: "main", senderIsOwner: true })).toHaveProperty("error");
    const ambiguous = setup({ ...config, accounts: { other: mapped }, defaultAgents: ["other"] });
    expect(ambiguous.tools.m365_mailbox_rules_list({ ...context, agentId: "other" })).toBeNull();
    expect(handlers.getGraphAccessToken).not.toHaveBeenCalled();
  });

  it("enforces the selected account after union registration without sharing credentials", async () => {
    const { call, tools } = setup({ ...config, accounts: { other: mapped }, defaultAgents: ["main"] });
    const other = { ...context, agentId: "other" };
    expect(tools.m365_mailbox_rules_enable(other)).toBeNull();
    expect(await call("get", { ...target, account: "other" })).toHaveProperty("error");
    expect(handlers.getGraphAccessToken).not.toHaveBeenCalled();
    reply(rule);
    expect(await call("get", target, other)).toMatchObject(rule);
    expect(handlers.getGraphAccessToken).toHaveBeenCalledWith(expect.objectContaining({
      tokenBrokerUrl: mapped.tokenBrokerUrl, tokenBrokerSecret: mapped.tokenBrokerSecret,
    }), ["MailboxSettings.Read"]);
    expect(graph).toHaveBeenCalledWith(endpoint + "/AA%2Babc%3D", expect.objectContaining({ redirect: "error" }));
  });

  it("rejects shared broker credentials, missing mapped features and missing account access", async () => {
    for (const other of [{ ...mapped, tokenBrokerSecret: config.tokenBrokerSecret },
      { ...mapped, features: undefined }, { ...mapped, inboxRuleAccess: undefined }, mapped]) {
      const sibling = { ...mapped, agents: ["third"], tokenBrokerUrl: mapped.tokenBrokerUrl + "/third",
        tokenBrokerSecret: other === mapped ? mapped.tokenBrokerSecret : "third-secret" };
      const { call, tools } = setup({ ...config, accounts: { other, sibling }, defaultAgents: ["main"] });
      const host = { ...context, agentId: "other" };
      if (!other.inboxRuleAccess) expect(await call("list", {}, host)).toHaveProperty("error");
      else expect(tools.m365_mailbox_rules_list(host)).toBeNull();
    }
    expect(handlers.getGraphAccessToken).not.toHaveBeenCalled();
  });

  it("requires both the agent and a sender in the configured channel group", async () => {
    const { call } = setup({ ...config, inboxRuleAccess: { ...access, senderGroup: "authorized" } });
    const host = { ...context, senderIsOwner: false, config: {
      accessGroups: { authorized: { type: "message.senders", members: { test: ["caller"] } } },
    } };
    expect(await call("get", target, { ...host, messageChannel: "other" })).toHaveProperty("error");
    reply(rule);
    expect(await call("get", target, host)).toMatchObject(rule);
  });
});

describe("Inbox rule operations", () => {
  it("preserves opaque paging queries, sorts by server order and flags malformed rules", async () => {
    const next = GRAPH_BASE + "/me/mailFolders(%27inbox%27)/messageRules?%24skiptoken=Ab%2B%3D";
    reply({ value: [rule], "@odata.nextLink": next });
    reply({ value: [{ ...rule, id: "earlier", sequence: 1 }, { id: "broken" }] });
    const result = await setup().call("list");
    expect(graph.mock.calls.map(([url]) => url)).toEqual([endpoint, next]);
    expect(result.rules.map((r: any) => r.id)).toEqual(["earlier", rule.id, "broken"]);
    expect(result.truncated).toBe(false);
    expect(result.rules[1].summary).toBe("Disabled. Checks subject text. Actions include mark as read.");
    expect(result.rules[2].warning).toMatch(/malformed/);
  });

  it("rejects cycles, malformed pages and duplicate IDs instead of returning partial success", async () => {
    const page = { value: [], "@odata.nextLink": endpoint + "?$skip=1" };
    for (const second of [page, {}, { value: [rule] }, { value: [], "@odata.nextLink": null }]) {
      reply({ ...page, value: [rule] });
      reply(second);
      expect(await setup().call("list")).toHaveProperty("error");
    }
  });

  it("stops after 50 pages even when every continuation is unique", async () => {
    for (let i = 1; i <= 50; i++) reply({ value: [], "@odata.nextLink": endpoint + "?$skip=" + i });
    expect((await setup().call("list")).error).toMatch(/50 pages/);
    expect(graph).toHaveBeenCalledTimes(50);
  });

  it("serializes the local read and write and releases the account on failure", async () => {
    const { call } = setup();
    reply(rule);
    reply({ error: "conflict" }, 409);
    const pending = call("enable", target);
    expect((await call("disable", target)).error).toMatch(/in progress/);
    expect((await pending).error).toMatch(/409/);
    reply(rule);
    reply(rule);
    expect(await call("disable", target)).toMatchObject(rule);
  });

  it("creates disabled, then only sends supplied fields, with exact scopes", async () => {
    const { call } = setup();
    reply(rule, 201);
    expect(await call("create", create)).toMatchObject(rule);
    const changes = { sequence: 3, exceptions: { hasAttachments: true }, actions: { assignCategories: ["read"] } };
    reply(rule);
    reply({ ...rule, ...changes });
    expect(await call("update", { ...target, ...changes })).toMatchObject(changes);
    reply(rule);
    reply({ ...rule, isEnabled: true });
    expect(await call("enable", target)).toMatchObject({ isEnabled: true });
    expect(graph.mock.calls.map(([, init]) => [init!.method, JSON.parse(String(init!.body ?? "null"))]))
      .toEqual([["POST", { ...create, isEnabled: false }], ["GET", null], ["PATCH", changes],
        ["GET", null], ["PATCH", { isEnabled: true }]]);
    expect(vi.mocked(handlers.getGraphAccessToken).mock.calls.map(([, scopes]) => scopes.join()))
      .toEqual(["MailboxSettings.ReadWrite", "MailboxSettings.Read", "MailboxSettings.ReadWrite",
        "MailboxSettings.Read", "MailboxSettings.ReadWrite"]);
  });

  it("rejects unsupported payloads and injected paths before requesting tokens", async () => {
    const { call } = setup();
    for (const args of [{ ...create, isEnabled: true }, { ...create, id: "target" },
      { ...create, actions: { markAsRead: true, ForwardTo: [] } }, { ...create, actions: {} },
      { ...create, sequence: 0 }, { ...create, conditions: { subjectContains: [" "] } },
      { ...create, conditions: { hasAttachments: false } }, { ...create, exceptions: { invalid: true } },
      { ...create, actions: JSON.parse('{"markAsRead":true,"__proto__":{"delete":true}}') }]) {
      expect(await call("create", args)).toHaveProperty("error");
    }
    for (const rule_id of ["", "../messages", "%2F", "id?$select=id", "id#test", "id\n"]) {
      expect(await call("get", { rule_id })).toHaveProperty("error");
    }
    expect(await call("update", target)).toHaveProperty("error");
    expect(handlers.getGraphAccessToken).not.toHaveBeenCalled();
  });

  it.each(["forwardTo", "forwardAsAttachmentTo", "redirectTo", "permanentDelete"])(
    "blocks new and existing %s even if a PATCH appears to remove it", async key => {
      const { call } = setup();
      const actions = { [key]: key === "permanentDelete" ? true : [{ emailAddress: { address: "x@example.org" } }] };
      expect(await call("create", { ...create, actions })).toHaveProperty("error");
      for (const op of ["enable", "update"]) {
        reply({ ...rule, actions });
        const result = await call(op, op === "update" ? { ...target, actions: rule.actions } : target);
        expect(result.error).toMatch(/forwarding/);
      }
      expect(graph.mock.calls.map(([, init]) => init!.method)).toEqual(["GET", "GET"]);
    });

  it("rejects read-only, mismatched, broken and unknown rules, with disable as the safe exception", async () => {
    const { call } = setup();
    for (const invalid of [{ isReadOnly: true }, { id: "other" }, { hasError: true }, { actions: null },
      { actions: { redirectTo: "hidden" } }, { actions: { newAction: true } }, { isReadOnly: undefined }]) {
      reply({ ...rule, ...invalid });
      expect(await call("enable", target)).toHaveProperty("error");
    }
    reply({ ...rule, isReadOnly: true });
    expect(await call("disable", target)).toHaveProperty("error");
    reply({ ...rule, hasError: true, isEnabled: true, actions: { unknown: true } });
    reply(rule);
    expect(await call("disable", target)).toMatchObject({ isEnabled: false });
    expect(graph.mock.calls.filter(([, init]) => init!.method !== "GET").map(([, init]) => init!.body))
      .toEqual(['{"isEnabled":false}']);
  });

  it("does not echo auth, Graph or parse errors or retry a write", async () => {
    const { call } = setup();
    vi.mocked(handlers.getGraphAccessToken).mockRejectedValueOnce(new Error("private"));
    expect((await call("list")).error).not.toContain("private");
    reply({ error: "private" }, 403);
    expect((await call("create", create)).error).toContain("403");
    graph.mockResolvedValueOnce(new Response("private"));
    expect((await call("get", target)).error).not.toContain("private");
    expect(graph).toHaveBeenCalledTimes(2);
  });
});

describe("owner confirmation", () => {
  it("requires a separate owner key and a matching signature for a single deletion", async () => {
    reply(rule);
    const unconfigured = setup({ ...config, inboxRuleAccess: { agent: "main", senderGroup: "owner" } });
    expect((await unconfigured.call("delete", target)).error).toMatch(/approval key/);
    const { call } = setup();
    reply(rule);
    const preview = await call("delete", target);
    const confirmation = approve(preview);
    expect(JSON.parse(preview.approvalJson).effect).toMatchObject({
      operation: "delete", before: rule, after: null, risks: ["delete rule"],
    });
    reply(rule);
    expect((await call("delete", { ...target, confirmation: {
      ...confirmation, signature: Buffer.alloc(64).toString("base64"),
    } })).error).toMatch(/signature/);
    reply({ ...rule, displayName: "Changed" });
    expect((await call("delete", { ...target, confirmation })).error).toMatch(/mismatched/);
    reply({ ...rule, id: "other" });
    expect((await call("delete", { rule_id: "other", confirmation })).error).toMatch(/mismatched/);
    reply(rule);
    reply(null, 204);
    expect(await call("delete", { ...target, confirmation })).toEqual({ success: true });
    reply(rule);
    expect((await call("delete", { ...target, confirmation })).error).toMatch(/used/);
    expect(graph.mock.calls.filter(([, init]) => init!.method === "DELETE")).toHaveLength(1);
  });

  it("binds a disabled create to the exact sender, account and effect", async () => {
    const { call } = setup();
    const all = { ...create, conditions: {}, actions: { delete: true } };
    const missing = await call("create", { ...create, conditions: { hasAttachments: undefined } });
    expect(JSON.parse(missing.approvalJson).effect.risks).toEqual(["all messages"]);
    const preview = await call("create", all);
    expect(JSON.parse(preview.approvalJson).effect.risks).toEqual(["all messages", "move to Deleted Items"]);
    const args = { ...all, confirmation: approve(preview) };
    expect(await call("create", { ...args, sequence: 5 })).toHaveProperty("error");
    expect(await call("create", args, { ...context, requesterSenderId: "different" })).toHaveProperty("error");
    expect(await setup({ ...config, tokenBrokerSecret: "changed" }).call("create", args)).toHaveProperty("error");
    expect(graph).not.toHaveBeenCalled();
    reply({ ...rule, ...all }, 201);
    expect(await call("create", args)).toMatchObject({ ...all, isEnabled: false });
    expect(JSON.parse(String(graph.mock.calls[0][1]?.body))).toEqual({ ...all, isEnabled: false });
  });

  it("recognizes inherited actions, opaque folder IDs, empty predicates and expired approvals", async () => {
    vi.useFakeTimers();
    const { call } = setup();
    for (const danger of [{ actions: { delete: true } }, { actions: { moveToFolder: "AQabc=" } },
      { conditions: { hasAttachments: false, senderContains: [] } }, { conditions: undefined }]) {
      reply({ ...rule, ...danger });
      expect(await call("enable", target)).toHaveProperty("approvalJson");
    }
    reply(rule);
    const args = { ...target, conditions: {} };
    const confirmation = approve(await call("update", args));
    vi.advanceTimersByTime(301_000);
    reply(rule);
    expect((await call("update", { ...args, confirmation })).error).toMatch(/Expired/);
    expect(graph.mock.calls.every(([, init]) => init!.method === "GET")).toBe(true);
  });
});
