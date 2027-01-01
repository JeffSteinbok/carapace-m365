import { fixture, bindTestCaller } from "./account-fixture.js";
import { afterEach, beforeEach, expect, it, vi } from "vitest";
import { run } from "carapace-plugin-sdk/cli";
import type { PluginTool } from "carapace-plugin-sdk";
import { createEntry, createCliEntry } from "../src/plugin.js";
import { GRAPH_BASE } from "../src/graph-url.js";
import { mockHttpsSeq, type MockResponse } from "./mock-https.js";

const argv = process.argv;
let index = 0;
function profile(features: string[], optionalTools: string[]) {
  return {
    features, optionalTools,
    tokenBrokerUrl: "https://broker.example.invalid/token/account-" + ++index,
    tokenBrokerSecret: "mock-broker-secret-" + index,
  };
}

function registered(config: object) {
  const tools: Record<string, PluginTool & ((host: { agentId: string }) => PluginTool | null)> = {};
  createEntry().register({
    pluginConfig: "accounts" in config ? { ...config } : fixture({ ...config }, ["test", "guest"]),
    registerTool(tool, options) { tools[options!.name!] = bindTestCaller(tool) as typeof tools[string]; },
  });
  return tools;
}

async function cli(account: ReturnType<typeof profile>, ...args: string[]) {
  vi.stubEnv("M365_TOKEN_BROKER_URL", account.tokenBrokerUrl);
  vi.stubEnv("M365_TOKEN_BROKER_SECRET", account.tokenBrokerSecret);
  vi.stubEnv("M365_FEATURES", account.features.join(","));
  vi.stubEnv("M365_OPTIONAL_TOOLS", account.optionalTools.join(","));
  const out = vi.spyOn(console, "log").mockImplementation(() => {});
  const error = vi.spyOn(console, "error").mockImplementation(() => {});
  vi.spyOn(process, "exit").mockImplementation(() => { throw new Error(String(error.mock.calls[0]?.[0])); });
  process.argv = ["node", "m365", ...args, "--json"];
  await run(createCliEntry(), { binName: "m365", envPrefix: "M365" });
  return JSON.parse(out.mock.lastCall![0]);
}

beforeEach(() => {
  for (const key of ["FEATURES", "OPTIONAL_TOOLS", "TOKEN_BROKER_URL", "TOKEN_BROKER_SECRET"]) vi.stubEnv("M365_" + key, "");
});
afterEach(() => {
  vi.restoreAllMocks();
  vi.unstubAllEnvs();
  process.argv = argv;
});

const json = (data: object, status = 200): MockResponse => [JSON.stringify(data), status];
const page = (value: object[], next?: string) => json({ value, "@odata.nextLink": next });
const grant = (scope: string) => json({ access_token: "mock-access", scope, expires_in: 3600 });
const next = (path: string) => GRAPH_BASE + path + "?%24skiptoken=Ab%2Bcd%3D";
const payload = (wire: ReturnType<typeof mockHttpsSeq>, i: number) =>
  JSON.parse(wire.mock.results[i].value.write.mock.calls[0][0]);
const review = "m365_mail_review_draft";
const edit = "m365_mail_edit_draft";
const send = "m365_mail_send_draft";
const link = "m365_tasks_create_from_mail";
const search = "m365_contacts_search";
const follow = "m365_mail_follow_up";
const thread = "m365_mail_thread";
const checklist = "m365_tasks_checklist_";
const draftProfile = () => profile(["Mail.ReadWrite", "Mail.Send"], [review, edit, send]);

it("requires each opt-in and all features on one account at registration, factory and call", async () => {
  const wire = mockHttpsSeq();
  const a = { ...profile(["Mail.Read", "Tasks.Read"], [link, send, review]), agents: { "a": ["*"] } };
  const b = { ...profile(["Mail.Send", "Tasks.ReadWrite"], [link, send]), agents: { "b": ["*"] } };
  const tools = registered({ accounts: { a, b } });
  expect(tools[send]).toBeUndefined();
  expect(tools[link]).toBeUndefined();
  expect(tools[edit]).toBeUndefined();
  expect(tools[thread]).toBeUndefined();
  expect(tools[review]({ agentId: "b" })).toBeNull();
  const bound = tools[review]({ agentId: "a" })!;
  for (const extra of ["account", "from", "sender", "agentId", "optionalTools", "tokenBrokerSecret"]) {
    expect((await bound.execute("id", { draft_id: "draft", [extra]: "b" })).details).toHaveProperty("error");
  }
  a.optionalTools = [];
  expect((await bound.execute("id", { draft_id: "draft" })).details).toHaveProperty("error");
  expect(wire).not.toHaveBeenCalled();
});

it("denies invalid dates, target IDs, missing confirmation and CLI command fallbacks before authentication", async () => {
  const wire = mockHttpsSeq();
  const remove = checklist + "delete";
  const tools = registered(profile(["Mail.ReadWrite", "Mail.Send", "Tasks.ReadWrite"], [follow, thread, send, remove]));
  for (const [tool, args] of [
    [follow, { message_id: "msg", due: "2027-02-29" }],
    [follow, { message_id: "msg", due: "2027-03-01", start: "2027-03-02" }],
    [follow, { message_id: "..", due: "2027-02-10" }],
    [thread, { conversation_id: "c", message_id: "m" }],
    [thread, { conversation_id: "c", limit: 0 }],
    [send, { draft_id: "a", review_id: "a".repeat(64), confirm_draft_id: "b" }],
    [send, { draft_id: "a", review_id: "a".repeat(64) }],
    [remove, { task_list: "Tasks", task_id: "t", item_id: "a", confirm_item_id: "b" }],
  ] as const) expect((await tools[tool].execute("id", args)).details).toHaveProperty("error");
  await expect(cli(profile(["Contacts.Read"], [search]), "m365-mail-send-draft", "m")).rejects.toThrow(/disabled/);
  expect(wire).not.toHaveBeenCalled();
});

it("searches only the assigned account's contacts across pages by name and email", async () => {
  const account = { ...profile(["Contacts.Read"], [search]), agents: { "agent": ["*"] } };
  const sibling = { ...profile(["Contacts.Read"], []), agents: { "sibling": ["*"] } };
  const tools = registered({ accounts: { Office: account, sibling } });
  expect(tools[search]({ agentId: "sibling" })).toBeNull();
  const continuation = next("/me/contacts");
  const wire = mockHttpsSeq(grant("Contacts.Read"), page([{ id: "1", displayName: "Other", emailAddresses: [] }], continuation),
    page([{ id: "2", displayName: "Pat", emailAddresses: [{ address: "sam@example.invalid" }], private: "unused" },
      { id: "3", displayName: "Sam", emailAddresses: [] }]));
  const data = (await tools[search]({ agentId: "agent" })!.execute("id", { query: "SAM", limit: 1 })).details;
  expect(data).toEqual({
    account: { alias: "Office", access: "Contacts.Read" }, count: 1, truncated: true,
    contacts: [{ id: "2", name: "Pat", emails: ["sam@example.invalid"] }],
  });
  expect(wire.mock.calls[0][0]).toBe(account.tokenBrokerUrl);
  expect(wire.mock.calls[0][1].headers.Authorization).toBe("Bearer " + account.tokenBrokerSecret);
  expect(payload(wire, 0)).toEqual({ scopes: ["Contacts.Read"] });
  expect(wire.mock.calls[2][0]).toBe(continuation);
});

it("runs contact search via the SDK CLI and rejects a cross-resource page", async () => {
  const wire = mockHttpsSeq(grant("Contacts.Read"), page([], next("/me/messages")));
  const data = await cli(profile(["Contacts.Read"], [search]), "m365-contacts-search", "sam", "3");
  expect(data.error).toMatch(/continuation/);
  expect(wire).toHaveBeenCalledTimes(2);
});

it("orders an entire conversation across folders and offsets before limiting, with escaped OData", async () => {
  const conversationId = "a'b/=+";
  const msg = (id: string, parentFolderId: string, sentDateTime: string) => ({ id, parentFolderId, sentDateTime, conversationId });
  const wire = mockHttpsSeq(grant("Mail.Read"), json({ id: "a/b=", conversationId }),
    page([msg("latest", "sent", "2027-11-07T01:00:00-08:00")], next("/me/messages")),
    page([msg("second", "archive", "2027-11-07T01:45:00-07:00"), msg("first", "inbox", "2027-11-07T08:30:00Z")]));
  const data = await cli(profile(["Mail.ReadWrite"], [thread]), "m365-mail-thread", "--message-id", "a/b=", "--limit", "2");
  expect(data).toMatchObject({ count: 2, truncated: true, conversation_id: conversationId,
    messages: [{ id: "first", folder_id: "inbox" }, { id: "second", folder_id: "archive" }] });
  expect(payload(wire, 0)).toEqual({ scopes: ["Mail.Read"] });
  expect(wire.mock.calls[1][0]).toContain("/me/messages/a%2Fb%3D?");
  const url = new URL(String(wire.mock.calls[2][0]));
  expect(url.pathname).toBe("/v1.0/me/messages");
  expect(url.searchParams.get("$filter")).toBe("conversationId eq 'a''b/=+'");
  expect(wire.mock.calls[3][0]).toBe(next("/me/messages"));
});

it("sends both Pacific flag dates without replay or error-body disclosure", async () => {
  const wire = mockHttpsSeq(grant("Mail.ReadWrite"), json({ error: { message: "private" } }, 503));
  const data = await cli(profile(["Mail.ReadWrite"], [follow]), "m365-mail-follow-up", "m", "2027-03-15", "2027-03-14");
  expect(data.error).toContain("HTTP 503");
  expect(data.error).not.toContain("private");
  expect(wire).toHaveBeenCalledTimes(2);
  expect(wire.mock.calls[1][1].method).toBe("PATCH");
  expect(payload(wire, 1)).toEqual({ flag: { flagStatus: "flagged",
    startDateTime: { dateTime: "2027-03-14T00:00:00", timeZone: "Pacific Standard Time" },
    dueDateTime: { dateTime: "2027-03-15T00:00:00", timeZone: "Pacific Standard Time" },
  } });
});

const lists = page([{ id: "L/=", displayName: "Work" }]);
const taskPath = GRAPH_BASE + "/me/todo/lists/L%2F%3D/tasks";
const task = { task_list: "Work", task_id: "T/=" };

it("creates one linked task from the same account without copying mail content", async () => {
  const webLink = "https://outlook.office.com/mail/deeplink/read/A%2FB";
  const wire = mockHttpsSeq(grant("Mail.Read Tasks.ReadWrite"), page([], next("/me/todo/lists")), lists,
    json({ id: "A/B", webLink, subject: "private" }), json({ id: "new", title: "Review" }, 201));
  const data = await cli(profile(["Tasks.ReadWrite", "Mail.Read"], [link]), "m365-tasks-create-from-mail", "A/B", "Work", "Review");
  expect(data.task.id).toBe("new");
  expect(payload(wire, 0)).toEqual({ scopes: ["Mail.Read", "Tasks.ReadWrite"] });
  expect(wire.mock.calls[3][0]).toContain("/me/messages/A%2FB?");
  expect(wire.mock.calls[4][0]).toBe(taskPath);
  expect(payload(wire, 4)).toEqual({ title: "Review", linkedResources: [{
    webUrl: webLink, displayName: "Open message", applicationName: "Outlook", externalId: "A/B",
  }] });
});

it("denies a partial grant before Graph on a multi-scope write", async () => {
  const wire = mockHttpsSeq(grant("Tasks.ReadWrite"));
  const tools = registered(profile(["Tasks.ReadWrite", "Mail.Read"], [link]));
  expect((await tools[link].execute("id", { message_id: "m", task_list: "Work", title: "Review" })).details)
    .toMatchObject({ error: expect.stringMatching(/incomplete scopes/) });
  expect(wire).toHaveBeenCalledOnce();
});

const item = { id: "i/=", displayName: "Call", isChecked: true };
it("paginates scoped To Do checklist keys and rejects switching tasks", async () => {
  const path = "/me/todo/lists(%27L%2F=%27)/tasks(%27T%2F=%27)/checklistItems";
  const wire = mockHttpsSeq(grant("Tasks.Read"), lists, page([], next(path)), page([item]),
    lists, page([], next(path.replace("T%2F", "X%2F"))));
  const tool = registered(profile(["Tasks.Read"], [checklist + "list"]))[checklist + "list"];
  expect((await tool.execute("id", task)).details).toMatchObject({ truncated: false, items: [{ item_id: item.id, checked: true }] });
  expect((await tool.execute("id", task)).details).toMatchObject({ error: expect.stringMatching(/continuation/) });
  expect(wire).toHaveBeenCalledTimes(6);
});

it("adds, unchecks and deletes one item using separate opt-ins and encoded URLs", async () => {
  const account = profile(["Tasks.ReadWrite"], ["create", "update", "delete"].map(action => checklist + action));
  const wire = mockHttpsSeq(grant("Tasks.ReadWrite"), lists, json(item, 201), lists, json({ ...item, isChecked: false }), lists, ["", 204]);
  const tools = registered(account);
  expect(tools[checklist + "list"]).toBeUndefined();
  expect((await tools[checklist + "create"].execute("id", { ...task, name: "Call" })).details).toMatchObject({ ok: true });
  expect(await cli(account, "m365-tasks-checklist-update", "Work", task.task_id, item.id, "--checked=false"))
    .toMatchObject({ item: { checked: false } });
  expect((await tools[checklist + "delete"].execute("id", { ...task, item_id: item.id, confirm_item_id: item.id })).details)
    .toMatchObject({ ok: true });
  expect(payload(wire, 0)).toEqual({ scopes: ["Tasks.ReadWrite"] });
  expect(payload(wire, 2)).toEqual({ displayName: "Call" });
  expect(payload(wire, 4)).toEqual({ isChecked: false });
  const path = taskPath + "/T%2F%3D/checklistItems";
  expect([2, 4, 6].map(i => [wire.mock.calls[i][1].method, wire.mock.calls[i][0]])).toEqual([
    ["POST", path], ["PATCH", path + "/i%2F%3D"], ["DELETE", path + "/i%2F%3D"],
  ]);
});

const recipient = (address: string) => ({ emailAddress: { address } });
const draft = {
  id: "d/=", isDraft: true, changeKey: "first", "@odata.etag": 'W/"first"',
  subject: "Review", body: { contentType: "html", content:
    '<html><body><p title="2 > 1">Thursday</p><b>Sam</b><blockquote>Earlier</blockquote></body></html>' },
  hasAttachments: false, toRecipients: [recipient("to@example.invalid")],
  ccRecipients: [recipient("cc@example.invalid")], bccRecipients: [recipient("bcc@example.invalid")],
};
const attachment = { id: "att", name: "file", size: 99, isInline: true };
const attachmentPage = next("/me/messages(%27d%2F=%27)/attachments");
const draftId = { draft_id: draft.id };
const confirm = (review_id: string) => ({ ...draftId, review_id, confirm_draft_id: draft.id });
const snapshot = [grant("Mail.Read"), page([]), json(draft)];

it("edits the reviewed source once with If-Match, preserving signature and quoted HTML", async () => {
  const tools = registered({ ...draftProfile(), mailSignature: { text: "Should never be appended" } });
  const wire = mockHttpsSeq(...snapshot, grant("Mail.ReadWrite"), page([]), json(draft),
    json({ id: draft.id, changeKey: "second", isDraft: true }));
  const { review_id } = (await tools[review].execute("id", draftId)).details as { review_id: string };
  const result = await tools[edit].execute("id", { ...draftId, review_id, find_text: "Thursday", replacement: "A & <B>" });
  expect(result.details).toMatchObject({ ok: true, is_draft: true, revision: "second" });
  expect(wire).toHaveBeenCalledTimes(7);
  expect(payload(wire, 3)).toEqual({ scopes: ["Mail.ReadWrite"] });
  expect(wire.mock.calls[6][1]).toMatchObject({ method: "PATCH", headers: { "If-Match": draft["@odata.etag"] } });
  expect(payload(wire, 6)).toEqual({ body: {
    contentType: "html", content: draft.body.content.replace("Thursday", "A &amp; &lt;B&gt;"),
  } });
});

it("rejects stale edits and ambiguous or non-body replacements without a PATCH", async () => {
  const account = draftProfile();
  const tools = registered(account);
  const wire = mockHttpsSeq(...snapshot, grant("Mail.ReadWrite"), page([]), json({ ...draft, changeKey: "second" }),
    page([]), json(draft), page([]), json(draft), page([]), json(draft));
  const { review_id } = await cli(account, "m365-mail-review-draft", draft.id);
  for (const find_text of ["Thursday", "2 > 1", "Earlier", "a"]) {
    expect((await tools[edit].execute("id", { ...draftId, review_id, find_text, replacement: "Friday" })).details).toHaveProperty("error");
  }
  expect(wire).toHaveBeenCalledTimes(12);
  expect(wire.mock.calls.some(([, opts]) => opts.method === "PATCH")).toBe(false);
});

it("edits literal text via CLI and never retries a rejected revision", async () => {
  const account = draftProfile();
  const plain = json({ ...draft, body: { contentType: "text", content: "Hello\n\nSam\n\n> Earlier" } });
  const wire = mockHttpsSeq(grant("Mail.Read"), page([]), plain, grant("Mail.ReadWrite"), page([]), plain,
    json({ error: { message: "private" } }, 412));
  const { review_id } = await cli(account, "m365-mail-review-draft", draft.id);
  const result = await cli(account, "m365-mail-edit-draft", draft.id, review_id, "--find-text", "Hello", "--replacement", "Hello $&");
  expect(result.error).toMatch(/412/);
  expect(payload(wire, 6)).toEqual({ body: { contentType: "text", content: "Hello $&\n\nSam\n\n> Earlier" } });
  expect(wire).toHaveBeenCalledTimes(7);
});

it.each([
  { changeKey: "new" }, { "@odata.etag": 'W/"another"' }, { id: "other" }, { isDraft: false },
  { body: { ...draft.body, content: "Different" } }, { subject: "different" },
  { toRecipients: [recipient("new@example.invalid")] }, { ccRecipients: [] },
  { bccRecipients: [] }, { bccRecipients: undefined }, { bccRecipients: [{}] }, { hasAttachments: true },
])("refuses a changed or malformed draft before submitting (%j)", async changed => {
  const tools = registered(draftProfile());
  const wire = mockHttpsSeq(...snapshot, grant("Mail.Read Mail.Send"), page([]), json({ ...draft, ...changed }));
  const { review_id } = (await tools[review].execute("id", draftId)).details as { review_id: string };
  expect((await tools[send].execute("id", confirm(review_id))).details).toHaveProperty("error");
  expect(wire).toHaveBeenCalledTimes(6);
  expect(wire.mock.calls.slice(4).map(([, opts]) => opts.method)).toEqual(["GET", "GET"]);
});

it.each([true, false])("blocks inline attachments on later pages even if previously reviewed (%s)", async present => {
  const tools = registered(draftProfile());
  const wire = mockHttpsSeq(grant("Mail.Read"), page(present ? [attachment] : []), json(draft),
    grant("Mail.Read Mail.Send"), page([], attachmentPage), page([attachment]), json(draft));
  const { review_id } = (await tools[review].execute("id", draftId)).details as { review_id: string };
  expect((await tools[send].execute("id", confirm(review_id))).details).toHaveProperty("error");
  expect(wire.mock.calls[5][0]).toBe(attachmentPage);
  expect(wire).toHaveBeenCalledTimes(7);
});

it("fails closed on an incomplete attachment listing and on a missing send grant", async () => {
  const tools = registered(draftProfile());
  const wire = mockHttpsSeq(...snapshot, grant("Mail.Read"), grant("Mail.Read Mail.Send"),
    page([], attachmentPage), page([], attachmentPage));
  const { review_id } = (await tools[review].execute("id", draftId)).details as { review_id: string };
  expect((await tools[send].execute("id", confirm(review_id))).details)
    .toMatchObject({ error: expect.stringMatching(/incomplete scopes/) });
  expect(wire).toHaveBeenCalledTimes(4);
  expect((await tools[send].execute("id", confirm(review_id))).details)
    .toMatchObject({ error: expect.stringMatching(/pagination/) });
  expect(wire).toHaveBeenCalledTimes(7);
});

it("refuses even a matching review of a draft with no recipients", async () => {
  const tools = registered(draftProfile());
  const empty = json({ ...draft, toRecipients: [], ccRecipients: [], bccRecipients: [] });
  const wire = mockHttpsSeq(grant("Mail.Read"), page([]), empty, grant("Mail.Read Mail.Send"), page([]), empty);
  const { review_id } = (await tools[review].execute("id", draftId)).details as { review_id: string };
  expect((await tools[send].execute("id", confirm(review_id))).details)
    .toMatchObject({ error: expect.stringMatching(/no recipients/) });
  expect(wire).toHaveBeenCalledTimes(6);
});

it("binds a review to one account even with identical draft IDs and content", async () => {
  const a = { ...draftProfile(), agents: { "a": ["*"] } };
  const b = { ...draftProfile(), agents: { "b": ["*"] } };
  const tools = registered({ accounts: { a, b } });
  const wire = mockHttpsSeq(...snapshot, grant("Mail.Read Mail.Send"), page([]), json(draft));
  const { review_id } = (await tools[review]({ agentId: "a" })!.execute("id", draftId)).details as { review_id: string };
  const result = await tools[send]({ agentId: "b" })!.execute("id", confirm(review_id));
  expect(result.details).toMatchObject({ error: expect.stringMatching(/account changed/) });
  expect(wire.mock.calls[0][0]).toBe(a.tokenBrokerUrl);
  expect(wire.mock.calls[3][0]).toBe(b.tokenBrokerUrl);
  expect(wire).toHaveBeenCalledTimes(6);
});

it.each([202, 503, 200])("submits one bodyless draft send and handles HTTP %s without replay", async status => {
  const account = draftProfile();
  const wire = mockHttpsSeq(...snapshot, grant("Mail.Read Mail.Send"), page([]), json(draft), ["", status], page([]), json(draft));
  const data = await cli(account, "m365-mail-review-draft", draft.id);
  expect(data).toMatchObject({ revision: "first", to: ["to@example.invalid"], cc: ["cc@example.invalid"], bcc: ["bcc@example.invalid"] });
  const result = await cli(account, "m365-mail-send-draft", draft.id, data.review_id, "--confirm-draft-id", draft.id);
  if (status === 202) expect(result).toMatchObject({ ok: true, accepted: true, delivery: "pending" });
  else expect(result).toHaveProperty("error");
  expect(payload(wire, 3)).toEqual({ scopes: ["Mail.Read", "Mail.Send"] });
  expect(wire.mock.calls[6][0]).toBe(GRAPH_BASE + "/me/messages/d%2F%3D/send");
  expect(wire.mock.calls[6][1]).toMatchObject({ method: "POST", headers: { "If-Match": 'W/"first"', "Content-Length": "0" } });
  expect(wire.mock.results[6].value.write).not.toHaveBeenCalled();
  expect(wire).toHaveBeenCalledTimes(7);
  expect((await registered(account)[send].execute("id", confirm(data.review_id))).details)
    .toMatchObject({ error: expect.stringMatching(/already attempted/) });
  expect(wire).toHaveBeenCalledTimes(9);
});

const check = "m365_mail_check_reply";
const sent = {
  id: "m/=", conversationId: "c'1", isDraft: false, from: recipient("me@example.org"),
  toRecipients: [recipient("Other@example.org")], ccRecipients: [], bccRecipients: [],
  sentDateTime: "2027-01-01T16:00:00Z", internetMessageId: "<original@example.org>",
  flag: { flagStatus: "flagged", dueDateTime: { dateTime: "2027-01-02T00:00:00", timeZone: "Pacific Standard Time" } },
};
const reply = {
  id: "r", conversationId: sent.conversationId, isDraft: false, from: recipient("other@example.org"),
  sentDateTime: "2027-01-01T09:00:00-08:00",
  internetMessageHeaders: [{ name: "In-Reply-To", value: sent.internetMessageId }],
};

it("checks a dated sent message at reminder time across pages without sending or exposing the thread", async () => {
  const wire = mockHttpsSeq(grant("Mail.Read"), json(sent), page([sent, { ...reply, id: "draft", isDraft: true }], next("/me/messages")),
    page([{ ...reply, body: "private" }]));
  const result = await cli(profile(["Mail.Read"], [check]), "m365-mail-check-reply", sent.id);
  expect(result).toEqual({ message_id: sent.id, reply_status: "replied", due: sent.flag.dueDateTime });
  expect(payload(wire, 0)).toEqual({ scopes: ["Mail.Read"] });
  expect(wire.mock.calls[1][0]).toContain("/me/mailFolders/sentitems/messages/m%2F%3D?");
  expect(new URL(String(wire.mock.calls[2][0])).searchParams.get("$filter")).toBe("conversationId eq 'c''1'");
  expect(wire.mock.calls.slice(1).map(([, opts]) => opts.method)).toEqual(["GET", "GET", "GET"]);
});

it.each([
  [page([sent, { ...reply, isDraft: true }, { ...reply, from: sent.from }]), "no_reply"],
  [page([sent, { ...reply, internetMessageHeaders: [{ name: "References", value: "<different@example.org>" }] }]), "no_reply"],
  [page([sent, { ...reply, internetMessageHeaders: [] }]), "unknown"],
  [page([sent, { ...reply, conversationId: "other" }]), "unknown"],
  [page([sent, { ...reply, from: undefined }]), "unknown"],
  [page([]), "unknown"],
  [page([sent], next("/me/contacts")), "unknown"],
  [page([sent, ...Array.from({ length: 1000 }, (_, i) => ({ ...reply, id: String(i) }))]), "unknown"],
  [json({ error: "private" }, 403), "unknown"],
] as const)("declares no reply only on complete evidence (case %#)", async (response, status) => {
  const wire = mockHttpsSeq(grant("Mail.Read"), json(sent), response);
  const tool = registered(profile(["Mail.ReadWrite"], [check]))[check];
  const result = (await tool.execute("id", { message_id: sent.id })).details;
  expect(result).toMatchObject({ reply_status: status });
  expect(JSON.stringify(result)).not.toContain("private");
  expect(wire).toHaveBeenCalledTimes(3);
});

it("keeps phone access separate from contact search and ignores phone fields on the original tool", async () => {
  const phone = "m365_contacts_lookup_phone";
  const account = profile(["Contacts.Read"], [search]);
  const tools = registered(account);
  const row = { id: "1", displayName: "Pat", emailAddresses: [], mobilePhone: "555-0110", homePhones: ["555-0100"] };
  const wire = mockHttpsSeq(grant("Contacts.Read"), page([row]), page([], next("/me/contacts")), page([row]));
  expect(tools[phone]).toBeUndefined();
  expect(JSON.stringify(await tools[search].execute("id", { query: "Pat" }))).not.toContain("555");
  expect(wire.mock.calls[1][0]).not.toContain("Phone");
  const result = await registered({ ...account, optionalTools: [phone] })[phone].execute("id", { query: "5550100" });
  expect(result.details).toMatchObject({ contacts: [{ phones: ["555-0110", "555-0100"] }] });
  expect(wire).toHaveBeenCalledTimes(4);
});
