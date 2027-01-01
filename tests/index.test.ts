import { fixture, bindTestCaller } from "./account-fixture.js";
import { describe, it, expect, vi, afterEach, beforeEach } from "vitest";
import { issueReference } from "../src/local-file.js";
import { mockHttpsSeq, type MockResponse } from "./mock-https.js";
import { mkdirSync, mkdtempSync, readFileSync, rmSync, statSync, writeFileSync } from "node:fs";
import { dirname, resolve } from "node:path";

const scratch = resolve("tests", ".test-state");
let directTokenStatePath = "";

afterEach(() => {
  vi.restoreAllMocks();
  rmSync(scratch, { recursive: true, force: true });
});

interface ToolDef { (ctx: { workspaceDir: string; agentId?: string }): ToolDef; name: string; parameters: { properties: Record<string, unknown> }; execute: (id: string, params: Record<string, unknown>) => Promise<unknown> }
function makeApi(pluginConfig: Record<string, unknown> = {}) {
  const tools: Record<string, ToolDef> = {};
  return { pluginConfig: fixture(pluginConfig), registerTool(t: unknown) { tools[(t as ToolDef).name] = bindTestCaller(t) as ToolDef; }, tools };
}
function resultText(r: unknown) { return JSON.parse((r as { content: Array<{ text: string }> }).content[0].text); }

// Re-import fresh module each time to avoid mock state bleed between tests.
async function loadPlugin(pluginConfig: Record<string, unknown> = {}) {
  const { createEntry } = await import("../src/index.js");
  const entry = createEntry();
  const api = makeApi(pluginConfig);
  entry.register(api);
  return { entry, api };
}

const TOKEN = JSON.stringify({ access_token: "test-token" });
const MESSAGES = JSON.stringify({
  value: [
    { id: "msg1", subject: "Hello", from: { emailAddress: { name: "Alice", address: "alice@test.com" } }, receivedDateTime: "2026-05-02T10:00:00Z", isRead: false, hasAttachments: false, bodyPreview: "Hi" },
    { id: "msg2", subject: "Re: Hello", from: { emailAddress: { name: "Bob", address: "bob@test.com" } }, receivedDateTime: "2026-05-02T09:00:00Z", isRead: true, hasAttachments: false, bodyPreview: "Thanks" },
  ],
});
const DEFAULT_CALENDAR = { name: "Calendar", id: "cal-1", isDefaultCalendar: true };
const CALENDARS = JSON.stringify({ value: [DEFAULT_CALENDAR, { name: "Your Family", id: "fam-1" }] });
const EVENTS = JSON.stringify({
  value: [{
    id: "evt1", subject: "Team Standup",
    start: { dateTime: "2026-05-03T17:00:00Z", timeZone: "UTC" },
    end: { dateTime: "2026-05-03T17:30:00Z", timeZone: "UTC" },
    location: { displayName: "Zoom" },
    organizer: { emailAddress: { name: "Organizer", address: "organizer@example.invalid" } },
    attendees: [], responseStatus: { response: "accepted" }, showAs: "busy",
    body: { contentType: "html", content: "<div>Agenda item</div>" },
  }],
});
const TASK_LISTS = JSON.stringify({
  value: [
    { id: "list-1", displayName: "Tasks", isDefault: true },
    { id: "list-2", displayName: "Work" },
  ],
});
const TASKS = JSON.stringify({
  value: [
    {
      id: "task-1",
      title: "Pay rent",
      status: "notStarted",
      importance: "normal",
      createdDateTime: "2026-05-02T08:00:00Z",
      lastModifiedDateTime: "2026-05-02T08:05:00Z",
      dueDateTime: { dateTime: "2026-05-03T00:00:00", timeZone: "America/Los_Angeles" },
      reminderDateTime: { dateTime: "2026-05-02T16:00:00", timeZone: "America/Los_Angeles" },
      body: { contentType: "text", content: "May rent" },
    },
  ],
});
const TASK_CREATED = JSON.stringify({
  id: "task-new",
  title: "Buy milk",
  status: "notStarted",
  importance: "high",
  createdDateTime: "2026-05-02T08:10:00Z",
  lastModifiedDateTime: "2026-05-02T08:10:00Z",
  dueDateTime: { dateTime: "2026-05-03T00:00:00", timeZone: "America/Los_Angeles" },
  body: { contentType: "text", content: "Whole milk" },
});

let testTokenSequence = 0;

beforeEach(() => {
  delete process.env.M365_CLIENT_ID;
  delete process.env.M365_CLIENT_SECRET;
  delete process.env.M365_REFRESH_TOKEN;
  delete process.env.M365_TENANT;
  delete process.env.M365_TOKEN_BROKER_URL;
  delete process.env.M365_TOKEN_BROKER_SECRET;
  delete process.env.M365_DIRECT_TOKEN_STATE_PATH;
  delete process.env.M365_FEATURES;
  process.env.M365_CLIENT_ID = "cid";
  process.env.M365_CLIENT_SECRET = "csec";
  process.env.M365_REFRESH_TOKEN = `rtoken-${testTokenSequence++}`;
  process.env.M365_TENANT = "consumers";
  directTokenStatePath = resolve(scratch, `direct-${testTokenSequence}.json`);
  process.env.M365_DIRECT_TOKEN_STATE_PATH = directTokenStatePath;
});

// ---------------------------------------------------------------------------
// Plugin registration
// ---------------------------------------------------------------------------

describe("plugin entry", () => {
  it("has correct id and name", async () => {
    const { entry } = await loadPlugin();
    expect(entry.id).toBe("m365");
    expect(entry.name).toBe("Microsoft 365");
  });

  it("keeps every possible tool in the manifest contract", async () => {
    const { entry } = await loadPlugin();
    expect(entry.contracts?.tools.sort()).toEqual([
      "m365_calendars_cancel",
      "m365_calendars_create_event",
      "m365_calendars_create_meeting",
      "m365_calendars_delete_event",
      "m365_calendars_edit",
      "m365_calendars_fetch",
      "m365_calendars_free_busy",
      "m365_calendars_instances",
      "m365_calendars_query_events",
      "m365_calendars_rsvp",
      "m365_calendars_update_event",
      "m365_contacts_lookup_phone",
      "m365_contacts_search",
      "m365_files_create_folder",
      "m365_files_delete",
      "m365_files_download",
      "m365_files_list",
      "m365_files_metadata",
      "m365_files_move",
      "m365_files_read",
      "m365_files_search",
      "m365_files_sharing",
      "m365_files_upload",
      "m365_files_versions",
      "m365_mail_check_reply",
      "m365_mail_delete",
      "m365_mail_edit_draft",
      "m365_mail_flag",
      "m365_mail_follow_up",
      "m365_mail_forward",
      "m365_mail_label",
      "m365_mail_list_inbox",
      "m365_mail_manage_folders",
      "m365_mail_mark",
      "m365_mail_move",
      "m365_mail_read",
      "m365_mail_reply",
      "m365_mail_review_draft",
      "m365_mail_save_attachments",
      "m365_mail_save_draft",
      "m365_mail_save_reply_all_draft",
      "m365_mail_save_reply_draft",
      "m365_mail_search",
      "m365_mail_search_store",
      "m365_mail_send",
      "m365_mail_send_draft",
      "m365_mail_thread",
      "m365_mailbox_categories_create",
      "m365_mailbox_categories_delete",
      "m365_mailbox_categories_list",
      "m365_mailbox_categories_update",
      "m365_mailbox_disable_auto_replies",
      "m365_mailbox_get_auto_replies",
      "m365_mailbox_rules_create",
      "m365_mailbox_rules_delete",
      "m365_mailbox_rules_disable",
      "m365_mailbox_rules_enable",
      "m365_mailbox_rules_get",
      "m365_mailbox_rules_list",
      "m365_mailbox_rules_update",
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
      "m365_tasks_complete",
      "m365_tasks_create",
      "m365_tasks_create_from_mail",
      "m365_tasks_delete",
      "m365_tasks_list",
      "m365_tasks_list_task_lists",
      "m365_tasks_update",
    ]);
  });

  it("registers configured Outlook features while hiding OneDrive tools", async () => {
    const { api } = await loadPlugin();
    expect(Object.keys(api.tools).sort()).toEqual([
      "m365_calendars_create_event",
      "m365_calendars_create_meeting",
      "m365_calendars_delete_event",
      "m365_calendars_fetch",
      "m365_calendars_query_events",
      "m365_calendars_update_event",
      "m365_mail_delete",
      "m365_mail_flag",
      "m365_mail_forward",
      "m365_mail_label",
      "m365_mail_list_inbox",
      "m365_mail_manage_folders",
      "m365_mail_mark",
      "m365_mail_move",
      "m365_mail_read",
      "m365_mail_reply",
      "m365_mail_save_attachments",
      "m365_mail_save_draft",
      "m365_mail_save_reply_all_draft",
      "m365_mail_save_reply_draft",
      "m365_mail_search",
      "m365_mail_send",
      "m365_tasks_complete",
      "m365_tasks_create",
      "m365_tasks_delete",
      "m365_tasks_list",
      "m365_tasks_list_task_lists",
      "m365_tasks_update",
    ]);
  });

  it("registers only read tools for a read-only feature", async () => {
    const { api } = await loadPlugin({ features: ["Files.Read"] });
    expect(Object.keys(api.tools).sort()).toEqual([
      "m365_files_download",
      "m365_files_list",
      "m365_files_metadata",
      "m365_files_read",
      "m365_files_search",
    ]);
  });

  it("registers read and write tools when a write feature is selected", async () => {
    const { api } = await loadPlugin({ features: ["Files.ReadWrite"] });
    expect(Object.keys(api.tools).sort()).toEqual([
      "m365_files_create_folder",
      "m365_files_delete",
      "m365_files_download",
      "m365_files_list",
      "m365_files_metadata",
      "m365_files_move",
      "m365_files_read",
      "m365_files_search",
      "m365_files_upload",
    ]);
  });

  it("does not let Mail.Send expose unrelated Outlook tools", async () => {
    const { api } = await loadPlugin({ features: ["Mail.Send"] });
    expect(Object.keys(api.tools).sort()).toEqual([
      "m365_mail_forward",
      "m365_mail_reply",
      "m365_mail_send",
    ]);
  });

  it("respects fixture features and rejects unknown feature names", async () => {
    process.env.M365_FEATURES = "Tasks.Read";
    const { api } = await loadPlugin();
    expect(Object.keys(api.tools).sort()).toEqual([
      "m365_tasks_list",
      "m365_tasks_list_task_lists",
    ]);
    await expect(loadPlugin({ features: ["unknown"] })).rejects.toThrow(
      /Unknown feature/,
    );
  });
});

// ---------------------------------------------------------------------------
// Mail: m365_mail_list_inbox
// ---------------------------------------------------------------------------

describe("m365_mail_list_inbox", () => {
  it("returns error when credentials missing", async () => {
    delete process.env.M365_REFRESH_TOKEN;
    const { api } = await loadPlugin();
    const data = resultText(await api.tools["m365_mail_list_inbox"].execute("id", {}));
    expect(data).toHaveProperty("error");
    process.env.M365_REFRESH_TOKEN = "rtoken-restored";
  });

  it("returns inbox messages", async () => {
    mockHttpsSeq([TOKEN, 200], [MESSAGES, 200]);
    const { api } = await loadPlugin();
    const data = resultText(await api.tools["m365_mail_list_inbox"].execute("id", { limit: 10 })) as Record<string, unknown>;
    expect(data.count).toBe(2);
    expect((data.messages as Array<Record<string, unknown>>)[0].subject).toBe("Hello");
  });

  it("preserves a subject split inside a UTF-8 character", async () => {
    const body = Buffer.from(MESSAGES.replace("Hello", "Olá"));
    const splitAt = body.indexOf(Buffer.from("á")) + 1;
    mockHttpsSeq([TOKEN, 200], [[body.subarray(0, splitAt), body.subarray(splitAt)], 200]);
    const { api } = await loadPlugin();
    const data = resultText(await api.tools["m365_mail_list_inbox"].execute("id", {}));
    expect(data.messages[0].subject).toBe("Olá");
  });

  it("prefers a persisted direct-mode refresh token", async () => {
    mkdirSync(dirname(directTokenStatePath), { recursive: true });
    writeFileSync(
      directTokenStatePath,
      `${JSON.stringify({ refreshToken: "persisted-refresh" })}\n`,
      "utf8",
    );
    const spy = mockHttpsSeq([TOKEN, 200], [MESSAGES, 200]);

    const { api } = await loadPlugin();
    await api.tools["m365_mail_list_inbox"].execute("id", {});

    const tokenRequest = spy.mock.results[0]?.value as {
      write: ReturnType<typeof vi.fn>;
    };
    expect(String(tokenRequest.write.mock.calls[0]?.[0])).toContain(
      "refresh_token=persisted-refresh",
    );
    expect(String(tokenRequest.write.mock.calls[0]?.[0])).not.toContain(
      process.env.M365_REFRESH_TOKEN,
    );
  });

  it("atomically persists direct-mode refresh-token rotation", async () => {
    mockHttpsSeq([
      JSON.stringify({
        access_token: "test-token",
        expires_in: 3600,
        refresh_token: "rotated-refresh",
      }),
      200,
    ], [MESSAGES, 200]);

    const { api } = await loadPlugin();
    await api.tools["m365_mail_list_inbox"].execute("id", {});

    expect(JSON.parse(readFileSync(directTokenStatePath, "utf8"))).toEqual({
      refreshToken: "rotated-refresh",
    });
  });

  it("does not read or write direct-token state in broker mode", async () => {
    mkdirSync(dirname(directTokenStatePath), { recursive: true });
    writeFileSync(directTokenStatePath, "not valid json", "utf8");
    delete process.env.M365_REFRESH_TOKEN;
    process.env.M365_TOKEN_BROKER_URL = "https://broker.example.test/token";
    process.env.M365_TOKEN_BROKER_SECRET = "broker-secret";
    mockHttpsSeq([TOKEN, 200], [MESSAGES, 200]);

    const { api } = await loadPlugin();
    const data = resultText(
      await api.tools["m365_mail_list_inbox"].execute("id", {}),
    ) as Record<string, unknown>;

    expect(data.count).toBe(2);
    expect(readFileSync(directTokenStatePath, "utf8")).toBe("not valid json");
  });

  it("surfaces HTTP errors", async () => {
    mockHttpsSeq([TOKEN, 200], ["Forbidden", 403]);
    const { api } = await loadPlugin();
    const data = resultText(await api.tools["m365_mail_list_inbox"].execute("id", {}));
    expect(data).toHaveProperty("error");
  });
});

// ---------------------------------------------------------------------------
// Mail: m365_mail_search
// ---------------------------------------------------------------------------

describe("m365_mail_search", () => {
  const endpoint = "https://graph.microsoft.com/v1.0/me/messages";
  const next = endpoint + "?$skiptoken=next";
  const empty = '{"value":[]}';

  async function search(params: Record<string, unknown>, ...pages: Array<[string, number]>) {
    const spy = mockHttpsSeq([TOKEN, 200], ...pages);
    const { api } = await loadPlugin();
    const result = resultText(await api.tools.m365_mail_search.execute("id", params));
    const urls = spy.mock.calls.slice(1).map(call => String(call[0]));
    return { result, urls };
  }

  it("lists recent messages for empty input", async () => {
    const { result, urls } = await search({}, [MESSAGES, 200]);
    const url = new URL(urls[0]);
    expect(url.origin + url.pathname).toBe(endpoint);
    expect(url.searchParams.get("$top")).toBe("10");
    expect(url.searchParams.get("$orderby")).toBe("receivedDateTime desc");
    expect(url.searchParams.has("$filter")).toBe(false);
    expect(url.searchParams.has("$search")).toBe(false);
    expect(result.count).toBe(2);
  });

  it.each([
    ["intuit", '"intuit"'],
    ["Blade & Spade", '"Blade & Spade"'],
    [String.raw`A "quote" \ path`, String.raw`"A \"quote\" \\ path"`],
  ])("searches subject and body for %s", async (query, phrase) => {
    const { result, urls } = await search({ query, limit: 3 }, [empty, 200]);
    const options = new URL(urls[0]).searchParams;
    expect(options.getAll("$search").map(value => JSON.parse(value))).toEqual([
      "(subject:" + phrase + " OR body:" + phrase + ")",
    ]);
    expect(options.get("$top")).toBe("3");
    expect(options.has("$orderby")).toBe(false);
    expect(options.has("$filter")).toBe(false);
    expect(result).toMatchObject({ messages: [], count: 0, truncated: false });
  });

  it.each([
    [{ from: "alice@test.com" }, "receivedDateTime ge 0001-01-01T00:00:00Z and from/emailAddress/address eq 'alice@test.com'"],
    [{ subject: "O'Reilly" }, "receivedDateTime ge 0001-01-01T00:00:00Z and contains(subject,'O''Reilly')"],
    [{ before: "2026-05-02" }, "receivedDateTime lt 2026-05-03T00:00:00.000Z"],
    [
      { since: "2026-05-02", before: "2026-05-02", from: "alice@test.com", subject: "Hello" },
      "receivedDateTime ge 2026-05-02T00:00:00.000Z and receivedDateTime lt 2026-05-03T00:00:00.000Z"
        + " and from/emailAddress/address eq 'alice@test.com' and contains(subject,'Hello')",
    ],
  ])("builds a date-first OData filter for %j", async (params, filter) => {
    const { result, urls } = await search(params, [MESSAGES, 200]);
    const options = new URL(urls[0]).searchParams;
    expect(options.get("$filter")).toBe(filter);
    expect(options.get("$orderby")).toBe("receivedDateTime desc");
    expect(options.has("$search")).toBe(false);
    expect(result.count).toBe(2);
  });

  it.each([
    [{ before: "2026-02-30" }, /valid YYYY-MM-DD/],
    [{ since: "2026-05-03", before: "2026-05-02" }, /since must be/],
    [{ limit: 0 }, /limit must be/],
  ])("rejects invalid arguments %j before authentication", async (params, error) => {
    const spy = mockHttpsSeq();
    const { api } = await loadPlugin();
    expect(resultText(await api.tools.m365_mail_search.execute("id", params)).error).toMatch(error);
    expect(spy).not.toHaveBeenCalled();
  });

  it("applies structured filters across full-text pages before limiting", async () => {
    const matching = {
      subject: "Re: BLADE & SPADE invoice",
      from: { emailAddress: { address: "ALICE@test.com" } },
      receivedDateTime: "2026-05-02T23:59:59Z",
    };
    const firstPage = {
      value: [
        { ...matching, subject: "Other subject" },
        { ...matching, from: { emailAddress: { address: "not-alice@test.com" } } },
        { ...matching, receivedDateTime: "2026-05-01T23:59:59Z" },
        { ...matching, receivedDateTime: "2026-05-03T00:00:00Z" },
      ],
      "@odata.nextLink": next,
    };
    const { result, urls } = await search({
      query: "invoice", from: "alice@test.com", subject: "Blade & Spade",
      since: "2026-05-02", before: "2026-05-02", limit: 1,
    }, [JSON.stringify(firstPage), 200], [JSON.stringify({ value: [matching, matching] }), 200]);
    expect(new URL(urls[0]).searchParams.has("$filter")).toBe(false);
    expect(urls.slice(1)).toEqual([next]);
    expect(result.count).toBe(1);
    expect(result.messages[0].subject).toBe(matching.subject);
    expect(result.messages[0].received).toBe("2026-05-02");
  });

  it.each([
    ["https://other.example/v1.0/me/messages?$skiptoken=next"],
    ["https://graph.microsoft.com/v1.0/me/mailFolders/inbox/messages?$skiptoken=next"],
  ])("rejects a continuation outside the mail search route", async (link) => {
    const { result, urls } = await search({}, [JSON.stringify({ value: [], "@odata.nextLink": link }), 200]);
    expect(result.error).toMatch(/Invalid Microsoft Graph mail continuation link/);
    expect(urls).toHaveLength(1);
  });

  it("rejects a repeated continuation", async () => {
    const page = JSON.stringify({ value: [], "@odata.nextLink": next });
    const { result, urls } = await search({}, [page, 200], [page, 200]);
    expect(result.error).toMatch(/pagination/);
    expect(urls).toHaveLength(2);
  });

  it.each([
    ['{"error":{"code":"InefficientFilter"}}', 400, /HTTP 400/],
    ['{"error":{"code":"TooManyRequests"}}', 429, /HTTP 429/],
    ['{"value":{}}', 200, /Invalid Microsoft Graph mail search response/],
  ])("surfaces Graph failures for %s (HTTP %i)", async (body, status, error) => {
    const { result } = await search({}, ...Array(status === 429 ? 3 : 1).fill([body, status]));
    expect(result.error).toMatch(error);
    expect(result).not.toHaveProperty("count");
  });
});

// ---------------------------------------------------------------------------
// Mail: m365_mail_read
// ---------------------------------------------------------------------------

describe("m365_mail_read", () => {

  it.each([
    [400, "ErrorInvalidIdMalformed"],
    [404, "ErrorItemNotFound"],
    [403, "ErrorAccessDenied"],
  ])("surfaces HTTP %i without exposing Graph details", async (status, code) => {
    const error = { code, message: "private details for truncated-id", innerError: { token: "secret" } };
    mockHttpsSeq([TOKEN, 200], [JSON.stringify({ error }), status]);
    const { api } = await loadPlugin();
    const result = resultText(await api.tools.m365_mail_read.execute("id", { message_id: "truncated-id" }));
    expect(Object.keys(result).sort()).toEqual(["account", "error"]);
    expect(result.error).toContain(`HTTP ${status}`);
    expect(result.error).toContain(code);
    expect(result.error).not.toMatch(/private|truncated-id|secret/);
  });

  it.each(["<p>HTML message</p>", ""])("preserves successful HTML content %j", async content => {
    const msg = { id: "msg", body: { contentType: "html", content } };
    mockHttpsSeq([TOKEN, 200], [JSON.stringify(msg), 200]);
    const { api } = await loadPlugin();
    expect(resultText(await api.tools.m365_mail_read.execute("id", { message_id: "msg" })))
      .toMatchObject({ id: "msg", body: content, content_type: "html" });
  });

  it.each(["{}", "private broken JSON", '{"error":{"code":"private"}}'])(
    "does not format a malformed 200 as an empty message", async body => {
      mockHttpsSeq([TOKEN, 200], [body, 200]);
      const { api } = await loadPlugin();
      const result = resultText(await api.tools.m365_mail_read.execute("id", { message_id: "msg" }));
      expect(result.error).toBeTruthy();
      expect(result.error).not.toContain("private");
    },
  );

  it("evicts a rejected token and never echoes opaque codes or IDs", async () => {
    const spy = mockHttpsSeq([TOKEN, 200], ['{"error":{"code":"privateToken"}}', 401],
      [TOKEN, 200], ['{"id":"msg"}', 200]);
    const { api } = await loadPlugin();
    const read = () => api.tools.m365_mail_read.execute("id", { message_id: "msg" });
    const failed = resultText(await read());
    expect(failed.error).toContain("HTTP 401");
    expect(failed.error).not.toContain("privateToken");
    expect(resultText(await read()).id).toBe("msg");
    expect(spy.mock.calls[2][0]).toContain("login.microsoftonline.com");
  });

  it("returns error when message_id missing", async () => {
    const { api } = await loadPlugin();
    const data = resultText(await api.tools["m365_mail_read"].execute("id", {}));
    expect(data).toHaveProperty("error");
  });

  it("reads a message by id", async () => {
    const msg = {
      id: "msg1", subject: "Hello",
      from: { emailAddress: { name: "Alice", address: "alice@test.com" } },
      receivedDateTime: "2026-05-02T10:00:00Z", isRead: true, hasAttachments: false,
      bodyPreview: "", body: { content: "Full body text", contentType: "text" },
    };
    mockHttpsSeq([TOKEN, 200], [JSON.stringify(msg), 200]);
    const { api } = await loadPlugin();
    const data = resultText(await api.tools["m365_mail_read"].execute("id", { message_id: "msg1" })) as Record<string, unknown>;
    expect(data.subject).toBe("Hello");
    expect(data.body).toBe("Full body text");
  });
});

// ---------------------------------------------------------------------------
// Mail: m365_mail_send
// ---------------------------------------------------------------------------

describe("m365_mail_send", () => {

  it.each([
    ["m365_mail_send", { to: "recipient@example.invalid", subject: "hello", body: "text" }],
    ["m365_mail_mark", { message_id: "msg", read: true }],
    ["m365_mail_delete", { message_id: "msg" }],
  ] as const)("does not retry or report success on empty 503 for %s", async (name, params) => {
    const spy = mockHttpsSeq([TOKEN, 200], ["", 503]);
    const { api } = await loadPlugin();
    const result = resultText(await api.tools[name].execute("id", params));
    expect(result.error).toContain("HTTP 503");
    expect(spy).toHaveBeenCalledTimes(2);
  });

  it.each([true, false])("sends one reply field with reply_all=%s", async reply_all => {
    const spy = mockHttpsSeq([TOKEN, 200], ["", 202]);
    const { api } = await loadPlugin();
    const result = resultText(await api.tools.m365_mail_reply.execute("id",
      { message_id: "msg", body: "hello", signature: "signature", reply_all }));
    expect(result.ok).toBe(true);
    expect(spy.mock.calls[1][0]).toContain(reply_all ? "/replyAll" : "/reply");
    expect(JSON.parse(spy.mock.results[1].value.write.mock.calls[0][0])).toEqual({ comment: "hello\n\nsignature" });
  });

  it.each(["m365_mail_send", "m365_mail_save_draft"])("%s requires account and action specific host approval", async name => {
    const action = name === "m365_mail_send" ? "send" : "draft";
    const host = { workspaceDir: resolve("tests", "mail-workspace"), agentId: "test" };
    const root = resolve("tests", "mail-" + action);
    const approvalDirectory = resolve("tests", "mail-approvals");
    const dirs = [host.workspaceDir, root, approvalDirectory];
    for (const dir of dirs) mkdirSync(dir, { mode: 0o700 });
    const source = resolve(root, "attachment.txt");
    writeFileSync(source, "attachment");
    try {
      const to = "reader@example.invalid";
      const ref = await issueReference({
        agent: host.agentId, account: "accounts.primary", action, root, approvalDirectory,
        file: "attachment.txt", destination: { to: [to], cc: [] },
      });
      const params = { to, subject: "Attachment", body: "See attached.", attachment: [ref] };
      const spy = mockHttpsSeq([TOKEN, 200], [JSON.stringify({ id: "draft-id" }), 200]);
      await expect(loadPlugin({ localFileRoots: [root] })).rejects.toThrow(/localFileRoots/);
      const disabled = (await loadPlugin()).api.tools[name];
      expect(resultText(await disabled(host).execute("id", params)).error).toContain("disabled");
      const { api } = await loadPlugin({
        localTransfers: { [action + "Root"]: root, approvalDirectory },
        mailSignature: { html: "<b>Signer</b>" },
      });
      const tool = api.tools[name];
      expect(tool.parameters.properties.attachment).toMatchObject({ maxItems: 10, uniqueItems: true });
      const excessive = Array.from({ length: 11 }, (_, i) => String(i).padStart(64, "0"));
      expect(resultText(await tool(host).execute("id", { ...params, attachment: excessive })).error)
        .toContain("At most 10");
      const other = api.tools[action === "send" ? "m365_mail_save_draft" : "m365_mail_send"];
      expect(resultText(await other(host).execute("id", params)).error).toContain("disabled");
      expect(resultText(await tool.execute("id", params)).error).toContain("agent workspace");
      for (const change of [{ attachment: [source] }, { attachment: ["../outside.txt"] },
        { to: "another@example.invalid" }, { cc: ["copy@example.invalid"] }, { attachment: [ref, ref] }]) {
        expect(resultText(await tool(host).execute("id", { ...params, ...change })).error).toContain("reference");
      }
      expect(resultText(await tool(host).execute("id", { ...params, body: "é".repeat(2097152) })).error).toContain("Encoded");
      // Fits as text, exceeds the envelope budget when escaped for the signature.
      expect(resultText(await tool(host).execute("id", { ...params, body: "&".repeat(850000) })).error).toContain("Encoded");
      expect(spy).not.toHaveBeenCalled();
      expect(resultText(await tool(host).execute("id", params)).ok).toBe(true);
      const sent = JSON.parse(spy.mock.results[1].value.write.mock.calls[0][0]);
      expect((sent.message ?? sent).body).toEqual({ contentType: "HTML", content: "See attached.<br><br><b>Signer</b>" });
      expect(resultText(await tool(host).execute("id", params)).error).toContain("reference");
      expect(spy).toHaveBeenCalledTimes(2);
    } finally {
      for (const dir of dirs) rmSync(dir, { recursive: true, force: true });
    }
  });

  it.each(["error", "aborted", "close", "incomplete end", "multiple events", "token close"])(
    "releases the attachment slot after %s and never retries a send", async interruption => {
      const base = mkdtempSync(resolve("tests", "mail-interruption-"));
      try {
        const host = { workspaceDir: resolve(base, "workspace"), agentId: "test" };
        const sendRoot = resolve(base, "send");
        const draftRoot = resolve(base, "draft");
        const approvalDirectory = resolve(base, "approvals");
        for (const dir of [host.workspaceDir, sendRoot, draftRoot, approvalDirectory]) mkdirSync(dir, { mode: 0o700 });
        const to = "reader@example.invalid";
        const approve = async (action: "send" | "draft", root: string) => {
          writeFileSync(resolve(root, "memo.txt"), action);
          return issueReference({ agent: host.agentId, account: "accounts.primary", action, root, approvalDirectory,
            file: "memo.txt", destination: { to: [to], cc: [] } });
        };
        const send = await approve("send", sendRoot);
        const draft = await approve("draft", draftRoot);
        const { api } = await loadPlugin({ localTransfers: { sendRoot, draftRoot, approvalDirectory } });
        const interrupt: MockResponse = ["partial", 202, (res, req) => {
          if (interruption === "multiple events") {
            res.emit("aborted");
            res.emit("error", new Error("reset"));
            res.emit("close");
            req.emit("error", new Error("late request error"));
            req.emit("timeout");
          } else if (interruption === "incomplete end") {
            Object.assign(res, { complete: false });
            res.emit("end");
          } else {
            res.emit(interruption === "token close" ? "close" : interruption, new Error("interrupted"));
          }
        }];
        const tokenFailed = interruption === "token close";
        const first: MockResponse[] = tokenFailed ? [interrupt] : [[TOKEN, 200], interrupt];
        const spy = mockHttpsSeq(...first, [TOKEN, 200], ['{"id":"recovered"}', 201]);
        const failed = await api.tools.m365_mail_send(host).execute("send", {
          to, subject: "Test", body: "Test", attachment: [send],
        });
        expect(resultText(failed).error).toContain("Incomplete HTTP response");
        expect(spy).toHaveBeenCalledTimes(first.length);
        expect(spy.mock.results.at(-1)?.value.destroy).not.toHaveBeenCalled();
        const recovered = await api.tools.m365_mail_save_draft(host).execute("draft", { to, attachment: [draft] });
        expect(resultText(recovered)).toMatchObject({ ok: true, draft_id: "recovered" });
        const urls = spy.mock.calls.map(([url]) => String(url));
        expect(urls.filter(url => url.endsWith("/me/sendMail"))).toHaveLength(tokenFailed ? 0 : 1);
        expect(urls.at(-1)).toMatch(/\/me\/messages$/);
      } finally {
        rmSync(base, { recursive: true, force: true });
      }
    },
  );

  it("returns error when to missing", async () => {
    const { api } = await loadPlugin();
    const data = resultText(await api.tools["m365_mail_send"].execute("id", { subject: "Hi", body: "Test" }));
    expect(data).toHaveProperty("error");
  });

  it("sends a message and returns success", async () => {
    mockHttpsSeq([TOKEN, 200], ["", 202]);
    const { api } = await loadPlugin();
    const data = resultText(await api.tools["m365_mail_send"].execute("id", {
      to: "recipient@example.invalid",
      subject: "Test",
      body: "Hello",
    })) as Record<string, unknown>;
    expect(data.ok).toBe(true);
    expect(data.message).toContain("recipient@example.invalid");
    expect(data).toMatchObject({ accepted: true, delivery: "pending" });
  });
});

// ---------------------------------------------------------------------------
// Mail: threaded replies
// ---------------------------------------------------------------------------

describe("account mail signatures", () => {
  const message = { to: "reader@example.invalid", subject: "Test", body: "Hi" };
  const reply = { body: "Hi", message_id: "original" };
  const mapped = (agent: string) => ({
    agents: { [agent]: ["*"] }, tokenBrokerUrl: "https://" + agent + ".example.test/token", tokenBrokerSecret: agent + "-secret",
    features: ["Mail.ReadWrite"],
  });

  it("uses only the assigned account's signature and rejects tool-supplied paths and configuration", async () => {
    const { api } = await loadPlugin({
      agents: { owner: ["*"] }, mailSignature: { text: "Owner" },
      accounts: { work: { ...mapped("work"), mailSignature: { text: "Work" } }, other: mapped("other") },
    });
    const spy = mockHttpsSeq([TOKEN, 200], ["{}", 201], [TOKEN, 200], ["{}", 201], [TOKEN, 200], ["{}", 201]);
    const tool = api.tools.m365_mail_save_draft;
    expect(tool.parameters.properties).not.toHaveProperty("signature_file");
    for (const [agentId, expected] of [["owner", "Hi\n\nOwner"], ["work", "Hi\n\nWork"], ["other", "Hi"]]) {
      const host = { agentId, workspaceDir: scratch };
      expect(resultText(await tool(host).execute("id", {
        body: "Hi", signature_file: "/tmp/ignored", mailSignature: { text: "Injected" },
      })).error).toContain("Unsupported");
      const data = resultText(await tool(host).execute("id", { body: "Hi" }));
      expect(data.ok).toBe(true);
      expect(JSON.parse(spy.mock.results.at(-1)!.value.write.mock.calls[0][0]).body)
        .toEqual({ contentType: "Text", content: expected });
    }
    expect(spy.mock.calls.filter(([url]) => String(url).includes("graph.microsoft.com")).map(([url]) => String(url)))
      .toEqual(Array(3).fill("https://graph.microsoft.com/v1.0/me/messages"));
    expect(api.tools.m365_mail_send({ agentId: "work", workspaceDir: scratch })).toBeNull();
    expect(spy).toHaveBeenCalledTimes(6);
  });

  it.each(["send", "save_draft", "reply", "save_reply_draft", "save_reply_all_draft"])(
    "rejects unreadable files before authentication or Graph for %s", async operation => {
      const spy = mockHttpsSeq();
      const { api } = await loadPlugin({ mailSignature: { file: resolve(scratch, "sensitive-path") } });
      const tool = api.tools["m365_mail_" + operation];
      expect(tool.parameters.properties.omit_signature).toMatchObject({ type: "boolean" });
      const result = resultText(await tool.execute("id", operation.includes("reply") ? reply : message));
      expect(result.error).toContain("mail signature");
      expect(result.error).not.toContain("sensitive-path");
      expect(spy).not.toHaveBeenCalled();
    });

  it("bypasses a broken file with an override or opt-out, including both together", async () => {
    const { api } = await loadPlugin({ mailSignature: { file: "relative" } });
    const spy = mockHttpsSeq([TOKEN, 200], ["", 202], ["", 202], ["", 202], ["", 202]);
    for (const [options, expected] of [
      [{ signature: "Personal" }, "Hi\n\nPersonal"],
      [{ signature: "Personal", omit_signature: true }, "Hi"],
      [{ omit_signature: true }, "Hi"],
      [{ signature: "" }, "Hi"],
    ] as const) {
      expect(resultText(await api.tools.m365_mail_send.execute("id", { ...message, ...options })).ok).toBe(true);
      expect(JSON.parse(spy.mock.results.at(-1)!.value.write.mock.calls[0][0]).message.body.content).toBe(expected);
    }
  });

  it("rejects ambiguous defaults, file overrides and image-only comments before Graph", async () => {
    const spy = mockHttpsSeq();
    for (const [mailSignature, options] of [
      [{ text: "Sam", file: "/private/file" }, {}],
      [{ html: "<img src='cid:logo'>" }, {}],
      [{ text: "Sam" }, { signature: { file: "/private/file" } }],
    ] as const) {
      if ("text" in mailSignature && "file" in mailSignature) {
        await expect(loadPlugin({ mailSignature })).rejects.toThrow(/mailSignature/);
        continue;
      }
      const { api } = await loadPlugin({ mailSignature });
      const data = resultText(await api.tools.m365_mail_reply.execute("id", { ...reply, ...options }));
      expect(data.error).toMatch(/signature/i);
      expect(data.error).not.toContain("/private/file");
    }
    expect(spy).not.toHaveBeenCalled();
  });

  it("blocks another account's writable directory even when the caller has no transfer grants", async () => {
    const dir = mkdtempSync(resolve("tests", "signatures-"));
    try {
      const file = resolve(dir, "private.txt");
      writeFileSync(file, "Hidden", { mode: 0o600 });
      const spy = mockHttpsSeq();
      const { api } = await loadPlugin({
        agents: { owner: ["*"] }, attachmentSaveDirectory: dir,
        accounts: { work: { ...mapped("work"), mailSignature: { file } } },
      });
      const result = resultText(await api.tools.m365_mail_save_draft({ agentId: "work", workspaceDir: scratch })
        .execute("id", { body: "Hello" }));
      expect(result.error).toContain("mail signature");
      expect(spy).not.toHaveBeenCalled();
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  it("reads a private HTML file afresh and uses only text comments for immediate replies", async () => {
    const dir = mkdtempSync(resolve("tests", "signatures-"));
    try {
      const file = resolve(dir, "signature.html");
      const { api } = await loadPlugin({ features: ["Mail.Send"], mailSignature: { file, contentType: "html" } });
      const spy = mockHttpsSeq([TOKEN, 200], ["", 202], ["", 202]);
      for (const reply_all of [false, true]) {
        const name = reply_all ? "Alex" : "Sam";
        writeFileSync(file, "<div>" + name + "<br />Sales &amp; Service</div>", { mode: 0o600 });
        expect(resultText(await api.tools.m365_mail_reply.execute("id", { ...reply, reply_all })).ok).toBe(true);
        expect(String(spy.mock.calls.at(-1)![0])).toBe("https://graph.microsoft.com/v1.0/me/messages/original/" +
          (reply_all ? "replyAll" : "reply"));
        expect(JSON.parse(spy.mock.results.at(-1)!.value.write.mock.calls[0][0]))
          .toEqual({ comment: "Hi\n\n" + name + "\nSales & Service" });
      }
      expect(new URLSearchParams(spy.mock.results[0].value.write.mock.calls[0][0]).get("scope")).toBe("Mail.Send");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  it.each([
    ["text", "Hi <team>\n& friends", { html: "<b>Sam</b>" }, "Hi &lt;team&gt;<br>&amp; friends<br><br><b>Sam</b>"],
    ["html", "<p>Hi</p>", { text: "Sam & Co\n<Desk>" }, "<p>Hi</p><br><br>Sam &amp; Co<br>&lt;Desk&gt;"],
    ["html", "<p>Hi</p><b>Sam</b>", { html: "<b>Sam</b>" }, "<p>Hi</p><b>Sam</b>"],
    ["text", "Hi\r\n\r\nSam  ", { text: "Sam\n" }, "Hi<br><br>Sam  "],
  ] as const)("composes a %s reply before the quote without duplicating a trailing block", async (content_type, body, mailSignature, prefix) => {
    const draft = { id: "draft", conversationId: "thread", isDraft: true };
    const quote = "<html><head></head><body dir='ltr'><b>Sam</b></body></html>";
    const spy = mockHttpsSeq([TOKEN, 200],
      [JSON.stringify({ ...draft, body: { contentType: "html", content: quote } }), 201], [JSON.stringify(draft), 200]);
    const { api } = await loadPlugin({ features: ["Mail.ReadWrite"], mailSignature });
    expect(resultText(await api.tools.m365_mail_save_reply_all_draft.execute("id", {
      message_id: "original", content_type, body,
    })).is_draft).toBe(true);
    expect(new URLSearchParams(spy.mock.results[0].value.write.mock.calls[0][0]).get("scope")).toBe("Mail.ReadWrite");
    expect(spy.mock.calls.slice(1).map(([url, opts]) => [opts.method, String(url)])).toEqual([
      ["POST", "https://graph.microsoft.com/v1.0/me/messages/original/createReplyAll"],
      ["PATCH", "https://graph.microsoft.com/v1.0/me/messages/draft"],
    ]);
    expect(JSON.parse(spy.mock.results[2].value.write.mock.calls[0][0])).toEqual({
      body: { contentType: "html", content: quote.replace("<b>", prefix + "<br><br><b>") },
    });
  });
});

describe("threaded reply drafts", () => {
  const draft = { id: "draft/1=", conversationId: "conversation+1=", isDraft: true };
  const params = { message_id: "original/1=", body: "A & B\n<thanks>", signature: "Me" };
  const features = ["Mail.ReadWrite"];

  it.each([
    ["m365_mail_save_reply_draft", "createReply", undefined, "html", "<html><body dir='ltr'>Quote</body></html>",
      "<html><body dir='ltr'>A &amp; B<br>&lt;thanks&gt;<br><br>Me<br><br>Quote</body></html>"],
    ["m365_mail_save_reply_all_draft", "createReplyAll", "html", "text", "<quote> & more",
      "<b>Hi</b><br><br>Me<br><br>&lt;quote&gt; &amp; more"],
    ["m365_mail_save_reply_draft", "createReply", "text", "text", "Quote",
      "A & B\n<thanks>\n\nMe\n\nQuote"],
    ["m365_mail_save_reply_all_draft", "createReplyAll", "html", "html", "<div>Quote</div>",
      "<b>Hi</b><br><br>Me<br><br><div>Quote</div>"],
  ])("%s prepends %s content (%s) to a %s draft without sending", async (name, action, format, type, quote, expected) => {
    const contentType = type === "html" || format === "html" ? "html" : "text";
    const spy = mockHttpsSeq([TOKEN, 200],
      [JSON.stringify({ ...draft, body: { contentType: type, content: quote } }), 201],
      [JSON.stringify({ ...draft, body: { contentType, content: expected } }), 200]);
    const { api } = await loadPlugin({ features });
    const data = resultText(await api.tools[name!].execute("id", {
      ...params, content_type: format, body: format === "html" ? "<b>Hi</b>" : params.body,
    }));
    expect(data).toMatchObject({ ok: true, draft_id: draft.id, conversation_id: draft.conversationId, is_draft: true });
    const base = "https://graph.microsoft.com/v1.0/me/messages/";
    expect(spy.mock.calls.slice(1).map(([url, opts]) => [opts.method, String(url)])).toEqual([
      ["POST", base + "original%2F1%3D/" + action],
      ["PATCH", base + "draft%2F1%3D"],
    ]);
    const req = spy.mock.results[2].value;
    expect(JSON.parse(String(req.write.mock.calls[0][0]))).toEqual({ body: { contentType, content: expected } });
  });

  it.each([{ message_id: " " }, { body: "" }, { content_type: "markdown" }])("rejects invalid inputs before Graph", async invalid => {
    const spy = mockHttpsSeq();
    const { api } = await loadPlugin({ features });
    expect(resultText(await api.tools.m365_mail_save_reply_draft.execute("id", { ...params, ...invalid })).error).toBeTruthy();
    expect(spy).not.toHaveBeenCalled();
  });

  it("stops if Graph cannot create the reply", async () => {
    const error = { code: "ErrorItemNotFound", message: "Message not found" };
    const spy = mockHttpsSeq([TOKEN, 200], [JSON.stringify({ error }), 404]);
    const { api } = await loadPlugin({ features });
    const result = resultText(await api.tools.m365_mail_save_reply_draft.execute("id", params));
    expect(result.error).toContain(error.code);
    expect(spy).toHaveBeenCalledTimes(2);
  });

  it.each([draft, { ...draft, isDraft: false, body: { contentType: "text", content: "Original" } }])(
    "does not overwrite an unverified draft or missing quote", async message => {
      const spy = mockHttpsSeq([TOKEN, 200], [JSON.stringify(message), 201]);
      const { api } = await loadPlugin({ features });
      expect(resultText(await api.tools.m365_mail_save_reply_draft.execute("id", params)).error).toBeTruthy();
      expect(spy).toHaveBeenCalledTimes(2);
    });

  it.each([[{ error: { code: "ErrorAccessDenied", message: "Denied" } }, 403], [{ ...draft, isDraft: false }, 200]] as const)(
    "returns the draft ID if the update cannot be confirmed", async (response, status) => {
      const spy = mockHttpsSeq([TOKEN, 200],
        [JSON.stringify({ ...draft, body: { contentType: "text", content: "Quote" } }), 201],
        [JSON.stringify(response), status]);
      const { api } = await loadPlugin({ features });
      const result = resultText(await api.tools.m365_mail_save_reply_all_draft.execute("id", params));
      expect(result).toMatchObject({ error: expect.any(String), draft_id: draft.id });
      expect(result.ok).toBeUndefined();
      expect(spy).toHaveBeenCalledTimes(3);
    });
});

describe("m365_mail_reply", () => {
  it("returns error when message_id missing", async () => {
    const { api } = await loadPlugin();
    const data = resultText(await api.tools["m365_mail_reply"].execute("id", { body: "Thanks" }));
    expect(data).toHaveProperty("error");
  });

  it("replies to a message", async () => {
    mockHttpsSeq([TOKEN, 200], ["", 202]);
    const { api } = await loadPlugin();
    const data = resultText(await api.tools["m365_mail_reply"].execute("id", {
      message_id: "msg1",
      body: "Thanks!",
    })) as Record<string, unknown>;
    expect(data.ok).toBe(true);
  });
});

// ---------------------------------------------------------------------------
// Calendar: m365_calendars_fetch
// ---------------------------------------------------------------------------

describe("m365_calendars_fetch", () => {
  it("returns error when credentials missing", async () => {
    delete process.env.M365_REFRESH_TOKEN;
    const { api } = await loadPlugin();
    const data = resultText(await api.tools["m365_calendars_fetch"].execute("id", {}));
    expect(data).toHaveProperty("error");
    process.env.M365_REFRESH_TOKEN = "rtoken-restored";
  });

  it("returns calendar events", async () => {
    mockHttpsSeq([TOKEN, 200], [CALENDARS, 200], [EVENTS, 200], [EVENTS, 200]);
    const { api } = await loadPlugin();
    const data = resultText(await api.tools["m365_calendars_fetch"].execute("id", { calendar: "all", days: 7 })) as Record<string, { events: unknown[] }>;
    // Returns { personal: { events: [...] }, family: { events: [...] } }
    expect(data.personal).toBeDefined();
    expect(Array.isArray(data.personal.events)).toBe(true);
  });
  it.each([
    ["2026-12-24T00:00:00Z", "2026-12-23T00:00:00-08:00", "2026-12-24T00:00:00-08:00"],
    ["2026-03-08T19:00:00Z", "2026-03-08T00:00:00-08:00", "2026-03-09T00:00:00-07:00"],
    ["2026-11-01T19:00:00Z", "2026-11-01T00:00:00-07:00", "2026-11-02T00:00:00-08:00"],
  ])("uses Pacific day boundaries for both calendars at %s", async (now, start, end) => {
    vi.useFakeTimers({ toFake: ["Date"] });
    try {
      vi.setSystemTime(new Date(now));
      const spy = mockHttpsSeq([TOKEN, 200], [CALENDARS, 200], [EVENTS, 200], [EVENTS, 200]);
      const { api } = await loadPlugin();
      const data = resultText(await api.tools.m365_calendars_fetch.execute("id", { days: 1 }));
      for (const key of ["personal", "family"]) {
        expect(data[key]).toMatchObject({ start_date: start.slice(0, 10), end_date: end.slice(0, 10) });
      }
      for (const call of spy.mock.calls.slice(-2)) {
        const params = new URL(String(call[0])).searchParams;
        expect(params.get("startDateTime")).toBe(start);
        expect(params.get("endDateTime")).toBe(end);
      }
    } finally {
      vi.useRealTimers();
    }
  });

  it("supports days_ahead and reads rolling calendar continuations", async () => {
    const next = "https://graph.microsoft.com/v1.0/me/calendars/cal-1/calendarView?$skiptoken=next";
    const spy = mockHttpsSeq(
      [TOKEN, 200], [CALENDARS, 200],
      [JSON.stringify({ value: [], "@odata.nextLink": next }), 200], [EVENTS, 200],
    );
    const { api } = await loadPlugin();
    const data = resultText(await api.tools.m365_calendars_fetch.execute("id", {
      calendar: "personal", days_ahead: 14,
    }));
    expect(data.personal.count).toBe(1);
    expect(Date.parse(data.personal.end_date) - Date.parse(data.personal.start_date)).toBe(14 * 86400000);
    expect(spy.mock.calls.at(-1)?.[0]).toBe(next);
  });

});

// ---------------------------------------------------------------------------
// Calendar: m365_calendars_create_event
// ---------------------------------------------------------------------------

describe("m365_calendars_create_event", () => {
  it("returns error when subject missing", async () => {
    const { api } = await loadPlugin();
    const data = resultText(await api.tools["m365_calendars_create_event"].execute("id", { start: "2026-08-01T10:00" }));
    expect(data).toHaveProperty("error");
  });

  it("creates an event", async () => {
    const created = { id: "evt-new", subject: "New Event", start: { dateTime: "2026-08-01T17:00:00Z", timeZone: "UTC" }, end: { dateTime: "2026-08-01T18:00:00Z", timeZone: "UTC" }, webLink: "" };
    mockHttpsSeq([TOKEN, 200], [CALENDARS, 200], [JSON.stringify(created), 201]);
    const { api } = await loadPlugin();
    const data = resultText(await api.tools["m365_calendars_create_event"].execute("id", {
      subject: "New Event",
      start: "2026-08-01T10:00",
    })) as Record<string, unknown>;
    expect(data.event_id).toBe("evt-new");
    expect(data.success).toBe(true);
  });
});

// ---------------------------------------------------------------------------
// Calendar: m365_calendars_create_meeting
// ---------------------------------------------------------------------------

describe("m365_calendars_create_meeting", () => {
  it("returns error when subject missing", async () => {
    const { api } = await loadPlugin();
    const data = resultText(await api.tools["m365_calendars_create_meeting"].execute("id", { to: "a@b.com", start: "2026-08-01T10:00" }));
    expect(data).toHaveProperty("error");
  });

  it("creates a meeting and returns ok", async () => {
    const CREATED = JSON.stringify({
      id: "mtg-1", iCalUId: "uid-1", subject: "Team Sync",
      start: { dateTime: "2026-08-01T17:00:00.0000000", timeZone: "UTC" },
      end: { dateTime: "2026-08-01T17:30:00.0000000", timeZone: "UTC" },
      webLink: "https://outlook.live.com/owa/?itemid=mtg-1",
    });
    const spy = mockHttpsSeq([TOKEN, 200], [CALENDARS, 200], [CREATED, 201]);
    const { api } = await loadPlugin();
    const data = resultText(await api.tools["m365_calendars_create_meeting"].execute("id", {
      to: "guest@example.invalid",
      subject: "Team Sync",
      start: "2026-08-01T10:00",
      duration: "30m",
    })) as Record<string, unknown>;
    expect(data.ok).toBe(true);
    expect(data.subject).toBe("Team Sync");
    expect(data.id).toBe("mtg-1");
    expect(spy.mock.calls[2][0]).toContain("/me/calendars/cal-1/events");
  });
});

describe("all-day and free/busy", () => {
  function lastBody(spy: ReturnType<typeof mockHttpsSeq>) {
    const req = spy.mock.results.at(-1)?.value as { write: { mock: { calls: unknown[][] } } };
    return JSON.parse(String(req.write.mock.calls.at(-1)?.[0]));
  }

  it("creates an all-day event on midnight boundaries with an exclusive end", async () => {
    const spy = mockHttpsSeq([TOKEN, 200], [CALENDARS, 200], [JSON.stringify({ id: "e1", subject: "Move-In" }), 201]);
    const { api } = await loadPlugin();
    await api.tools["m365_calendars_create_event"].execute("id", {
      subject: "Move-In", start: "2027-09-19", is_all_day: true, calendar: "family",
    });
    const body = lastBody(spy);
    expect(body.isAllDay).toBe(true);
    expect(body.start.dateTime).toBe("2027-09-19T00:00:00");
    // Exclusive end: the midnight after the single day covered.
    expect(body.end.dateTime).toBe("2027-09-20T00:00:00");
    // All-day events default to Free, matching Outlook's own behaviour.
    expect(body.showAs).toBe("free");
  });

  it("treats all-day end as the last day covered", async () => {
    const spy = mockHttpsSeq([TOKEN, 200], [CALENDARS, 200], [JSON.stringify({ id: "e1" }), 201]);
    const { api } = await loadPlugin();
    await api.tools["m365_calendars_create_event"].execute("id", {
      subject: "Orientation", start: "2027-09-19", end: "2027-09-21", is_all_day: true,
    });
    const body = lastBody(spy);
    expect(body.start.dateTime).toBe("2027-09-19T00:00:00");
    expect(body.end.dateTime).toBe("2027-09-22T00:00:00");
  });

  it("honours an explicit show_as on an all-day event", async () => {
    const spy = mockHttpsSeq([TOKEN, 200], [CALENDARS, 200], [JSON.stringify({ id: "e1" }), 201]);
    const { api } = await loadPlugin();
    await api.tools["m365_calendars_create_event"].execute("id", {
      subject: "Conference", start: "2027-09-19", is_all_day: true, show_as: "oof",
    });
    expect(lastBody(spy).showAs).toBe("oof");
  });

  const parent: MockResponse = [JSON.stringify(DEFAULT_CALENDAR), 200];
  const lookup: MockResponse = [CALENDARS, 200];

  it("sets free/busy without cancelling the event", async () => {
    const spy = mockHttpsSeq([TOKEN, 200], parent, lookup, [JSON.stringify({ id: "e1" }), 200]);
    const { api } = await loadPlugin();
    await api.tools["m365_calendars_update_event"].execute("id", { event_id: "e1", show_as: "free" });
    const body = lastBody(spy);
    expect(body.showAs).toBe("free");
    expect(body.isCancelled).toBeUndefined();
  });

  it("preserves the span when converting a multi-day event to all-day", async () => {
    // 09-19T00:00 -> 09-23T00:00 covers 19..22 (end midnight is exclusive).
    const current = JSON.stringify({ start: { dateTime: "2027-09-19T00:00:00" }, end: { dateTime: "2027-09-23T00:00:00" } });
    const spy = mockHttpsSeq([TOKEN, 200], parent, lookup, [current, 200], [JSON.stringify({ id: "e1" }), 200]);
    const { api } = await loadPlugin();
    await api.tools["m365_calendars_update_event"].execute("id", { event_id: "e1", is_all_day: true });
    const req = spy.mock.results.at(-1)?.value as { write: { mock: { calls: unknown[][] } } };
    const body = JSON.parse(String(req.write.mock.calls.at(-1)?.[0]));
    expect(body.start.dateTime).toBe("2027-09-19T00:00:00");
    expect(body.end.dateTime).toBe("2027-09-23T00:00:00");
  });

  it("reads the current event in the calendar timezone before converting", async () => {
    // Without Prefer, Graph answers in UTC and the exclusive-end correction
    // silently shifts multi-day events one day later.
    const current = JSON.stringify({ start: { dateTime: "2027-09-19T00:00:00" }, end: { dateTime: "2027-09-23T00:00:00" } });
    const spy = mockHttpsSeq([TOKEN, 200], parent, lookup, [current, 200], [JSON.stringify({ id: "e1" }), 200]);
    const { api } = await loadPlugin();
    await api.tools["m365_calendars_update_event"].execute("id", { event_id: "e1", is_all_day: true });
    const readOpts = spy.mock.calls[3]?.[1] as { headers: Record<string, string> };
    expect(readOpts.headers.Prefer).toBe('outlook.timezone="America/Los_Angeles"');
  });

  it("converts an existing timed event to all-day using its current date", async () => {
    const current = JSON.stringify({ start: { dateTime: "2027-09-19T00:00:00" }, end: { dateTime: "2027-09-20T00:00:00" } });
    const spy = mockHttpsSeq([TOKEN, 200], parent, lookup, [current, 200], [JSON.stringify({ id: "e1" }), 200]);
    const { api } = await loadPlugin();
    await api.tools["m365_calendars_update_event"].execute("id", { event_id: "e1", is_all_day: true });
    const body = lastBody(spy);
    expect(body.isAllDay).toBe(true);
    expect(body.start.dateTime).toBe("2027-09-19T00:00:00");
    expect(body.end.dateTime).toBe("2027-09-20T00:00:00");
    expect(body.showAs).toBe("free");
  });
});

// ---------------------------------------------------------------------------
// Calendar: m365_calendars_query_events
// ---------------------------------------------------------------------------

describe("m365_calendars_query_events", () => {
  it("returns events matching text filter", async () => {
    mockHttpsSeq([TOKEN, 200], [CALENDARS, 200], [EVENTS, 200]);
    const { api } = await loadPlugin();
    const data = resultText(await api.tools["m365_calendars_query_events"].execute("id", { text: "Standup" })) as { count: number };
    expect(data.count).toBeGreaterThan(0);
  });

  it("excludes events that do not match the text filter", async () => {
    mockHttpsSeq([TOKEN, 200], [CALENDARS, 200], [EVENTS, 200]);
    const { api } = await loadPlugin();
    const data = resultText(await api.tools["m365_calendars_query_events"].execute("id", { text: "Nonexistent" })) as { count: number };
    expect(data.count).toBe(0);
  });

  // A date range must use calendarView, not /me/events: calendarView expands
  // recurring series into occurrences and returns events overlapping the
  // window, so all-day and multi-day events are not dropped.
  it("returns busy intervals for private or unclassified shared family events", async () => {
    const { resolveConfig } = await import("../src/index.js");
    const { queryEvents } = await import("../src/handlers.js");
    const [seed] = JSON.parse(EVENTS).value;
    const rows = [
      { ...seed, sensitivity: "private", id: "private-id", subject: "hidden title" },
      { ...seed, id: "unknown-id", subject: "unknown title", CLASS: "PUBLIC" },
      { ...seed, sensitivity: "normal", id: "normal-id", subject: "normal title" },
    ];
    mockHttpsSeq([TOKEN, 200], [JSON.stringify({ value: [DEFAULT_CALENDAR, { name: "Your Family", id: "family-id" }] }), 200],
      [JSON.stringify({ value: rows }), 200]);
    const data = await queryEvents(resolveConfig({ ...fixture({}).accounts.primary, maskPrivateFamilyEvents: true }), {
      calendar: "family", after: "2026-05-03", before: "2026-05-03",
    }) as { events: Array<Record<string, unknown>> };
    expect(data.events.slice(0, 2)).toEqual(Array.from({length:2}, () => ({
      subject: "busy (private)", start: expect.any(String), end: expect.any(String), show_as: "busy",
    })));
    expect(data.events[2]).toMatchObject({ id: "normal-id", subject: "normal title" });
  });

  it("passes the Graph privacy marker through date-based event queries", async () => {
    const fixture = JSON.parse(EVENTS);
    fixture.value[0].sensitivity = "private";
    const httpsRequest = mockHttpsSeq([TOKEN, 200], [CALENDARS, 200], [JSON.stringify(fixture), 200]);
    const { api } = await loadPlugin();
    const result = resultText(await api.tools["m365_calendars_query_events"].execute("id", {
      after: "2026-05-03", before: "2026-05-03",
    }));
    expect(decodeURIComponent(String(httpsRequest.mock.calls.at(-1)?.[0]))).toContain("body,sensitivity");
    expect(result).toMatchObject({ events: [{ sensitivity: "private" }] });
  });

  it("queries a date range via calendarView with an inclusive end day", async () => {
    const spy = mockHttpsSeq([TOKEN, 200], [CALENDARS, 200], [EVENTS, 200]);
    const { api } = await loadPlugin();
    const data = resultText(await api.tools["m365_calendars_query_events"].execute("id", {
      after: "2026-05-01", before: "2026-05-03",
    })) as { start_date: string; end_date: string; count: number };

    const url = String(spy.mock.calls.at(-1)?.[0]);
    expect(url).toContain("/me/calendars/cal-1/calendarView");
    expect(url).not.toContain("/me/calendars/cal-1/events");
    expect(decodeURIComponent(url)).toContain("startDateTime=2026-05-01T00:00:00-07:00");
    // `before` is inclusive, so the half-open window ends at the next midnight.
    expect(decodeURIComponent(url)).toContain("endDateTime=2026-05-04T00:00:00-07:00");
    expect(data.start_date).toBe("2026-05-01");
    expect(data.end_date).toBe("2026-05-03");
    expect(data.count).toBe(1);
  });

  it("treats after === before as a single-day query", async () => {
    const spy = mockHttpsSeq([TOKEN, 200], [CALENDARS, 200], [EVENTS, 200]);
    const { api } = await loadPlugin();
    await api.tools["m365_calendars_query_events"].execute("id", { after: "2026-05-03", before: "2026-05-03" });
    const url = decodeURIComponent(String(spy.mock.calls.at(-1)?.[0]));
    expect(url).toContain("startDateTime=2026-05-03T00:00:00-07:00");
    expect(url).toContain("endDateTime=2026-05-04T00:00:00-07:00");
  });

  it("requests results in the calendar timezone", async () => {
    const spy = mockHttpsSeq([TOKEN, 200], [CALENDARS, 200], [EVENTS, 200]);
    const { api } = await loadPlugin();
    await api.tools["m365_calendars_query_events"].execute("id", { after: "2026-05-01" });
    const opts = spy.mock.calls.at(-1)?.[1] as { headers: Record<string, string> };
    expect(opts.headers.Prefer).toBe('outlook.timezone="America/Los_Angeles"');
  });

  it("pins undated queries to the default calendar", async () => {
    const spy = mockHttpsSeq([TOKEN, 200], [CALENDARS, 200], [EVENTS, 200]);
    const { api } = await loadPlugin();
    await api.tools["m365_calendars_query_events"].execute("id", { text: "Standup" });
    expect(String(spy.mock.calls.at(-1)?.[0])).toContain("/me/calendars/cal-1/events");
  });

  it("queries a named calendar by resolving its id", async () => {
    const spy = mockHttpsSeq([TOKEN, 200], [CALENDARS, 200], [EVENTS, 200]);
    const { api } = await loadPlugin();
    const data = resultText(await api.tools["m365_calendars_query_events"].execute("id", {
      calendar: "family", after: "2027-09-01", before: "2027-09-30",
    })) as { calendar: string; count: number };

    const url = decodeURIComponent(String(spy.mock.calls.at(-1)?.[0]));
    expect(url).toContain("/me/calendars/fam-1/calendarView");
    expect(url).toContain("startDateTime=2027-09-01T00:00:00-07:00");
    expect(url).toContain("endDateTime=2027-10-01T00:00:00-07:00");
    expect(data.calendar).toBe("family");
    expect(data.count).toBe(1);
  });

  it("follows the OData key path Graph returns for a wide family query", async () => {
    const fixture = JSON.parse(readFileSync(new URL("./fixtures/graph-calendar-continuation.json", import.meta.url), "utf8"));
    const next = fixture["@odata.nextLink"];
    const calendars = JSON.stringify({ value: [DEFAULT_CALENDAR, { name: "Your Family", id: fixture.calendarId }] });
    const spy = mockHttpsSeq(
      [TOKEN, 200], [calendars, 200],
      [JSON.stringify({ value: [], "@odata.nextLink": next }), 200], [EVENTS, 200],
    );
    const { api } = await loadPlugin();
    const data = resultText(await api.tools["m365_calendars_query_events"].execute("id", {
      calendar: "family", after: "2026-01-01", before: "2027-02-28",
    })) as { count: number };
    const first = decodeURIComponent(String(spy.mock.calls.at(-2)?.[0]));
    expect(first).toContain("startDateTime=2026-01-01T00:00:00-08:00");
    expect(first).toContain("endDateTime=2027-03-01T00:00:00-08:00");
    expect(spy.mock.calls.at(-1)?.[0]).toBe(next);
    expect(spy.mock.calls.at(-1)?.[1]).toMatchObject({
      headers: { Prefer: 'outlook.timezone="America/Los_Angeles"' },
    });
    expect(data.count).toBe(1);
  });

  it("rejects a continuation for a calendar whose ID differs only in case", async () => {
    const calendars = JSON.stringify({ value: [DEFAULT_CALENDAR, { name: "Your Family", id: "ABCd" }] });
    const next = "https://graph.microsoft.com/v1.0/me/calendars('ABCD')/calendarView?$skiptoken=next";
    const spy = mockHttpsSeq(
      [TOKEN, 200], [calendars, 200], [JSON.stringify({ value: [], "@odata.nextLink": next }), 200],
    );
    const { api } = await loadPlugin();
    const result = resultText(await api.tools.m365_calendars_query_events.execute("id", {
      calendar: "family", after: "2026-01-01", before: "2027-02-28",
    }));
    expect(result.error).toContain("invalid calendar continuation link");
    expect(spy).toHaveBeenCalledTimes(3);
  });

  it.each([
    "https://example.invalid/v1.0/me/calendars/cal-1/calendarView?$skiptoken=next",
    "https://graph.microsoft.com/v1.0/me/events?$skiptoken=next",
    "https://graph.microsoft.com/v1.0/me/calendars/cal-1/calendarView?$skiptoken=next#",
  ])("rejects an unsafe calendar continuation %s before requesting it", async (next) => {
    const spy = mockHttpsSeq([TOKEN, 200], [CALENDARS, 200], [JSON.stringify({ value: [], "@odata.nextLink": next }), 200]);
    const { api } = await loadPlugin();
    const result = resultText(await api.tools.m365_calendars_query_events.execute("id", { after: "2027-02-01" }));
    expect(result.error).toContain("invalid calendar continuation link");
    expect(spy).toHaveBeenCalledTimes(3);
  });

  it("rejects a calendar continuation cycle", async () => {
    const next = "https://graph.microsoft.com/v1.0/me/calendars/cal-1/calendarView?$skiptoken=next";
    const page = JSON.stringify({ value: [], "@odata.nextLink": next });
    const spy = mockHttpsSeq([TOKEN, 200], [CALENDARS, 200], [page, 200], [page, 200]);
    const { api } = await loadPlugin();
    const result = resultText(await api.tools.m365_calendars_query_events.execute("id", { after: "2027-02-01" }));
    expect(result.error).toContain("repeated a calendar continuation link");
    expect(spy).toHaveBeenCalledTimes(4);
  });

  it("stops after 50 calendar pages even when every continuation is unique", async () => {
    const pages = Array.from({ length: 50 }, (_, index): [string, number] => [
      JSON.stringify({ value: [], "@odata.nextLink": `https://graph.microsoft.com/v1.0/me/calendars/cal-1/calendarView?$skiptoken=${index}` }),
      200,
    ]);
    const spy = mockHttpsSeq([TOKEN, 200], [CALENDARS, 200], ...pages);
    const { api } = await loadPlugin();
    const result = resultText(await api.tools.m365_calendars_query_events.execute("id", { after: "2027-02-01" }));
    expect(result.error).toContain("50-page limit");
    expect(spy).toHaveBeenCalledTimes(52);
  });

  it("uses the Pacific offset at each boundary of a DST-spanning range", async () => {
    const spy = mockHttpsSeq([TOKEN, 200], [CALENDARS, 200], [EVENTS, 200]);
    const { api } = await loadPlugin();
    await api.tools.m365_calendars_query_events.execute("id", { after: "2027-03-14", before: "2027-03-14" });
    const { searchParams } = new URL(String(spy.mock.calls.at(-1)?.[0]));
    expect(searchParams.get("startDateTime")).toBe("2027-03-14T00:00:00-08:00");
    expect(searchParams.get("endDateTime")).toBe("2027-03-15T00:00:00-07:00");
  });

  it.each([
    [{ after: "2027-02-30" }, "YYYY-MM-DD"],
    [{ after: "" }, "YYYY-MM-DD"],
    [{ before: "2027-2-01" }, "YYYY-MM-DD"],
    [{ after: "2027-03-02", before: "2027-03-01" }, "before must be on or after after"],
  ])("rejects invalid date bounds %j without Graph requests", async (args, error) => {
    const spy = mockHttpsSeq();
    const { api } = await loadPlugin();
    const result = resultText(await api.tools.m365_calendars_query_events.execute("id", args));
    expect(result.error).toContain(error);
    expect(spy).not.toHaveBeenCalled();
  });

  it.each([
    [429, "{}", "HTTP 429"],
    [200, "{}", "did not return a calendar page"],
  ])("reports calendar page failures with HTTP status %i", async (status, body, error) => {
    mockHttpsSeq([TOKEN, 200], [CALENDARS, 200], ...Array(status === 429 ? 3 : 1).fill([body, status]));
    const { api } = await loadPlugin();
    const result = resultText(await api.tools.m365_calendars_query_events.execute("id", { after: "2027-02-01" }));
    expect(result.error).toContain(error);
  });

  it("hides unrelated calendars when the requested one is missing", async () => {
    const unknownCals = JSON.stringify({ value: [{ name: "Work", id: "w-1", isDefaultCalendar: true }] });
    mockHttpsSeq([TOKEN, 200], [unknownCals, 200]);
    const { api } = await loadPlugin();
    const data = resultText(await api.tools["m365_calendars_query_events"].execute("id", {
      calendar: "family", after: "2027-09-01",
    })) as { error: string };
    expect(data.error).toContain("not found");
    expect(data.error).not.toContain("work");
  });

  it("filters a date-range result by attendee", async () => {
    mockHttpsSeq([TOKEN, 200], [CALENDARS, 200], [EVENTS, 200]);
    const { api } = await loadPlugin();
    const data = resultText(await api.tools["m365_calendars_query_events"].execute("id", {
      after: "2026-05-01", before: "2026-05-03", attendee: "nobody@test.com",
    })) as { count: number };
    expect(data.count).toBe(0);
  });
});

// ---------------------------------------------------------------------------
// Tasks: m365_tasks_list_task_lists / m365_tasks_list / m365_tasks_create
// ---------------------------------------------------------------------------

describe("outlook tasks", () => {
  it("lists task lists", async () => {
    mockHttpsSeq([TOKEN, 200], [TASK_LISTS, 200]);
    const { api } = await loadPlugin();
    const data = resultText(await api.tools["m365_tasks_list_task_lists"].execute("id", {})) as { count: number };
    expect(data.count).toBe(2);
  });

  it("lists tasks", async () => {
    mockHttpsSeq([TOKEN, 200], [TASK_LISTS, 200], [TASKS, 200]);
    const { api } = await loadPlugin();
    const data = resultText(await api.tools["m365_tasks_list"].execute("id", { task_list: "Tasks" })) as { count: number; tasks: Array<Record<string, unknown>> };
    expect(data.count).toBe(1);
    expect(data.tasks[0].title).toBe("Pay rent");
  });

  it("creates a task", async () => {
    mockHttpsSeq([TOKEN, 200], [TASK_LISTS, 200], [TASK_CREATED, 201]);
    const { api } = await loadPlugin();
    const data = resultText(await api.tools["m365_tasks_create"].execute("id", {
      title: "Buy milk",
      notes: "Whole milk",
      importance: "high",
      due: "2026-05-03T00:00:00",
    })) as Record<string, unknown>;
    expect(data.ok).toBe(true);
    expect((data.task as Record<string, unknown>).title).toBe("Buy milk");
  });

  it("updates a task", async () => {
    const updated = JSON.stringify({
      id: "task-1",
      title: "Pay rent",
      status: "completed",
      importance: "high",
      createdDateTime: "2026-05-02T08:00:00Z",
      lastModifiedDateTime: "2026-05-02T08:15:00Z",
      body: { contentType: "text", content: "May rent" },
    });
    mockHttpsSeq([TOKEN, 200], [TASK_LISTS, 200], [updated, 200]);
    const { api } = await loadPlugin();
    const data = resultText(await api.tools["m365_tasks_update"].execute("id", {
      task_id: "task-1",
      task_list: "Tasks",
      status: "completed",
    })) as Record<string, unknown>;
    expect(data.ok).toBe(true);
  });

  it("completes a task", async () => {
    const updated = JSON.stringify({
      id: "task-1",
      title: "Pay rent",
      status: "completed",
      importance: "normal",
      createdDateTime: "2026-05-02T08:00:00Z",
      lastModifiedDateTime: "2026-05-02T08:15:00Z",
      body: { contentType: "text", content: "May rent" },
    });
    mockHttpsSeq([TOKEN, 200], [TASK_LISTS, 200], [updated, 200]);
    const { api } = await loadPlugin();
    const data = resultText(await api.tools["m365_tasks_complete"].execute("id", {
      task_id: "task-1",
      task_list: "Tasks",
    })) as Record<string, unknown>;
    expect(data.ok).toBe(true);
  });

  it("deletes a task", async () => {
    mockHttpsSeq([TOKEN, 200], [TASK_LISTS, 200], ["", 204]);
    const { api } = await loadPlugin();
    const data = resultText(await api.tools["m365_tasks_delete"].execute("id", {
      task_id: "task-1",
      task_list: "Tasks",
    })) as Record<string, unknown>;
    expect(data.ok).toBe(true);
  });
});

it("escapes calendar IDs and confines the exact UID filter to one parameter", async () => {
  const uid = "a'&$expand=attachments#";
  const spy = mockHttpsSeq([TOKEN, 200], [JSON.stringify({ value: [{ id: "a/b?", name: "Calendar", isDefaultCalendar: true }] }), 200], [EVENTS, 200]);
  const { api } = await loadPlugin();
  await api.tools.m365_calendars_query_events.execute("id", { calendar: "personal", uid });
  const url = new URL(String(spy.mock.calls[2][0]));
  expect(url.pathname).toContain("/calendars/a%2Fb%3F/events");
  expect([...url.searchParams]).toEqual([["$filter", "iCalUId eq 'a''&$expand=attachments#'"]]);
});

it.each([{ task_id: ".." }, { task_id: "task", task_list: "missing" }])(
  "refuses to delete on an unsafe task or unknown list %j", async params => {
    const spy = mockHttpsSeq([TOKEN, 200], [TASK_LISTS, 200]);
    const { api } = await loadPlugin();
    expect(resultText(await api.tools.m365_tasks_delete.execute("id", params)).error).toMatch(/dot segments|not found/);
    expect(spy).toHaveBeenCalledTimes(2);
  },
);

it("keeps invalid private state out of tool errors", async () => {
  mkdirSync(dirname(directTokenStatePath), { recursive: true });
  writeFileSync(directTokenStatePath, "private-token");
  const { api } = await loadPlugin();
  const result = resultText(await api.tools.m365_mail_list_inbox.execute("id", {}));
  expect(result.error).toContain("direct-token state");
  expect(result.error).not.toContain("private-token");
});

it("restricts the token file without changing permissions on an existing parent", async () => {
  mkdirSync(scratch, { recursive: true, mode: 0o755 });
  const mode = statSync(scratch).mode;
  mockHttpsSeq([TOKEN, 200], [MESSAGES, 200]);
  const { api } = await loadPlugin();
  await api.tools.m365_mail_list_inbox.execute("id", {});
  expect(statSync(scratch).mode).toBe(mode);
  if (process.platform !== "win32") expect(statSync(directTokenStatePath).mode & 0o777).toBe(0o600);
});

it("bounds outgoing JSON even without attachments", async () => {
  const spy = mockHttpsSeq([TOKEN, 200]);
  const { api } = await loadPlugin();
  const result = resultText(await api.tools.m365_mail_send.execute("id", {
    to: "recipient@example.invalid", subject: "size", body: "x".repeat(8 * 1024 * 1024),
  }));
  expect(result.error).toContain("8 MiB");
  expect(spy).toHaveBeenCalledOnce();
});
