import { describe, it, expect, vi, afterEach, beforeEach } from "vitest";
import https from "node:https";
import { writeFile } from "node:fs/promises";
import { EventEmitter } from "node:events";
import { chmodSync, linkSync, mkdirSync, mkdtempSync, readdirSync, readFileSync, rmSync, symlinkSync, writeFileSync } from "node:fs";
import { resolve } from "node:path";
import { issueReference } from "../src/local-file.js";

vi.mock("node:fs/promises", async importOriginal => {
  const actual = await importOriginal<typeof import("node:fs/promises")>();
  return { ...actual, writeFile: vi.fn(actual.writeFile) };
});

// Calendar access control: tools are registered as factories and receive the
// trusted OpenClaw tool context; config.access.calendars gates each calendar.

const scratch = resolve("tests", ".test-state-access");
let seq = 0;

beforeEach(() => {
  delete process.env.M365_TOKEN_BROKER_URL;
  delete process.env.M365_TOKEN_BROKER_SECRET;
  delete process.env.M365_FEATURES;
  process.env.M365_CLIENT_ID = "cid";
  process.env.M365_CLIENT_SECRET = "csec";
  process.env.M365_REFRESH_TOKEN = `acl-rtoken-${seq++}`;
  process.env.M365_TENANT = "consumers";
  process.env.M365_DIRECT_TOKEN_STATE_PATH = resolve(scratch, `direct-${seq}.json`);
});

afterEach(() => {
  vi.restoreAllMocks();
  rmSync(scratch, { recursive: true, force: true });
});

function mockHttpsSeq(...responses: Array<[string, number]>) {
  const spy = vi.spyOn(https, "request").mockImplementation(() => { throw new Error("Unexpected network request"); });
  for (const [body, status] of responses) {
    const res = new EventEmitter() as NodeJS.EventEmitter & { statusCode: number; resume: () => void };
    res.statusCode = status;
    res.resume = () => {};
    const req = new EventEmitter() as NodeJS.EventEmitter & { destroy: () => void; end: () => void; write: () => void };
    req.destroy = vi.fn(); req.end = vi.fn(); req.write = vi.fn();
    spy.mockImplementationOnce((_url, _opts, cb) => {
      if (cb) cb(res as Parameters<typeof cb>[0]);
      setTimeout(() => { res.emit("data", Buffer.from(body)); res.emit("end"); }, 0);
      return req as unknown as ReturnType<typeof https.request>;
    });
  }
  return spy;
}

type Concrete = { name: string; execute: (id: string, params: Record<string, unknown>) => Promise<unknown> };
type Factory = ((ctx?: Record<string, unknown>) => Concrete) & Concrete;

async function loadPlugin(pluginConfig: Record<string, unknown>) {
  const { createEntry } = await import("../src/index.js");
  const tools: Record<string, Factory> = {};
  const opts: Record<string, unknown> = {};
  createEntry().register({
    pluginConfig,
    registerTool(t: unknown, o?: { name?: string }) {
      const f = t as Factory;
      tools[f.name] = f;
      opts[f.name] = o;
    },
  });
  return { tools, opts };
}

const text = (r: unknown) => JSON.parse((r as { content: Array<{ text: string }> }).content[0].text);

const TOKEN = JSON.stringify({ access_token: "test-token" });
const CALENDARS = JSON.stringify({ value: [{ name: "Calendar", id: "cal-1" }, { name: "Your Family", id: "fam-1" }, { name: "Birthdays", id: "bday-1" }] });
const EVENTS = JSON.stringify({ value: [{ id: "evt1", subject: "Standup", start: { dateTime: "2026-05-03T17:00:00Z" }, end: { dateTime: "2026-05-03T17:30:00Z" } }] });

const accessGroups = {
  trusted: { type: "message.senders", members: { imessage: ["+14255550100"] } },
};
const ACCESS = {
  calendars: {
    family: { read: ["*"], write: ["*"] },
    personal: { read: [{ agent: "main" }, { sender: "trusted" }], write: [{ agent: "main" }] },
  },
};

const main = { agentId: "main" };
const family = { agentId: "family", config: { accessGroups } };
const familyTrusted = { agentId: "family", messageChannel: "imessage", requesterSenderId: "+14255550100", config: { accessGroups } };

describe("registration", () => {
  it("forwards the tool name through the feature filter", async () => {
    const { tools, opts } = await loadPlugin({});
    expect(typeof tools.m365_calendars_fetch).toBe("function");
    expect(opts.m365_calendars_fetch).toEqual({ name: "m365_calendars_fetch" });
  });
});

describe("without an access block", () => {
  it("allows every calendar to every caller", async () => {
    mockHttpsSeq([TOKEN, 200], [CALENDARS, 200], [EVENTS, 200], [EVENTS, 200]);
    const { tools } = await loadPlugin({});
    const data = text(await tools.m365_calendars_fetch(family).execute("id", { calendar: "all" }));
    expect(Object.keys(data).sort()).toEqual(["family", "personal"]);
  });

  it("does not look up the event calendar before update/delete", async () => {
    const spy = mockHttpsSeq([TOKEN, 200], ["", 204]);
    const { tools } = await loadPlugin({ allowCalendarDeletion: true });
    const data = text(await tools.m365_calendars_delete_event(family).execute("id", { event_id: "evt1", confirm_event_id: "evt1" }));
    expect(data.success).toBe(true);
    expect(spy.mock.calls.map((c) => String(c[0]))).not.toContainEqual(expect.stringContaining("/calendar?"));
  });
});

describe("m365_calendars_fetch", () => {
  it("denies a calendar the caller may not read, without calling Graph", async () => {
    const spy = mockHttpsSeq();
    const { tools } = await loadPlugin({ access: ACCESS });
    const data = text(await tools.m365_calendars_fetch(family).execute("id", { calendar: "personal" }));
    expect(data).toEqual({ error: 'Access denied: agent "family" (no sender) may not read calendar "personal"' });
    expect(spy).not.toHaveBeenCalled();
  });

  it("'all' returns only the readable calendars", async () => {
    const spy = mockHttpsSeq([TOKEN, 200], [CALENDARS, 200], [EVENTS, 200]);
    const { tools } = await loadPlugin({ access: ACCESS });
    const data = text(await tools.m365_calendars_fetch(family).execute("id", { calendar: "all" }));
    expect(data.family.count).toBe(1);
    expect(data.personal).toBeUndefined();
    expect(data.omitted_calendars).toEqual(["personal"]);
    expect(String(spy.mock.calls[2][0])).toContain("/me/calendars/fam-1/calendarView");
  });

  it("'all' errors only when nothing is readable", async () => {
    const { tools } = await loadPlugin({ access: { calendars: {} } });
    const data = text(await tools.m365_calendars_fetch(main).execute("id", {}));
    expect(data.error).toContain('may not read calendar "personal"');
    expect(data.error).toContain('may not read calendar "family"');
  });

  it("allows by sender group", async () => {
    mockHttpsSeq([TOKEN, 200], [CALENDARS, 200], [EVENTS, 200]);
    const { tools } = await loadPlugin({ access: ACCESS });
    const data = text(await tools.m365_calendars_fetch(familyTrusted).execute("id", { calendar: "personal" }));
    expect(data.personal.count).toBe(1);
  });

  it("the standalone/static execute (no context) is treated as a senderless, agentless caller", async () => {
    const { tools } = await loadPlugin({ access: ACCESS });
    const data = text(await tools.m365_calendars_fetch.execute("id", { calendar: "personal" }));
    expect(data.error).toBe('Access denied: unknown agent (no sender) may not read calendar "personal"');
  });
});

describe("m365_calendars_query_events", () => {
  it("treats a missing calendar as the personal (default) calendar", async () => {
    const { tools } = await loadPlugin({ access: ACCESS });
    const data = text(await tools.m365_calendars_query_events(family).execute("id", { text: "x" }));
    expect(data.error).toContain('read calendar "personal"');
  });

  it("checks uid lookups too, and scopes them to the named calendar", async () => {
    const { tools } = await loadPlugin({ access: ACCESS });
    expect(text(await tools.m365_calendars_query_events(family).execute("id", { uid: "u1" })).error).toContain("Access denied");

    const spy = mockHttpsSeq([TOKEN, 200], [CALENDARS, 200], [EVENTS, 200]);
    const data = text(await tools.m365_calendars_query_events(family).execute("id", { uid: "u1", calendar: "family" }));
    expect(data.events).toHaveLength(1);
    expect(String(spy.mock.calls[2][0])).toContain("/me/calendars/fam-1/events?$filter=iCalUId");
  });
});

describe("writes", () => {
  it("m365_calendars_create_event defaults to personal and requires write", async () => {
    const { tools } = await loadPlugin({ access: ACCESS });
    const data = text(await tools.m365_calendars_create_event(familyTrusted).execute("id", { subject: "x", start: "2026-08-01T10:00" }));
    expect(data.error).toBe('Access denied: agent "family" / sender +14255550100 may not write calendar "personal"');
  });

  it("m365_calendars_create_event on family is allowed for anyone", async () => {
    const created = { id: "evt-new", subject: "x", start: { dateTime: "2026-08-01T17:00:00Z" } };
    mockHttpsSeq([TOKEN, 200], [CALENDARS, 200], [JSON.stringify(created), 201]);
    const { tools } = await loadPlugin({ access: ACCESS });
    const data = text(await tools.m365_calendars_create_event(family).execute("id", { subject: "x", start: "2026-08-01T10:00", calendar: "family" }));
    expect(data.success).toBe(true);
  });

  it("m365_calendars_create_meeting requires write on personal", async () => {
    const { tools } = await loadPlugin({ access: ACCESS });
    const data = text(await tools.m365_calendars_create_meeting(family).execute("id", { to: "a@b.c", subject: "x", start: "2026-08-01T10:00" }));
    expect(data.error).toContain('write calendar "personal"');
  });

  it("update/delete look up the event's calendar and deny personal events for other agents", async () => {
    const spy = mockHttpsSeq([TOKEN, 200], [JSON.stringify({ id: "cal-1", name: "Calendar" }), 200], [CALENDARS, 200]);
    const { tools } = await loadPlugin({ access: ACCESS, allowCalendarDeletion: true });
    const data = text(await tools.m365_calendars_delete_event(family).execute("id", { event_id: "evt1", confirm_event_id: "evt1" }));
    expect(data.error).toBe('Access denied: agent "family" (no sender) may not write calendar "personal"');
    expect(String(spy.mock.calls[1][0])).toContain("/me/events/evt1/calendar?$select=id,name");
    // No DELETE was issued.
    expect(spy).toHaveBeenCalledTimes(3);
  });

  it("update/delete allow family events", async () => {
    mockHttpsSeq([TOKEN, 200], [JSON.stringify({ id: "fam-1", name: "Your Family" }), 200], [CALENDARS, 200], ["", 204]);
    const { tools } = await loadPlugin({ access: ACCESS, allowCalendarDeletion: true });
    const data = text(await tools.m365_calendars_delete_event(family).execute("id", { event_id: "evt2", confirm_event_id: "evt2" }));
    expect(data.success).toBe(true);
  });

  it("update/delete deny events on unlisted calendars", async () => {
    mockHttpsSeq([TOKEN, 200], [JSON.stringify({ id: "bday-1", name: "Birthdays" }), 200], [CALENDARS, 200]);
    const { tools } = await loadPlugin({ access: ACCESS });
    const data = text(await tools.m365_calendars_update_event(main).execute("id", { event_id: "evt3", subject: "y" }));
    expect(data.error).toBe('Access denied: agent "main" (no sender) may not write calendar "other:Birthdays"');
  });

  it("update/delete deny when the event cannot be resolved", async () => {
    mockHttpsSeq([TOKEN, 200], [JSON.stringify({ error: { message: "The specified object was not found in the store." } }), 404]);
    const { tools } = await loadPlugin({ access: ACCESS });
    const data = text(await tools.m365_calendars_update_event(main).execute("id", { event_id: "nope", subject: "y" }));
    expect(data.error).toContain("HTTP 404");
    expect(data.error).not.toContain("nope");
  });
});

describe("mapped broker accounts", () => {
  it("isolates default and mapped outbound grants and download roots before requesting a token", async () => {
    const base = resolve("tests", "account-transfer-fixture");
    const workspaceDir = resolve(base, "workspace");
    const paths = (id: string) => ({
      sendRoot: resolve(base, id, "send"),
      approvalDirectory: resolve(base, id, "approvals"),
      downloadRoot: resolve(base, id, "download"),
    });
    const primary = paths("primary");
    const other = paths("other");
    const features = ["Mail.Send", "Files.Read"];
    const setup = (localTransfers?: object, defaultRoots = primary) => loadPlugin({
      defaultAgents: ["main"], features, localTransfers: defaultRoots,
      tokenBrokerUrl: "https://first.example.invalid/token", tokenBrokerSecret: "first-test",
      accounts: {
        second: { agents: ["second"], features, localTransfers,
          tokenBrokerUrl: "https://second.example.invalid/token", tokenBrokerSecret: "second-test" },
      },
    });
    const to = "reader@example.invalid";
    const host = { agentId: "second", workspaceDir };
    const file = "sample.txt";
    const approve = (account: string, agent: string, paths: typeof primary) => issueReference({
      account, agent, action: "send", root: paths.sendRoot, approvalDirectory: paths.approvalDirectory,
      file, destination: { to: [to], cc: [] },
    });
    const params = (ref: string) => ({ to, body: "body", subject: "subject", attachment: [ref] });
    try {
      for (const dir of [workspaceDir, ...Object.values(primary), ...Object.values(other)]) {
        mkdirSync(dir, { recursive: true, mode: 0o700 });
      }
      writeFileSync(resolve(primary.sendRoot, file), "first");
      writeFileSync(resolve(other.sendRoot, file), "second");
      const first = await approve("default", "main", primary);
      const second = await approve("accounts.second", "second", other);
      const request = mockHttpsSeq([TOKEN, 200], ["", 202], [TOKEN, 200],
        [JSON.stringify({ id: "drive-id", name: file, size: 5, file: {} }), 200], ["hello", 200]);
      const missing = (await setup()).tools;
      expect(text(await missing.m365_mail_send(host).execute("id", params(first))).error).toContain("disabled");
      const shared = (await setup({ ...other, downloadRoot: primary.downloadRoot })).tools;
      const download = { item_id: "drive-id", output_path: file };
      const workspaceRoots = { ...primary, downloadRoot: "scratch/onedrive" };
      const isolated = (await setup(undefined, workspaceRoots)).tools;
      expect(text(await isolated.m365_files_download(host).execute("id", download)).error).toContain("disabled");
      mkdirSync(resolve(workspaceDir, "scratch"), { mode: 0o700 });
      const nested = (await setup({ downloadRoot: "scratch" }, workspaceRoots)).tools;
      expect(text(await nested.m365_files_download(host).execute("id", download)).error).toContain("disjoint");
      expect(text(await shared.m365_files_download(host).execute("id", download)).error).toContain("disjoint");
      const broken = (await setup({ sendRoot: resolve(base, "private-missing") })).tools;
      const failure = text(await broken.m365_files_download({ ...main, workspaceDir }).execute("id", download));
      expect(failure.error).toContain("path unavailable");
      expect(failure.error).not.toContain(base);
      // The default account's workspace folder doesn't exist for the mapped agent.
      const { tools } = await setup(other, workspaceRoots);
      expect(text(await tools.m365_mail_send(host).execute("id", params(first))).error).toContain("reference");
      expect(text(await tools.m365_mail_send({ ...main, workspaceDir }).execute("id", params(second))).error).toContain("reference");
      for (const output_path of [resolve(primary.downloadRoot, file), "../../primary/download/sample.txt"]) {
        expect(text(await tools.m365_files_download(host).execute("id", { ...download, output_path })).error).toBeTruthy();
      }
      expect(request).not.toHaveBeenCalled();
      expect(text(await tools.m365_mail_send(host).execute("id", params(second))).ok).toBe(true);
      expect(text(await tools.m365_files_download(host).execute("id", download)).ok).toBe(true);
      expect(readFileSync(resolve(other.downloadRoot, file), "utf8")).toBe("hello");
      expect(readdirSync(primary.downloadRoot)).toEqual([]);
      expect(String(request.mock.calls[0][0])).toBe("https://second.example.invalid/token");
    } finally {
      rmSync(base, { recursive: true, force: true });
    }
  });

  it("searches the default and mapped mailboxes with the same query and separate broker tokens", async () => {
    const mainBroker = "https://main.example/token";
    const partnerBroker = "https://partner.example/token";
    const { tools } = await loadPlugin({
      tokenBrokerUrl: mainBroker,
      tokenBrokerSecret: "main-secret",
      features: ["Mail.Read"],
      defaultAgents: ["main"],
      accounts: {
        partner: {
          agents: ["partner"],
          tokenBrokerUrl: partnerBroker,
          tokenBrokerSecret: "partner-secret",
          features: ["Mail.Read"],
        },
      },
    });
    const request = mockHttpsSeq(
      ['{"access_token":"main-token"}', 200],
      ['{"value":[{"subject":"Main invoice"}]}', 200],
      ['{"access_token":"partner-token"}', 200],
      ['{"value":[{"subject":"Partner invoice"}]}', 200],
    );
    const params = { query: "invoice", subject: "invoice" };
    const mainResult = text(await tools.m365_mail_search(main).execute("id", params));
    const partnerResult = text(await tools.m365_mail_search({ agentId: "partner" }).execute("id", params));
    expect(mainResult.messages.map((message: { subject: string }) => message.subject)).toEqual(["Main invoice"]);
    expect(partnerResult.messages.map((message: { subject: string }) => message.subject)).toEqual(["Partner invoice"]);

    const urls = request.mock.calls.map(call => String(call[0]));
    expect([urls[0], urls[2]]).toEqual([mainBroker, partnerBroker]);
    expect(urls[1]).toBe(urls[3]);
    expect(new URL(urls[1]).searchParams.has("$search")).toBe(true);
    expect(request.mock.calls.map(call => (call[1] as https.RequestOptions).headers)).toEqual([
      expect.objectContaining({ Authorization: "Bearer main-secret" }),
      expect.objectContaining({ Authorization: "Bearer main-token" }),
      expect.objectContaining({ Authorization: "Bearer partner-secret" }),
      expect.objectContaining({ Authorization: "Bearer partner-token" }),
    ]);
  });

  it("requires trusted identity and refuses disabled or shared-account routes before Graph", async () => {
    const request = vi.spyOn(https, "request");
    const { tools } = await loadPlugin({
      tokenBrokerUrl: "http://127.0.0.1:18790/token",
      tokenBrokerSecret: "legacy",
      features: ["Mail.ReadWrite", "Mail.Send", "Files.Read"],
      defaultAgents: ["main"],
      accounts: {
        second: {
          agents: ["second"],
          tokenBrokerUrl: "http://127.0.0.1:18790/token/second",
          tokenBrokerSecret: "separate",
          features: ["Mail.ReadWrite", "Calendars.ReadWrite"],
        },
        invalid: {
          agents: ["invalid"],
          tokenBrokerUrl: "http://127.0.0.1:18790/token/invalid",
          tokenBrokerSecret: "legacy",
          features: ["Mail.ReadWrite"],
        },
      },
    });
    expect(text(await tools.m365_mail_list_inbox!.execute("1", {})).error).toMatch(/authenticated agent/);
    expect(text(await tools.m365_mail_send!({ agentId: "second" }).execute("1", {})).error).toMatch(/unavailable/);
    expect(text(await tools.m365_files_list!({ agentId: "second" }).execute("1", {})).error).toMatch(/unavailable/);
    expect(text(await tools.m365_mail_search_store!({ agentId: "second" }).execute("1", {})).error).toMatch(/unavailable/);
    expect(text(await tools.m365_calendars_create_meeting!({ agentId: "second" }).execute("1", {})).error).toMatch(/unavailable/);
    expect(text(await tools.m365_mail_list_inbox!({ agentId: "invalid" }).execute("1", {})).error).toMatch(/shares default/);
    expect(text(await tools.m365_mail_list_inbox!({ agentId: "unmapped" }).execute("1", {})).error).toMatch(/no Microsoft 365 account assignment/);
    expect(text(await tools.m365_mail_search_store!({ agentId: "main" }).execute("1", {})).error).toMatch(/Mail store is not configured/);
    expect(request).not.toHaveBeenCalled();
  });
});

describe("calendar deletion safeguards", () => {
  const args = { event_id: "evt1", confirm_event_id: "evt1" };

  it("requires account opt-in before contacting Graph", async () => {
    const spy = mockHttpsSeq();
    const { tools } = await loadPlugin({});
    const result = text(await tools.m365_calendars_delete_event(family).execute("id", args));
    expect(result.error).toContain("disabled for this account");
    expect(spy).not.toHaveBeenCalled();
  });

  it("parses the standalone CLI's explicit true opt-in", async () => {
    const spy = mockHttpsSeq([TOKEN, 200], ["", 204]);
    const disabled = await loadPlugin({ allowCalendarDeletion: "false" });
    const denied = text(await disabled.tools.m365_calendars_delete_event(family).execute("id", args));
    expect(denied.error).toContain("disabled for this account");
    expect(spy).not.toHaveBeenCalled();

    const enabled = await loadPlugin({ allowCalendarDeletion: "true" });
    const result = text(await enabled.tools.m365_calendars_delete_event(family).execute("id", args));
    expect(result.success).toBe(true);
  });

  it("requires the exact confirmation and a single event ID", async () => {
    const spy = mockHttpsSeq();
    const { tools } = await loadPlugin({ allowCalendarDeletion: true });
    const mismatch = text(await tools.m365_calendars_delete_event(family).execute("id", {
      ...args,
      confirm_event_id: "evt2",
    }));
    expect(mismatch.error).toContain("Confirm the target");
    const invalid = text(await tools.m365_calendars_delete_event(family).execute("id", {
      event_id: "invalid event id",
      confirm_event_id: "invalid event id",
    }));
    expect(invalid.error).toContain("single Microsoft Graph event ID");
    expect(spy).not.toHaveBeenCalled();
  });

  it("also applies the opt-in to cancellation via update", async () => {
    const spy = mockHttpsSeq();
    const { tools } = await loadPlugin({});
    const result = text(await tools.m365_calendars_update_event(family).execute("id", {
      ...args,
      status: "cancelled",
    }));
    expect(result.error).toContain("disabled for this account");
    expect(spy).not.toHaveBeenCalled();
  });
});

describe("Outlook attachment storage", () => {
  const directory = resolve(scratch, "attachments");

  it("requires configuration and refuses a caller-chosen destination", async () => {
    const spy = mockHttpsSeq();
    const unconfigured = await loadPlugin({});
    const missing = text(await unconfigured.tools.m365_mail_save_attachments(family).execute("id", {
      message_id: "msg1",
    }));
    expect(missing.error).toContain("Set attachmentSaveDirectory");

    const configured = await loadPlugin({ attachmentSaveDirectory: directory });
    const outside = text(await configured.tools.m365_mail_save_attachments(family).execute("id", {
      message_id: "msg1",
      output_dir: scratch,
    }));
    expect(outside.error).toContain("output_dir must match");
    expect(spy).not.toHaveBeenCalled();
  });

  function attachmentResponse(names: string[]) {
    return JSON.stringify({ value: names.map(name => ({
      name, id: name, size: 14,
      contentType: "image/png",
    })) });
  }

  it("saves new files without overwriting existing files", async () => {
    mkdirSync(directory, { recursive: true, mode: 0o700 });
    writeFileSync(resolve(directory, "existing.png"), "existing");
    mockHttpsSeq([TOKEN, 200], [attachmentResponse(["existing.png", "fresh.png"]), 200], ["new attachment", 200]);
    const { tools } = await loadPlugin({ attachmentSaveDirectory: directory });
    const result = text(await tools.m365_mail_save_attachments(family).execute("id", { message_id: "msg1" }));

    expect(result.count).toBe(1);
    expect(result.skipped_existing).toEqual(["existing.png"]);
    expect(readFileSync(resolve(directory, "existing.png"), "utf8")).toBe("existing");
    expect(readFileSync(resolve(directory, "fresh.png"), "utf8")).toBe("new attachment");
    expect(readdirSync(directory).sort()).toEqual(["existing.png", "fresh.png"]);
  });

  it("downloads only matching files within the size limits", async () => {
    mkdirSync(directory, { recursive: true, mode: 0o700 });
    const metadata = JSON.stringify({ value: [
      { id: "a", name: "huge.png", contentType: "image/png", size: 25 * 1024 * 1024 + 1 },
      { id: "b", name: "memo.txt", contentType: "text/plain", size: 1 },
      { id: "c/d", name: "ok.png", contentType: "image/png", size: 2 },
    ] });
    const spy = mockHttpsSeq([TOKEN, 200], [metadata, 200], ["ok", 200]);
    const { tools } = await loadPlugin({ attachmentSaveDirectory: directory });
    const result = text(await tools.m365_mail_save_attachments(family).execute("id", { message_id: "msg1" }));
    expect(result.warnings).toEqual([expect.stringContaining("huge.png because it exceeds the 25 MiB")]);
    expect(spy).toHaveBeenCalledTimes(3);
    expect(spy.mock.calls[1][0]).toContain("/attachments?$select=id,name,contentType,size,isInline");
    expect(spy.mock.calls[2][0]).toContain("/attachments/c%2Fd/$value");
    expect(readdirSync(directory)).toEqual(["ok.png"]);
  });

  it("charges actual bytes to the total even when metadata understates the size", async () => {
    mkdirSync(directory, { recursive: true, mode: 0o700 });
    const max = 25 * 1024 * 1024;
    const metadata = JSON.stringify({ value: [
      { id: "a", name: "first.png", contentType: "image/png", size: 1 },
      { id: "b", name: "second.png", contentType: "image/png", size: 1 },
      { id: "c", name: "last.png", contentType: "image/png", size: max },
    ] });
    const spy = mockHttpsSeq([TOKEN, 200], [metadata, 200], ["x".repeat(max), 200], ["y", 200]);
    const { tools } = await loadPlugin({ attachmentSaveDirectory: directory });
    const result = text(await tools.m365_mail_save_attachments(family).execute("id", { message_id: "msg1" }));
    expect(result.count).toBe(2);
    expect(result.warnings).toEqual([expect.stringContaining("50 MiB total")]);
    expect(spy).toHaveBeenCalledTimes(4);
  });

  it("stops after 20 downloads", async () => {
    mkdirSync(directory, { recursive: true, mode: 0o700 });
    const names = Array.from({ length: 21 }, (_, i) => i + ".png");
    const spy = mockHttpsSeq([TOKEN, 200], [attachmentResponse(names), 200],
      ...names.map((): [string, number] => ["new attachment", 200]));
    const { tools } = await loadPlugin({ attachmentSaveDirectory: directory });
    const result = text(await tools.m365_mail_save_attachments(family).execute("id", { message_id: "msg1" }));
    expect(result.count).toBe(20);
    expect(spy).toHaveBeenCalledTimes(22);
  });

  it("removes a partially written staging file on failure", async () => {
    mkdirSync(directory, { recursive: true, mode: 0o700 });
    mockHttpsSeq([TOKEN, 200], [attachmentResponse(["fresh.png"]), 200], ["new attachment", 200]);
    const { tools } = await loadPlugin({ attachmentSaveDirectory: directory });
    vi.mocked(writeFile).mockImplementationOnce(async file => {
      writeFileSync(String(file), "partial");
      throw new Error("disk full");
    });
    const result = text(await tools.m365_mail_save_attachments(family).execute("id", { message_id: "msg1" }));
    expect(result.error).toContain("disk full");
    expect(readdirSync(directory)).toEqual([]);
  });

  it("skips a destination symlink without writing to its target", async (ctx) => {
    mkdirSync(directory, { recursive: true, mode: 0o700 });
    const target = resolve(scratch, "target.png");
    writeFileSync(target, "target");
    try {
      symlinkSync(target, resolve(directory, "linked.png"));
    } catch (error) {
      const code = (error as NodeJS.ErrnoException).code;
      if (code === "EPERM" || code === "ENOSYS" || code === "ENOTSUP") {
        ctx.skip("The test filesystem does not permit creating symlinks");
        return;
      }
      throw error;
    }
    mockHttpsSeq([TOKEN, 200], [attachmentResponse(["linked.png"]), 200]);
    const { tools } = await loadPlugin({ attachmentSaveDirectory: directory });
    const result = text(await tools.m365_mail_save_attachments(family).execute("id", { message_id: "msg1" }));

    expect(result.count).toBe(0);
    expect(result.skipped_existing).toEqual(["linked.png"]);
    expect(readFileSync(target, "utf8")).toBe("target");
  });
});

describe("opt-in mail report paths", () => {
  const sessionKey = "agent:main:imessage:direct:reviewer";
  const actor = {
    agentId: "main", sessionKey, messageChannel: "imessage", requesterSenderId: "reviewer@example.invalid",
    config: { accessGroups: { reviewer: { type: "message.senders", members: { imessage: ["reviewer@example.invalid"] } } } },
  };
  const features = ["Mail.ReadWrite", "Mail.Send", "Files.ReadWrite"];
  const params = (...attachment: string[]) => ({ to: "reader@example.invalid", subject: "Report", body: "See attached", attachment });
  let home: string, workspaceDir: string, state: string, reports: string, costs: string, finance: string;
  const costPeriod = "2026-01-05";
  const financePeriod = "2026-01-06";
  const policy = () => ({
    agent: "main", actions: ["draft", "send"], senderGroup: "reviewer", sessionKey,
    directories: [resolve(state, "published-reports/api-cost"), resolve(state, "published-reports/finance-snapshot")],
  });
  const host = (changes: Record<string, unknown> = {}) => ({ ...actor, workspaceDir, ...changes });

  beforeEach(() => {
    home = mkdtempSync(resolve("tests", "report-home-"));
    vi.stubEnv("HOME", home);
    vi.stubEnv("USERPROFILE", home);
    vi.stubEnv("OPENCLAW_STATE_DIR", "");
    workspaceDir = resolve(home, "agents/main");
    state = resolve(home, ".openclaw");
    reports = resolve(home, "shared/reports");
    costs = resolve(state, "published-reports/api-cost", costPeriod, costPeriod + ".pdf");
    finance = resolve(state, "published-reports/finance-snapshot", financePeriod, financePeriod + ".md");
    for (const dir of [workspaceDir, state, reports, ...[costs, finance].map(file => resolve(file, ".."))]) {
      mkdirSync(dir, { recursive: true, mode: 0o700 });
    }
    writeFileSync(costs, "synthetic weekly", { mode: 0o600 });
    writeFileSync(finance, "synthetic snapshot", { mode: 0o600 });
    writeFileSync(resolve(reports, "summary.pdf"), "synthetic summary");
  });

  afterEach(() => {
    vi.unstubAllEnvs();
    rmSync(home, { recursive: true, force: true });
  });

  it("checks isolation on all five renamed transfer tools before token or file access", async () => {
    const spy = mockHttpsSeq();
    const { tools } = await loadPlugin({
      features, defaultAgents: ["main"], attachmentSaveDirectory: reports,
      localTransfers: {
        sendRoot: reports, draftRoot: reports, uploadRoot: reports,
        downloadRoot: reports, approvalDirectory: reports,
      },
    });
    const ref = "1".repeat(64);
    const calls = {
      m365_mail_save_attachments: { message_id: "message" },
      m365_mail_save_draft: params(ref),
      m365_mail_send: params(ref),
      m365_files_upload: { file_ref: ref },
      m365_files_download: { item_id: "item", output_path: "report.pdf" },
    };
    for (const [name, input] of Object.entries(calls)) {
      expect(text(await tools[name](host()).execute("id", input)).error, name).toMatch(/disjoint/);
    }
    expect(spy).not.toHaveBeenCalled();
    expect(readdirSync(reports)).toEqual(["summary.pdf"]);
  });

  it.each([
    ["send", "m365_mail_send", "m365_mail_save_draft"],
    ["draft", "m365_mail_save_draft", "m365_mail_send"],
  ])("confines a %s-only publication grant to its exact renamed action", async (action, allowed, denied) => {
    const spy = mockHttpsSeq([TOKEN, 200], ['{"id":"draft"}', 201]);
    const { tools } = await loadPlugin({
      features, defaultAgents: ["main"], mailAttachmentAccess: { ...policy(), actions: [action] },
    });
    expect(text(await tools[denied](host()).execute("id", params(costs))).error).toMatch(/disabled/);
    expect(spy).not.toHaveBeenCalled();
    expect(text(await tools[allowed](host()).execute("id", params(costs))).ok).toBe(true);
  });

  it.each(["m365_mail_save_draft", "m365_mail_send"])("accepts dated publications on %s without staging or approvals", async name => {
    const spy = mockHttpsSeq([TOKEN, 200], ['{"id":"draft"}', 201]);
    const { tools } = await loadPlugin({ features, defaultAgents: ["main", "finance"], mailAttachmentAccess: policy() });
    expect(text(await tools[name](host()).execute("id", params(costs, finance))).ok).toBe(true);
    const wire = JSON.parse(String(spy.mock.results[1].value.write.mock.calls[0][0]));
    expect((wire.message ?? wire).attachments).toMatchObject([
      { name: costPeriod + ".pdf", contentBytes: Buffer.from("synthetic weekly").toString("base64") },
      { name: financePeriod + ".md", contentBytes: Buffer.from("synthetic snapshot").toString("base64") },
    ]);
    expect(JSON.stringify(wire)).not.toContain(home);
  });

  it("requires the trusted agent, direct session, channel and sender group for publications", async () => {
    const spy = mockHttpsSeq();
    const { tools } = await loadPlugin({ mailAttachmentAccess: policy(), defaultAgents: ["main", "finance"] });
    for (const changes of [
      { agentId: "finance" }, { agentId: undefined }, { sessionKey: "agent:main:imessage:group:reviewer" },
      { messageChannel: "discord" }, { requesterSenderId: "other@example.invalid" }, { requesterSenderId: undefined },
      { config: {} }, { workspaceDir: undefined },
    ]) {
      expect(text(await tools.m365_mail_send(host(changes)).execute("id", { ...params(costs), ...actor })).error).toBeTruthy();
    }
    for (const invalid of [
      { ...policy(), senderGroup: undefined }, { ...policy(), sessionKey: undefined },
      { ...policy(), agent: "*" }, { ...policy(), actions: ["draft"] }, { ...policy(), senderGroup: "*" },
    ]) {
      const { tools } = await loadPlugin({ mailAttachmentAccess: invalid });
      expect(text(await tools.m365_mail_send(host()).execute("id", params(costs))).error).toBeTruthy();
    }
    expect(spy).not.toHaveBeenCalled();
  });

  it("excludes private originals, metadata, state, links, traversal and lookalike paths before Graph", async () => {
    const spy = mockHttpsSeq();
    const { tools } = await loadPlugin({ mailAttachmentAccess: policy(), localFileRoots: [home] });
    const [costRoot] = policy().directories;
    const denied = [
      resolve(home, "agents/root/reports/api-cost", costPeriod + ".pdf"),
      resolve(home, "agents/finance/reports", financePeriod + ".md"),
      resolve(workspaceDir, "report.pdf"), resolve(state, "openclaw.json"), resolve(state, "media/report.pdf"),
      resolve(costRoot, "latest.json"), resolve(costRoot, costPeriod, "report.json"),
      resolve(costRoot, costPeriod, "2026-01-12.md"), resolve(costRoot + "-other", costPeriod, costPeriod + ".pdf"),
      resolve(costRoot, ".publish-tmp", costPeriod + ".pdf"),
    ];
    for (const path of denied) {
      mkdirSync(resolve(path, ".."), { recursive: true, mode: 0o700 });
      writeFileSync(path, "never attach", { mode: 0o600 });
    }
    const linked = resolve(costRoot, costPeriod, costPeriod + ".md");
    symlinkSync(finance, linked);
    for (const path of [...denied, linked, costRoot + "/../api-cost/" + costPeriod + "/" + costPeriod + ".pdf"]) {
      expect(text(await tools.m365_mail_save_draft(host()).execute("id", params(path))).error).toBeTruthy();
    }
    linkSync(finance, resolve(home, "linked.md"));
    expect(text(await tools.m365_mail_save_draft(host()).execute("id", params(finance))).error).toBeTruthy();
    if (process.platform !== "win32") {
      chmodSync(costs, 0o644);
      expect(text(await tools.m365_mail_send(host()).execute("id", params(costs))).error).toBeTruthy();
    }
    expect(spy).not.toHaveBeenCalled();
  });

  it("confines a general private report directory to its mapped account, agent and mail action", async () => {
    const file = resolve(reports, "summary.pdf");
    const spy = mockHttpsSeq([TOKEN, 200], ['{"id":"draft"}', 201]);
    const { tools } = await loadPlugin({
      defaultAgents: ["main"], features, localFileRoots: [reports],
      accounts: { mapped: {
        agents: ["author", "other"], features, tokenBrokerUrl: "https://reports.example.invalid/token",
        tokenBrokerSecret: "test-mapped", mailAttachmentAccess: { agent: "author", actions: ["draft"], directories: [reports] },
      } },
    });
    const author = { agentId: "author", workspaceDir };
    for (const agentId of ["main", "other"]) {
      expect(text(await tools.m365_mail_save_draft({ agentId, workspaceDir }).execute("id", params(file))).error).toBeTruthy();
    }
    expect(text(await tools.m365_mail_send(author).execute("id", params(file))).error).toBeTruthy();
    expect(text(await tools.m365_files_upload(author).execute("id", { file_ref: file })).error).toContain("disabled");
    expect(text(await tools.m365_files_download(author).execute("id", { item_id: "item", output_path: "new" })).error).toContain("disabled");
    expect(spy).not.toHaveBeenCalled();
    expect(text(await tools.m365_mail_save_draft(author).execute("id", params(file))).ok).toBe(true);
    expect(String(spy.mock.calls[0][0])).toBe("https://reports.example.invalid/token");
  });

  it("rejects broad or overlapping roots, including state, workspace and writable destinations", async () => {
    const spy = mockHttpsSeq();
    const [costRoot] = policy().directories;
    const file = resolve(reports, "summary.pdf");
    for (const directory of [home, workspaceDir, state, resolve(state, "published-reports"), resolve(state, "media")]) {
      const { tools } = await loadPlugin({ mailAttachmentAccess: { ...policy(), directories: [reports, directory] } });
      expect(text(await tools.m365_mail_send(host()).execute("id", params(file))).error).toBeTruthy();
    }
    for (const change of [
      { localTransfers: { downloadRoot: reports } },
      { localTransfers: { approvalDirectory: reports } },
      { attachmentSaveDirectory: reports },
      { accounts: { mapped: { agents: ["other"], features, tokenBrokerUrl: "https://mapped.example.invalid/token",
        tokenBrokerSecret: "synthetic", mailAttachmentAccess: { agent: "other", actions: ["draft"], directories: [costRoot] } } },
        defaultAgents: ["main"] },
    ]) {
      const { tools } = await loadPlugin({ ...change, mailAttachmentAccess: { ...policy(), directories: [costRoot, reports] } });
      expect(text(await tools.m365_mail_send(host()).execute("id", params(file))).error).toBeTruthy();
    }
    expect(spy).not.toHaveBeenCalled();
  });
});
