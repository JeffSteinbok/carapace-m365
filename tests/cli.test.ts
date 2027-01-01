import { afterEach, expect, it, vi } from "vitest";
import { run } from "carapace-plugin-sdk/cli";
import { createCliEntry } from "../src/plugin.js";
import { mockHttpsSeq } from "./mock-https.js";

vi.mock("../src/handlers.js", async importOriginal => {
  const echo = async (_config: unknown, params: unknown) => params;
  return {
    ...await importOriginal<typeof import("../src/handlers.js")>(),
    getInbox: echo, fetchCalendar: echo, readMessage: echo, deleteMessage: echo,
    searchMail: echo, listTasks: echo, labelMessage: echo,
  };
});

vi.mock("../src/onedrive.js", async importOriginal => ({
  ...await importOriginal<typeof import("../src/onedrive.js")>(),
  readOneDriveFile: async (_config: unknown, params: unknown) => params,
}));

const originalArgv = process.argv;
afterEach(() => {
  vi.restoreAllMocks();
  vi.unstubAllEnvs();
  process.argv = originalArgv;
});

async function cli(...args: string[]) {
  const log = vi.spyOn(console, "log").mockImplementation(() => {});
  const error = vi.spyOn(console, "error").mockImplementation(() => {});
  vi.spyOn(process, "exit").mockImplementation(() => { throw new Error(String(error.mock.lastCall?.[0])); });
  process.argv = ["node", "dist/bin/m365.js", ...args, "--json"];
  await run(createCliEntry(), { binName: "m365", envPrefix: "M365" });
  return JSON.parse(log.mock.lastCall![0]);
}

it.each([
  ["send", ["--to", "reader@example.invalid", "--subject", "Hi"], "Mail.Send", "sendMail", "A &amp; B<br><br><b>Sam</b>"],
  ["save-draft", ["--signature", "Alex"], "Mail.ReadWrite", "messages", "A & B\n\nAlex"],
  ["reply", ["--message-id", "m", "--reply-all", "--omit-signature"], "Mail.Send", "messages/m/replyAll", "A & B"],
  ["save-reply-draft", ["--message-id", "m"], "Mail.ReadWrite", "messages/m/createReply", "A &amp; B<br><br><b>Sam</b><br><br>Quote"],
  ["save-reply-all-draft", ["--message-id", "m", "--omit-signature=false"], "Mail.ReadWrite", "messages/m/createReplyAll", "A &amp; B<br><br><b>Sam</b><br><br>Quote"],
] as const)("signs CLI mail through %s with only the required scope", async (command, args, scope, action, content) => {
  vi.stubEnv("M365_MAIL_SIGNATURE", JSON.stringify({ html: "<b>Sam</b>" }));
  vi.stubEnv("M365_FEATURES", scope);
  vi.stubEnv("M365_TOKEN_BROKER_URL", "https://cli.example.test/" + command);
  vi.stubEnv("M365_TOKEN_BROKER_SECRET", "cli-secret");
  const draft = { id: "draft", conversationId: "thread", isDraft: true };
  const created = { ...draft, body: { contentType: "text", content: "Quote" } };
  const threaded = action.includes("createReply");
  const spy = mockHttpsSeq(['{"access_token":"test-token"}', 200], [JSON.stringify(created), 201], [JSON.stringify(draft), 200]);
  expect(await cli("m365-mail-" + command, "--body", "A & B", ...args)).toMatchObject({ ok: true });
  const base = "https://graph.microsoft.com/v1.0/me/";
  const expected = [["POST", base + action]];
  if (threaded) expected.push(["PATCH", base + "messages/draft"]);
  expect(spy.mock.calls.slice(1).map(([url, opts]) => [opts.method, String(url)])).toEqual(expected);
  expect(JSON.parse(spy.mock.results[0].value.write.mock.calls[0][0])).toEqual({ scopes: [scope] });
  const payload = JSON.parse(spy.mock.results.at(-1)!.value.write.mock.calls[0][0]);
  if (command === "reply") expect(payload).toEqual({ comment: content });
  else expect((payload.message ?? payload).body).toEqual({
    contentType: threaded ? "html" : command === "send" ? "HTML" : "Text", content,
  });
});

it.each(["reply", "replyAll"])("keeps only readable signature text in the CLI %s comment", async action => {
  const html = '<table><tr><td>Sam</td><td><a title="Sales > Support" href="mailto:sam@example.invalid">' +
    'sam@example.invalid</a></td></tr></table>';
  vi.stubEnv("M365_MAIL_SIGNATURE", JSON.stringify({ html }));
  vi.stubEnv("M365_FEATURES", "Mail.Send");
  vi.stubEnv("M365_TOKEN_BROKER_URL", "https://cli.example.test/table-" + action);
  vi.stubEnv("M365_TOKEN_BROKER_SECRET", "cli-secret");
  const spy = mockHttpsSeq(['{"access_token":"test-token"}', 200], ["", 202]);
  const flags = action === "replyAll" ? ["--reply-all"] : [];
  expect(await cli("m365-mail-reply", "--message-id", "m", "--body", "Thanks", ...flags)).toMatchObject({ ok: true });
  expect(spy.mock.calls.slice(1).map(([url, opts]) => [opts.method, String(url)])).toEqual([
    ["POST", "https://graph.microsoft.com/v1.0/me/messages/m/" + action],
  ]);
  expect(JSON.parse(spy.mock.results[0].value.write.mock.calls[0][0])).toEqual({ scopes: ["Mail.Send"] });
  const payload = JSON.parse(spy.mock.results[1].value.write.mock.calls[0][0]);
  expect(payload.comment).not.toMatch(/[<>"]|title|Sales|Support|href|mailto:/);
  expect(payload).toEqual({ comment: "Thanks\n\nSam\nsam@example.invalid" });
});

it.each(["personal", "family", "all"])("passes the scheduled %s calendar window as days", async calendar => {
  vi.stubEnv("M365_FEATURES", "Calendars.Read");
  expect(await cli("m365-calendars-fetch", calendar, "7")).toMatchObject({ calendar, days: 7 });
});

it.each([
  [["m365-mail-list-inbox", "inbox", "3"], { folder: "inbox", limit: 3 }],
  [["m365-mail-list-inbox", "--limit=3", "--unread"], { limit: 3, unread: true }],
  [["m365-mail-read", "00123"], { message_id: "00123" }],
  [["m365-mail-label", "id", "--add", "work", "--remove", '["old","done"]'], { add: ["work"], remove: ["old", "done"] }],
  [["m365-files-read", "id", "--offset", "0", "--max-chars", "12"], { offset: 0, max_chars: 12 }],
  [["m365-mail-search", "--limit", "10"], { limit: 10 }],
  [["m365-mail-delete", "id", "--permanent=false"], { message_id: "id", permanent: false }],
  [["m365-tasks-list", "Tasks", "false", "20"], { include_completed: false, limit: 20 }],
  [["m365-calendars-fetch", "personal", "--days-ahead", "2"], { days: 2 }],
] as const)("parses %j", async (args, expected) => {
  if (args[0] === "m365-files-read") vi.stubEnv("M365_FEATURES", "Files.Read");
  expect(await cli(...args)).toMatchObject(expected);
});

it.each([
  ["m365-mail-list-inbox", "--limit", "3x"],
  ["m365-mail-list-inbox", "--limit", "1.5"],
  ["m365-calendars-fetch", "--days", "0"],
  ["m365-tasks-list", "--limit", "9007199254740992"],
  ["m365-mail-delete", "--permanent", "no"],
])("rejects %s %s %s", async (command, flag, value) => {
  await expect(cli(command, flag, value)).rejects.toThrow(flag.slice(2) + " must be");
});
