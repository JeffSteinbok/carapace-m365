import { createHash } from "node:crypto";
import { chmodSync, existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { resolve } from "node:path";
import { spawnSync } from "node:child_process";
import { expect, it } from "vitest";

function invoke(features: string, optionalTools: string, args: string[], responses: unknown[] = [], env = {}) {
  const result = spawnSync(process.execPath, ["--import", "./tests/fixtures/cli-https.mjs", "dist/bin/m365.js", ...args], {
    encoding: "utf8", timeout: 10000,
    env: {
      M365_TOKEN_BROKER_URL: "https://broker.invalid/token", M365_TOKEN_BROKER_SECRET: "mock",
      M365_FEATURES: features, M365_OPTIONAL_TOOLS: optionalTools,
      MOCK_RESPONSES: JSON.stringify(responses), ...env,
    },
  });
  const wire = result.stderr.split("\n").filter(line => line.startsWith("wire ")).map(line => JSON.parse(line.slice(5)));
  return { status: result.status, stderr: result.stderr, stdout: result.stdout, wire };
}

it.each([
  ["--json=true", "m365-mail-send-draft"],
  ["--json", "m365-mail-send-draft", "other"],
  ["--query=someone", "m365-mail-send-draft"],
  ["m365_mail_send_draft", "--query", "someone"],
  ["send-draft", "--query", "someone"],
  ["search", "--query", "someone"],
])("prevents the generated CLI's single-tool fallback before auth (%s)", (...args) => {
  const result = invoke("Contacts.Read", "m365_contacts_search", args);
  expect(result.status).toBe(1);
  expect(result.stderr).toMatch(/disabled/);
  expect(result.wire).toEqual([]);
});

const grant = (scope: string) => [200, { access_token: "synthetic", scope }];
const base = "https://graph.microsoft.com/v1.0";

it("checks the full command after an explicit JSON option and limits phone fields to their own opt-in", () => {
  const result = invoke("Contacts.Read", "m365_contacts_lookup_phone", ["--json=true", "m365-contacts-lookup-phone", "5550101"],
    [grant("Contacts.Read"), [200, { value: [{ id: "c", displayName: "Sam", emailAddresses: [],
      businessPhones: ["(425) 555-0101"], homePhones: [], mobilePhone: null }] }]]);
  expect(result.status).toBe(0);
  expect(JSON.parse(result.stdout)).toMatchObject({ contacts: [{ name: "Sam", phones: ["(425) 555-0101"] }] });
  expect(result.wire).toEqual([
    { url: "https://broker.invalid/token", method: "POST", body: { scopes: ["Contacts.Read"] } },
    { url: base + "/me/contacts?$select=id,displayName,emailAddresses,mobilePhone,businessPhones,homePhones&$top=100",
      method: "GET", body: "" },
  ]);
});

it("exposes only masked calendar availability with basic calendar access", () => {
  const result = invoke("Calendars.ReadBasic", "m365_calendars_free_busy", ["--help"]);
  expect(result.status).toBe(0);
  expect(result.stdout.match(/m365-calendars-[a-z-]+/g)).toEqual(["m365-calendars-free-busy"]);
  expect(result.wire).toEqual([]);
});

it("stops a legacy update when personal and family resolve to the same calendar", () => {
  const scope = "Calendars.ReadWrite";
  const family = { id: "F", name: "Family" };
  const result = invoke(scope, "", ["m365-calendars-update-event", "E", "--show-as", "free", "--json"], [
    grant(scope), [200, family], [200, { value: [family] }], [200, { id: "E", subject: "PRIVATE_FIXTURE" }],
  ], { M365_PERSONAL_CALENDAR_NAMES: "Family", M365_MASK_PRIVATE_FAMILY_EVENTS: "true" });
  expect(JSON.parse(result.stdout).error).toMatch(/Ambiguous calendar/);
  expect(result.stdout + result.stderr).not.toContain("PRIVATE_FIXTURE");
  expect(result.wire.slice(1)).toEqual([
    { method: "GET", url: base + "/me/events/E/calendar?$select=id,name", body: "" },
    { method: "GET", url: base + "/me/calendars?$select=id,name,isDefaultCalendar&$top=50", body: "" },
  ]);
});

it("blocks implicit UID queries when Outlook's default is a configured family calendar", () => {
  const scope = "Calendars.Read";
  const result = invoke(scope, "", ["m365-calendars-query-events", "--uid", "u", "--json"], [
    grant(scope), [200, { value: [{ name: "Calendar", id: "C" }, { name: "Maison", id: "F", isDefaultCalendar: true }] }],
    [200, { value: [{ id: "private-id", subject: "PRIVATE_FIXTURE" }] }],
  ], { M365_FAMILY_CALENDAR_NAMES: "Maison" });
  expect(JSON.parse(result.stdout).error).toMatch(/Ambiguous calendar/);
  expect(result.stdout + result.stderr).not.toMatch(/private-id|PRIVATE_FIXTURE/);
  expect(result.wire.map(row => row.method)).toEqual(["POST", "GET"]);
});

it("keeps private details masked for a distinct family calendar", () => {
  const scope = "Calendars.Read";
  const result = invoke(scope, "", ["m365-calendars-query-events", "--calendar", "family", "--after", "2027-03-14", "--json"], [
    grant(scope), [200, { value: [{ name: "Calendar", id: "C", isDefaultCalendar: true }, { name: "Family", id: "F" }] }],
    [200, { value: [{ id: "private-id", subject: "PRIVATE_FIXTURE", sensitivity: "private",
      start: { dateTime: "2027-03-14T09:00:00" }, end: { dateTime: "2027-03-14T10:00:00" } }] }],
  ], { M365_MASK_PRIVATE_FAMILY_EVENTS: "true" });
  expect(JSON.parse(result.stdout).events).toEqual([
    { subject: "busy (private)", start: expect.any(String), end: expect.any(String), show_as: "busy" },
  ]);
  expect(result.stdout + result.stderr).not.toMatch(/private-id|PRIVATE_FIXTURE/);
  expect(result.wire[2].url).toContain("/me/calendars/F/calendarView?");
});

const pin = {
  M365_FAMILY_CALENDAR_NAMES: "Shared,Your Family", M365_ALLOW_CALENDAR_DELETION: "true",
  M365_FAMILY_CALENDAR_ID_HASH: createHash("sha256").update("S").digest("hex"),
  M365_MASK_PRIVATE_FAMILY_EVENTS: "true",
};
const mine = { id: "C", name: "Calendar", isDefaultCalendar: true };
const alternate = { id: "A", name: "Family" };
const share = { name: "Shared", id: "S" };

it("rejects an empty CLI pin or primary family name before authorization", () => {
  for (const env of [{ ...pin, M365_FAMILY_CALENDAR_ID_HASH: " " }, { ...pin, M365_FAMILY_CALENDAR_NAMES: ",Family" }]) {
    const result = invoke("Calendars.Read", "", ["m365-calendars-fetch", "family", "--json"], [], env);
    expect(result.status).toBe(1);
    expect(result.wire).toEqual([]);
  }
});

it.each([false, true])("checks CLI routing and masks private events, reverse=%s", reverse => {
  const rows = [alternate, mine, share];
  const result = invoke("Calendars.Read", "", ["m365-calendars-fetch", "family", "7", "--json"], [
    grant("Calendars.Read"), [200, { value: reverse ? rows.reverse() : rows }], [200, mine],
    [200, { value: [{ id: "hidden", sensitivity: "private", subject: "PRIVATE_FIXTURE" }] }],
  ], pin);
  expect(result.wire.at(-1).url).toContain("/me/calendars/S/calendarView?");
  expect(JSON.parse(result.stdout).family.events[0].subject).toBe("busy (private)");
  expect(result.stdout).not.toMatch(/hidden|PRIVATE_FIXTURE/);
});

it.each([
  ["create-event", ["Test", "2027-01-01T10:00", "--calendar", "family"], "POST"],
  ["update-event", ["E", "--show-as", "free"], "PATCH"],
  ["delete-event", ["E", "E"], "DELETE"],
] as const)("pins CLI %s even without a host ACL", (name, args, method) => {
  const scope = "Calendars.ReadWrite";
  const run = (rows: object[], parent: object, sensitivity = "normal") => invoke(scope, "",
    ["m365-calendars-" + name, ...args, "--json"], [
      grant(scope), ...(method === "POST" ? [] : [[200, parent]]), [200, { value: rows }], [200, mine],
      ...(method === "POST" ? [] : [[200, { sensitivity }]]), [200, { id: "E" }],
    ], pin);
  const rows = [mine, alternate, share];
  const ok = run(rows, share);
  expect(JSON.parse(ok.stdout)).toMatchObject({ success: true, event_id: "E" });
  expect(ok.wire.at(-1)).toMatchObject({ method, url: base + "/me/calendars/S/events" + (method === "POST" ? "" : "/E") });
  for (const denial of [
    run([mine, alternate], alternate), run([mine, alternate, { ...share, name: "Moved" }], alternate),
    run([mine, alternate, { ...share, id: "replacement" }], alternate),
    run([mine, share, share], share), run([{ ...mine, isDefaultCalendar: false }, share], share),
    ...(method === "POST" ? [] : [run(rows, alternate), run(rows, share, "private")]),
  ]) {
    expect(JSON.parse(denial.stdout)).toHaveProperty("error");
    expect(denial.wire.slice(1).every(row => row.method === "GET")).toBe(true);
  }
}, 20000);

it("requires a response choice and routes a silent RSVP to one calendar occurrence", () => {
  const tool = "m365_calendars_rsvp";
  const scope = "Calendars.ReadWrite";
  const args = ["m365-calendars-rsvp", "personal", "E=", "occurrence", "E=", "tentative", "--json"];
  expect(invoke(scope, tool, args).wire).toEqual([]);
  const result = invoke(scope, tool, [...args, "--send-response=false"], [
    grant(scope), [200, { value: [{ name: "Calendar", id: "C=", isDefaultCalendar: true }] }], [200, { id: "C=" }],
    [200, { id: "E=", type: "occurrence", seriesMasterId: "M", isOrganizer: false, isCancelled: false, "@odata.etag": 'W/"version"' }],
    [202, null],
  ]);
  expect(result.wire[0].body).toEqual({ scopes: [scope] });
  expect(result.wire[4]).toEqual({ url: base + "/me/calendars/C%3D/events/E%3D/tentativelyAccept",
    method: "POST", body: { sendResponse: false } });
  expect(JSON.parse(result.stdout)).toMatchObject({ accepted: true, send_response: false });
});

it("schedules explicit external replies with plain text and DST-aware wall times", () => {
  const tool = "m365_mailbox_schedule_auto_replies";
  const scope = "MailboxSettings.ReadWrite";
  const args = ["m365-mailbox-schedule-auto-replies", "2030-03-08T10:00", "2030-03-12T09:00",
    "--internal-message", "Team & staff", "--json"];
  expect(invoke(scope, tool, args).wire).toEqual([]);
  const result = invoke(scope, tool, [...args, "--external-audience", "contactsOnly", "--external-message", "<Away>"],
    [grant(scope), [200, { automaticRepliesSetting: { status: "scheduled", externalAudience: "contactsOnly" } }]]);
  expect(result.wire[0].body).toEqual({ scopes: [scope] });
  expect(result.wire[1]).toEqual({ url: base + "/me/mailboxSettings", method: "PATCH", body: {
    automaticRepliesSetting: {
      status: "scheduled", externalAudience: "contactsOnly", internalReplyMessage: "Team &amp; staff",
      externalReplyMessage: "&lt;Away&gt;",
      scheduledStartDateTime: { dateTime: "2030-03-08T10:00:00", timeZone: "Pacific Standard Time" },
      scheduledEndDateTime: { dateTime: "2030-03-12T09:00:00", timeZone: "Pacific Standard Time" },
    },
  } });
  expect(JSON.parse(result.stdout)).toMatchObject({ ok: true });
});

it("reports a missing reminder anchor as unknown through the generated CLI", () => {
  const result = invoke("Mail.Read", "m365_mail_check_reply", ["m365-mail-check-reply", "msg/=", "--json"],
    [grant("Mail.Read"), [404, { error: { message: "private" } }]]);
  expect(result.wire.map(row => row.method)).toEqual(["POST", "GET"]);
  expect(result.wire[1].url).toContain("/me/mailFolders/sentitems/messages/msg%2F%3D?");
  expect(JSON.parse(result.stdout)).toMatchObject({ reply_status: "unknown" });
  expect(result.stdout).not.toContain("private");
});

it("uses Files.Read for opt-in sharing and history, respecting CLI exclusions before authentication", () => {
  const tool = "m365_files_sharing";
  const scope = "Files.Read";
  const args = ["m365-files-sharing", "--path", "Private/test", "--json"];
  const env = { M365_ONE_DRIVE_DENIED_PATHS: '["Private"]' };
  expect(invoke(scope, "", args).wire).toEqual([]);
  const blocked = invoke(scope, tool, args, [], env);
  expect(blocked.wire).toEqual([]);
  expect(JSON.parse(blocked.stdout).error).toMatch(/denied/);
  const item = [200, { id: "F/=", file: {}, webUrl: "PRIVATE" }];
  const sharing = invoke(scope, tool, args, [grant(scope), item,
    [200, { value: [{ roles: ["read"], id: "PRIVATE", shareId: "PRIVATE", link: { type: "view", webUrl: "PRIVATE" } }] }]]);
  expect(sharing.wire[0].body).toEqual({ scopes: [scope] });
  expect(sharing.wire[2]).toEqual({ url: base + "/me/drive/items/F%2F%3D/permissions?$select=roles,link,inheritedFrom", method: "GET", body: "" });
  expect(JSON.parse(sharing.stdout)).toMatchObject({ permissions: [{ roles: ["read"], link_type: "view" }] });
  expect(sharing.stdout).not.toContain("PRIVATE");
  const next = base + "/me/drive/items/F%2F%3D/versions?%24skiptoken=Ab%2Bcd%3D";
  const versions = invoke(scope, "m365_files_versions", ["m365-files-versions", "--item-id", "F/=", "--limit", "1", "--json"],
    [grant(scope), item, [200, { value: [], "@odata.nextLink": next }], [200, { value: [{ id: "1.0" }, { id: "2.0" }] }]]);
  expect(versions.wire[3].url).toBe(next);
  expect(JSON.parse(versions.stdout)).toMatchObject({ versions: [{ version_id: "1.0" }], truncated: true });
});

it("limits CLI OneNote reads and rejects scope, input and account overrides before auth", () => {
  const tool = "m365_notes_read";
  const scope = "Notes.Read";
  const args = ["m365-notes-read", "P/=", "--json"];
  for (const extra of [["--account", "other"], ["--scopes", "Notes.ReadWrite"], ["--max-chars", "100001"]]) {
    expect(invoke(scope, tool, [...args, ...extra]).wire).toEqual([]);
  }
  expect(invoke("Notes.Create", tool, args).wire).toEqual([]);
  const result = invoke(scope, tool, [...args, "--max-chars", "3"],
    [grant(scope), [200, "<html><body><script>PRIVATE</script><p>hello</p></body></html>"]]);
  expect(result.wire[0].body).toEqual({ scopes: [scope] });
  expect(result.wire[1]).toEqual({ method: "GET", url: base + "/me/onenote/pages/P%2F%3D/content", body: "" });
  expect(JSON.parse(result.stdout)).toMatchObject({ text: "hel", next_offset: 3, truncated: true });
});

it("enables OneNote discovery independently and searches a bounded section locally", () => {
  const names = ["notebooks", "sections", "pages", "search"].map(name => "m365_notes_" + name);
  const help = invoke("Notes.Read", names.join(","), ["--help"]);
  expect(help.stdout.match(/m365-notes-[a-z]+/g)?.sort()).toEqual(names.map(name => name.replaceAll("_", "-")).sort());
  const result = invoke("Notes.Read", names.join(","), ["m365-notes-search", "Sam", "--section-id", "S/=", "--scan-limit", "1", "--json"],
    [grant("Notes.Read"), [200, { value: [{ id: "p", title: "Plan" }, { id: "other", title: "PRIVATE" }] }],
      [200, "<html><body><p>Sam</p></body></html>"]]);
  expect(result.wire.slice(1)).toEqual([
    { url: base + "/me/onenote/sections/S%2F%3D/pages?$select=id,title", method: "GET", body: "" },
    { url: base + "/me/onenote/pages/p/content", method: "GET", body: "" },
  ]);
  expect(JSON.parse(result.stdout)).toMatchObject({ scanned: 1, truncated: true, matches: [{ page_id: "p", matched: "body" }] });
});

it("creates OneNote text over HTML and sends one append PATCH even on service failure", () => {
  const create = invoke("Notes.Create", "m365_notes_create", ["m365-notes-create", "S/=", "A & B", "<p>", "--json"],
    [grant("Notes.Create"), [201, { id: "P", links: "PRIVATE" }]]);
  expect(create.wire[0].body).toEqual({ scopes: ["Notes.Create"] });
  expect(create.wire[1]).toEqual({ method: "POST", url: base + "/me/onenote/sections/S%2F%3D/pages",
    body: "<!DOCTYPE html><html><head><title>A &amp; B</title></head><body><p>&lt;p&gt;</p></body></html>" });
  expect(JSON.parse(create.stdout)).toEqual({ ok: true, page_id: "P" });
  const append = invoke("Notes.ReadWrite", "m365_notes_append", ["m365-notes-append", "P/=", "<p>", "--json"],
    [grant("Notes.ReadWrite"), [503, { error: { message: "PRIVATE" } }]]);
  expect(append.wire).toEqual([
    { method: "POST", url: "https://broker.invalid/token", body: { scopes: ["Notes.ReadWrite"] } },
    { method: "PATCH", url: base + "/me/onenote/pages/P%2F%3D/content",
      body: [{ target: "body", action: "append", content: "<p>&lt;p&gt;</p>" }] },
  ]);
  expect(JSON.parse(append.stdout).error).toContain("503");
  expect(append.stdout + append.stderr).not.toContain("PRIVATE");
});

it("blocks an invalid preset and submits only the selected category color", () => {
  const tool = "m365_mailbox_categories_update";
  const args = ["m365-mailbox-categories-update", "abc="];
  const scope = "MailboxSettings.ReadWrite";
  expect(invoke(scope, tool, [...args, "preset25"]).wire).toEqual([]);
  const result = invoke(scope, tool, [...args, "preset0", "--json"], [
    grant(scope), [200, { id: "abc=", displayName: "Project", color: "preset0" }],
  ]);
  expect(result.wire[1]).toEqual({ url: base + "/me/outlook/masterCategories/abc%3D", method: "PATCH", body: { color: "preset0" } });
  expect(JSON.parse(result.stdout)).toMatchObject({ ok: true });
});

it("isolates a private operator profile across broker, OAuth, Graph and no-request denials", () => {
  const dir = mkdtempSync(resolve("tests", "operator-v3-"));
  try {
    const path = resolve(dir, "accounts.json");
    const env = { M365_CLI_PROFILE: path };
    const save = (accounts: object) => writeFileSync(path, JSON.stringify({ accounts }), { mode: 0o600 });
    const a = { tokenBrokerUrl: "https://broker.invalid/token/legacy", tokenBrokerSecret: "mock-secret-alpha",
      features: ["Mail.ReadWrite", "Mail.Send", "Files.Read"], oneDriveDeniedPaths: ["Secret"] };
    const b = { directTokenStatePath: resolve(dir, "state.json"), refreshToken: "fake-seed", features: ["Mail.Read"] };
    const call = (args: string[], responses: unknown[] = []) => invoke("Tasks.ReadWrite", "", [...args, "--json"], responses, env);
    const inbox = ["m365-mail-list-inbox"];
    const send = ["m365-mail-send", "user@example.invalid", "Hello", "Body"];
    save({ alpha: a, beta: b });
    const ambiguous = call(inbox);
    expect(ambiguous.stdout).toContain("alpha, beta");
    expect(ambiguous.wire).toEqual([]);
    for (const args of [
      [...inbox, "--account", "unknown"], [...inbox, "--account", "beta", "--account=alpha"],
      [...inbox, "--agent-id", "main"], [...inbox, "--sender", "who"], [...send, "--account", "beta"],
      ["m365-files-read", "--path", "Secret/x"], ["m365-tasks-list"], ["m365-mail-thread"],
    ]) expect(call(args).wire, args.join(" ")).toEqual([]);
    expect(existsSync(b.directTokenStatePath)).toBe(false);
    const broker = call([...inbox, "--account=alpha"], [grant("Mail.Read"), [200, { value: [] }]]);
    expect(broker.wire[0]).toEqual({ url: a.tokenBrokerUrl, method: "POST", body: { scopes: ["Mail.Read"] } });
    expect(JSON.parse(broker.stdout)).toMatchObject({ count: 0, account: { alias: "alpha" } });
    const direct = call([...inbox, "--account", "beta"], [
      [200, { access_token: "direct", refresh_token: "new-seed", scope: "Mail.Read" }], [200, { value: [] }],
    ]);
    expect(direct.wire[0]).toMatchObject({ url: "https://login.microsoftonline.com/consumers/oauth2/v2.0/token",
      body: { scope: "Mail.Read" } });
    expect(direct.wire[1].url).toBe(broker.wire[1].url);
    expect(JSON.parse(readFileSync(b.directTokenStatePath, "utf8"))).toEqual({ refreshToken: "new-seed" });
    const write = call(send, [grant("Mail.Send"), [503, {}]]);
    expect(write.wire.map(row => row.url)).toEqual([a.tokenBrokerUrl, base + "/me/sendMail"]);
    expect(write.stdout).toContain("503");
    const refused = call([...inbox, "--account=alpha"], [[403, {}]]);
    expect(refused.wire.map(row => row.url)).toEqual([a.tokenBrokerUrl]);
    save({ alpha: { ...a, oneDriveDeniedPaths: ["%252F"] }, beta: b });
    const denied = call(["m365-files-list", "--account=alpha"]);
    expect(denied.wire).toEqual([]);
    expect(JSON.parse(denied.stdout).error).toMatch(/denied by path policy/);
    save({ alpha: { ...a, agents: { main: ["*"] } } });
    const forged = call(inbox);
    expect(forged.wire).toEqual([]);
    expect(forged.status).toBe(1);
    expect(forged.stderr + forged.stdout).not.toContain(a.tokenBrokerSecret);
    save({ alpha: a });
    expect(call(inbox, [grant("Mail.Read"), [200, { value: [] }]]).wire[0].url).toBe(a.tokenBrokerUrl);
    chmodSync(path, 0o644);
    expect(call(inbox).wire).toEqual([]);
    save({});
    chmodSync(path, 0o600);
    expect(call(inbox).wire).toEqual([]);
  } finally { rmSync(dir, { recursive: true, force: true }); }
}, 20000);
