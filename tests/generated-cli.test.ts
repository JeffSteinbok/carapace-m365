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
