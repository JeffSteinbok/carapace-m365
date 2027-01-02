import { createHash } from "node:crypto";
import { fixture, bindTestCaller } from "./account-fixture.js";
import { afterEach, beforeEach, expect, it, vi } from "vitest";
import type { PluginTool } from "carapace-plugin-sdk";
import { createEntry } from "../src/plugin.js";
import { GRAPH_BASE } from "../src/graph-url.js";
import { mockHttpsSeq, type MockResponse } from "./mock-https.js";

const basic = "Calendars.ReadBasic";
const read = "Calendars.Read";
const write = "Calendars.ReadWrite";
const settings = "MailboxSettings.Read";
const manage = "MailboxSettings.ReadWrite";
const availability = "m365_calendars_free_busy";
const instances = "m365_calendars_instances";
const edit = "m365_calendars_edit";
const cancel = "m365_calendars_cancel";
const rsvp = "m365_calendars_rsvp";
const category = "m365_mailbox_categories_";
const automatic = "m365_mailbox_schedule_auto_replies";
const inspect = "m365_mailbox_get_auto_replies";
const disable = "m365_mailbox_disable_auto_replies";
let seq = 0;
function profile(features: string[], optionalTools: string[]) {
  return { features, optionalTools, tokenBrokerUrl: "https://broker.invalid/token/test" + ++seq,
    tokenBrokerSecret: "broker-secret-" + seq };
}
function registered(config: object) {
  const tools: Record<string, PluginTool & ((host: { agentId: string }) => PluginTool | null)> = {};
  createEntry().register({
    pluginConfig: "accounts" in config ? { ...config } : fixture({ ...config }, ["test", "guest"]),
    registerTool(tool, opts) { tools[opts!.name!] = bindTestCaller(tool) as typeof tools[string]; },
  });
  return tools;
}
const call = async (tool: PluginTool, params: object) => (await tool.execute("call", params)).details;
const json = (data: object, status = 200): MockResponse => [JSON.stringify(data), status];
const grant = (scope: string) => json({ access_token: "fake", scope });
const page = (value: object[], next?: string) => json({ value, "@odata.nextLink": next });
const body = (wire: ReturnType<typeof mockHttpsSeq>, i: number) => JSON.parse(wire.mock.results[i].value.write.mock.calls[0][0]);
const calendars = page([{ name: "Calendar", id: "C", isDefaultCalendar: true }, { name: "Family", id: "F/=" }]);
const parent = json({ id: "F/=" });
const event = { id: "E=", type: "exception", seriesMasterId: "master", isOrganizer: true, isCancelled: false,
  sensitivity: "normal", "@odata.etag": 'W/"revision"' };
const familyPath = GRAPH_BASE + "/me/calendars/F%2F%3D";
const eventPath = familyPath + "/events/E%3D";
const next = GRAPH_BASE + "/me/calendars(%27F%2F=%27)/calendarView?%24skiptoken=Ab%2Bcd%3D";
const target = { calendar: "family", event_id: "E=", confirm_event_id: "E=", target: "occurrence" };
const range = { after: "2027-11-07", before: "2027-11-07" };
const query = { calendar: "family", ...range };
const when = (hour: string) => ({ dateTime: "2027-11-07T" + hour + ":00.0000000", timeZone: "UTC" });
const times = { start: when("08:30"), end: when("09:30") };
const away = { start: "2030-03-10T01:00", end: "2030-03-10T04:00", internal_message: "Away", external_audience: "none" };

beforeEach(() => {
  vi.spyOn(Date, "now").mockReturnValue(Date.parse("2027-01-01T12:00:00Z"));
  for (const key of ["TOKEN_BROKER_URL", "TOKEN_BROKER_SECRET", "TENANT"]) vi.stubEnv("M365_" + key, "");
});
afterEach(() => {
  vi.restoreAllMocks();
  vi.unstubAllEnvs();
});

it("requires individual opt-ins and the exact feature on each account", async () => {
  const wire = mockHttpsSeq();
  const home = { ...profile([basic], [availability]), agents: { "home": ["*"] } };
  const other = { ...profile([basic], []), agents: { "other": ["*"] } };
  const tools = registered({ accounts: { home, other } });
  expect(Object.keys(tools)).toEqual([availability]);
  expect(tools[availability]({ agentId: "other" })).toBeNull();
  const bound = tools[availability]({ agentId: "home" })!;
  home.optionalTools = [];
  expect(await call(bound, query)).toHaveProperty("error");
  expect(registered(profile([write], [availability]))[availability]).toBeUndefined();
  expect(registered(profile([settings], [automatic]))[automatic]).toBeUndefined();
  expect(registered(profile([manage], [inspect]))[automatic]).toBeUndefined();
  expect(() => registered({ ...profile([basic], [availability]), access: { calendars: null } })).toThrow(/access/);
  expect(wire).not.toHaveBeenCalled();
});

it("enforces calendar and caller grants before auth even with cancellation enabled", async () => {
  const wire = mockHttpsSeq();
  const tools = registered({ ...profile([basic, write], [availability, instances, edit, cancel, rsvp]),
    allowCalendarDeletion: true, access: { calendars: {
      family: { read: [{ agent: "owner" }], write: [{ agent: "owner" }] },
    } } });
  for (const [name, params] of [[availability, query], [instances, query],
    [edit, { ...target, subject: "Changed" }], [cancel, target], [rsvp, { ...target, response: "accept", send_response: true }]] as const) {
    expect(await call(tools[name]({ agentId: "guest" })!, params)).toMatchObject({ error: expect.stringMatching(/denied/) });
  }
  expect(wire).not.toHaveBeenCalled();
});

it("rejects missing consent, invalid dates, DST gaps and folds, and mismatched confirmations before auth", async () => {
  const wire = mockHttpsSeq();
  const tools = registered(profile([basic, write, manage], [availability, edit, cancel, rsvp, category + "delete", automatic, disable]));
  for (const [name, params] of [
    [availability, { ...query, after: "2027-02-29" }], [availability, { ...query, before: "2028-01-01" }],
    [edit, { ...target, target: "all", subject: "Hi" }], [edit, { ...target, start: "2027-11-07T01:30", end: "2027-11-07T02:00" }],
    [edit, { ...target, confirm_event_id: "other", subject: "Hi" }], [cancel, target],
    [edit, { ...target, event_id: "E/cancel", confirm_event_id: "E/cancel", subject: "No" }],
    [rsvp, { ...target, response: "decline" }], [rsvp, { ...target, response: "accept", send_response: false, comment: "No" }],
    [category + "delete", { category_id: "a", confirm_category_id: "b" }], [disable, { confirm_disable: false }],
    [automatic, { ...away, start: "2030-03-10T02:30" }], [automatic, { ...away, start: away.end }],
    [automatic, { ...away, start: "2026-01-01T10:00" }],
    [automatic, { ...away, external_audience: "all" }], [automatic, { ...away, external_message: "No" }],
    [automatic, { ...away, external_audience: undefined }], [automatic, { ...away, external_audience: "everyone" }],
  ] as const) expect(await call(tools[name], params)).toHaveProperty("error");
  expect(wire).not.toHaveBeenCalled();
});

const meeting = { subject: "Check", start: "2027-07-01T12:00" };
it.each([
  ["m365_calendars_fetch", read, { calendar: "all" }],
  ["m365_calendars_fetch", read, { calendar: "personal" }],
  ["m365_calendars_query_events", read, { uid: "uid" }],
  ["m365_calendars_query_events", read, { text: "query" }],
  ["m365_calendars_query_events", read, { attendee: "a@example.invalid" }],
  ["m365_calendars_query_events", read, range],
  ["m365_calendars_query_events", read, query],
  ["m365_calendars_create_event", write, meeting],
  ["m365_calendars_create_meeting", write, { ...meeting, to: "a@example.invalid" }],
  ["m365_calendars_update_event", write, { event_id: event.id, show_as: "free" }],
  ["m365_calendars_delete_event", write, { event_id: event.id, confirm_event_id: event.id }],
  [availability, basic, query], [instances, read, query],
  [edit, write, { ...target, subject: "Changed" }], [cancel, write, target],
  [rsvp, write, { ...target, response: "accept", send_response: true }],
] as const)("rejects a secondary personal alias matching family before event access in %s (%s, %j)", async (name, scope, params) => {
  const tools = registered({ ...profile([basic, write], [availability, instances, edit, cancel, rsvp]),
    personalCalendarNames: ["Calendar", " FAMILY "], maskPrivateFamilyEvents: true, allowCalendarDeletion: true });
  const lookup = name === "m365_calendars_update_event" || name === "m365_calendars_delete_event";
  const wire = mockHttpsSeq(grant(scope), ...(lookup ? [parent] : []), calendars,
    json({ id: "private-id", subject: "PRIVATE_FIXTURE" }));
  const result = await call(tools[name], params);
  expect(result).toMatchObject({ error: expect.stringMatching(/Ambiguous calendar/) });
  expect(JSON.stringify(result)).not.toMatch(/private-id|PRIVATE_FIXTURE/);
  expect(wire.mock.calls.slice(1).map(([url, options]) => [options.method, url])).toEqual([
    ...(lookup ? [["GET", GRAPH_BASE + "/me/events/E%3D/calendar?$select=id,name"]] : []),
    ["GET", GRAPH_BASE + "/me/calendars?$select=id,name,isDefaultCalendar&$top=50"],
  ]);
});

const pinned = {
  familyCalendarNames: ["  Shared ", "Your Family"],
  familyCalendarIdHash: createHash("sha256").update("S").digest("hex"),
  allowCalendarDeletion: true,
};
const mine = { id: "C", name: "Calendar", isDefaultCalendar: true };
const shared = { id: "S", name: "SHARED" };
const alternate = { id: "A", name: "Family" };

for (const calendar of ["personal", "family"]) it.each([
  [mine, alternate],
  [mine, alternate, { ...shared, name: "Renamed" }],
  [mine, alternate, { ...shared, id: "Replacement" }],
  [mine, shared, shared],
  [mine, shared, { ...shared, id: "D", name: " shared " }],
  [mine, shared, { ...alternate, isDefaultCalendar: true }],
  [{ ...mine, isDefaultCalendar: false }, shared],
  [{ ...mine, isDefaultCalendar: false }, { ...mine, id: "D", name: "Personal" }, shared],
])("rejects drift before " + calendar + " creation (%j)", async (...rows) => {
  const tools = registered({ ...profile([write], []), ...pinned });
  const wire = mockHttpsSeq(grant(write), page(rows));
  expect(await call(tools.m365_calendars_create_event, { ...meeting, calendar }))
    .toMatchObject({ error: expect.stringMatching(/Ambiguous/) });
  expect(wire.mock.calls.slice(1).every(([url, options]) => options.method === "GET" &&
    String(url).includes("/me/calendars?"))).toBe(true);
});

it.each([
  ["m365_calendars_fetch", read, { calendar: "all" }],
  ["m365_calendars_query_events", read, { uid: "uid" }],
  ["m365_calendars_query_events", read, query],
  ["m365_calendars_create_event", write, { ...meeting, calendar: "family" }],
  ["m365_calendars_create_meeting", write, { ...meeting, to: "a@example.invalid" }],
  ["m365_calendars_update_event", write, { event_id: event.id, subject: "Changed" }],
  ["m365_calendars_delete_event", write, { event_id: event.id, confirm_event_id: event.id }],
  [availability, basic, query], [instances, read, query],
  [edit, write, { ...target, subject: "Changed" }], [cancel, write, target],
  [rsvp, write, { ...target, response: "accept", send_response: true }],
] as const)("checks the independent default for %s (%s, %j)", async (name, scope, params) => {
  const tools = registered({ ...profile([basic, write], [availability, instances, edit, cancel, rsvp]), ...pinned });
  const lookup = name === "m365_calendars_update_event" || name === "m365_calendars_delete_event";
  const wire = mockHttpsSeq(grant(scope), ...(lookup ? [json(shared)] : []),
    page([alternate, shared, mine]), json({ id: "A" }));
  expect(await call(tools[name], params)).toMatchObject({ error: expect.stringMatching(/default Outlook/) });
  expect(wire.mock.calls.at(-1)![0]).toBe(GRAPH_BASE + "/me/calendar?$select=id");
  expect(wire.mock.calls.slice(1).every(([, options]) => options.method === "GET")).toBe(true);
});

it("blocks the legacy update before a private family subject can be returned as personal", async () => {
  const family = { name: "Family", id: "F" };
  const wire = mockHttpsSeq(grant(write), json(family), page([family]), json({ id: "E", subject: "PRIVATE_FIXTURE" }));
  const tool = registered({ ...profile([write], []), personalCalendarNames: ["Family"],
    maskPrivateFamilyEvents: true }).m365_calendars_update_event;
  const result = await call(tool, { event_id: "E", show_as: "free" });
  expect(result).toMatchObject({ error: expect.stringMatching(/Ambiguous calendar/) });
  expect(JSON.stringify(result)).not.toContain("PRIVATE_FIXTURE");
  expect(wire.mock.calls.map(([, options]) => options.method)).toEqual(["POST", "GET", "GET"]);
});

it("rejects an ID reused on another calendar page without masking or an ACL", async () => {
  const wire = mockHttpsSeq(grant(write), parent,
    page([{ name: "Calendar", id: "F/=", isDefaultCalendar: true }], GRAPH_BASE + "/me/calendars?%24skiptoken=next"),
    page([{ name: "Family", id: "F/=" }]));
  const tool = registered(profile([write], [])).m365_calendars_update_event;
  expect(await call(tool, { event_id: event.id, subject: "Changed" }))
    .toMatchObject({ error: expect.stringMatching(/Ambiguous calendar/) });
  expect(wire.mock.calls.map(([, options]) => options.method)).toEqual(["POST", "GET", "GET", "GET"]);
});

it("rejects a localized family calendar that is also the implicit default for invitations", async () => {
  const wire = mockHttpsSeq(grant(write), page([{ name: "Calendar", id: "C" }, { name: "Maison", id: "F" }]),
    json({ id: "F" }));
  const tool = registered({ ...profile([write], []), familyCalendarNames: ["Maison"] }).m365_calendars_create_meeting;
  expect(await call(tool, { ...meeting, to: "a@example.invalid" })).toMatchObject({ error: expect.stringMatching(/Ambiguous/) });
  expect(wire.mock.calls.map(([, options]) => options.method)).toEqual(["POST", "GET", "GET"]);
  expect(wire.mock.calls[2][0]).toBe(GRAPH_BASE + "/me/calendar?$select=id");
});

it("keeps implicit queries on the verified default even with a different named personal calendar", async () => {
  const wire = mockHttpsSeq(grant(read), page([{ name: "Kalender", id: "D=" }, { name: "Mine", id: "P" }]),
    json({ id: "D=" }), page([]));
  const tool = registered({ ...profile([read], []), personalCalendarNames: ["Mine"] }).m365_calendars_query_events;
  expect(await call(tool, { uid: "u" })).toMatchObject({ events: [] });
  expect(wire.mock.calls[3][0]).toContain("/me/calendars/D%3D/events?$filter=");
});

it("merges and clips only busy time across pages and both Pacific 01:30s, masking even unexpected fields", async () => {
  const wire = mockHttpsSeq(grant(basic), calendars,
    page([{ ...times, ...event, sensitivity: "private", subject: "secret", showAs: "tentative" },
      { isCancelled: true }, { showAs: "free" }, { showAs: "workingElsewhere" }], next),
    page([{ start: when("06:00"), end: when("08:00"), showAs: "oof" },
      { start: when("07:30"), end: when("08:45"), showAs: "busy" }]));
  const result = await call(registered(profile([basic], [availability]))[availability], query);
  expect(result).toMatchObject({ ...query, truncated: false, busy: [{ start: "2027-11-07T00:00:00-07:00", end: "2027-11-07T01:30:00-08:00" }] });
  expect(body(wire, 0)).toEqual({ scopes: [basic] });
  const url = new URL(String(wire.mock.calls[2][0]));
  expect(url.pathname).toBe("/v1.0/me/calendars/F%2F%3D/calendarView");
  expect(url.searchParams.get("$select")).toBe("start,end,showAs,isCancelled");
  expect(url.searchParams.get("startDateTime")).toBe("2027-11-07T00:00:00-07:00");
  expect(url.searchParams.get("endDateTime")).toBe("2027-11-08T00:00:00-08:00");
  expect(wire.mock.calls[3][0]).toBe(next);
  expect(wire.mock.calls[3][1].headers.Prefer).toBe('outlook.timezone="UTC"');
});

it("rejects a cross-calendar continuation instead of reporting gaps as free", async () => {
  const wire = mockHttpsSeq(grant(basic), calendars, page([], next.replace("F%2F=", "C")));
  expect(await call(registered(profile([basic], [availability]))[availability], query))
    .toMatchObject({ error: expect.stringMatching(/continuation/) });
  expect(wire).toHaveBeenCalledTimes(3);
});

it("lists exceptions with original starts and separate cancellation IDs, masking private family instances", async () => {
  const wire = mockHttpsSeq(grant(read), calendars, parent, json({ id: "master", type: "seriesMaster", sensitivity: "normal",
    cancelledOccurrences: ["OID.master.2027-11-01"] }), page([
      { ...event, ...times, originalStart: "2027-11-07T08:00:00Z" },
      { ...event, ...times, id: "secret", sensitivity: "private" },
      { ...event, ...times, id: "other", seriesMasterId: "another" },
    ]));
  const tool = registered({ ...profile([write], [instances]), maskPrivateFamilyEvents: true })[instances];
  const result = await call(tool, { ...query, series_id: "master" });
  expect(result).toMatchObject({ cancelled_occurrences: ["OID.master.2027-11-01"], events: [
    { event_id: "E=", type: "exception", series_id: "master", original_start: "2027-11-07T01:00:00-07:00" },
    { private: true },
  ] });
  expect(JSON.stringify(result)).not.toMatch(/secret|other/);
  expect(body(wire, 0)).toEqual({ scopes: [read] });
  expect(wire.mock.calls[3][0]).toBe(familyPath + "/events/master?$select=id,type,sensitivity,cancelledOccurrences");
});

it.each([{ type: "seriesMaster" }, { id: "wrong" }, { isOrganizer: false }, { isCancelled: true },
  { sensitivity: "private" }, { sensitivity: undefined }, { "@odata.etag": undefined }])(
  "prevents a write for a mismatched, private or stale target (%j)", async override => {
    const wire = mockHttpsSeq(grant(write), calendars, parent, json({ ...event, ...override }));
    const tool = registered({ ...profile([write], [edit]), maskPrivateFamilyEvents: true })[edit];
    expect(await call(tool, { ...target, subject: "Hi" })).toHaveProperty("error");
    expect(wire).toHaveBeenCalledTimes(4);
  });

it("verifies the event parent regardless of the calendar named by the caller", async () => {
  const wire = mockHttpsSeq(grant(write), calendars, json({ id: "C" }));
  const tool = registered({ ...profile([write], [cancel]), allowCalendarDeletion: true })[cancel];
  expect(await call(tool, target)).toMatchObject({ error: expect.stringMatching(/outside/) });
  expect(wire).toHaveBeenCalledTimes(3);
});

it("also protects private family events on legacy edits without an ACL", async () => {
  const wire = mockHttpsSeq(grant(write), parent, calendars, json({ sensitivity: "private" }));
  const tool = registered({ ...profile([write], []), maskPrivateFamilyEvents: true }).m365_calendars_update_event;
  expect(await call(tool, { event_id: event.id, subject: "Changed" })).toMatchObject({ error: expect.stringMatching(/Private/) });
  expect(wire).toHaveBeenCalledTimes(4);
});

it.each([["occurrence", "exception"], ["series", "seriesMaster"]])("edits only a confirmed %s", async (mode, type) => {
  const wire = mockHttpsSeq(grant(write), calendars, parent, json({ ...event, type }), json({ id: event.id }));
  const result = await call(registered(profile([write], [edit]))[edit],
    { ...target, target: mode, subject: "Updated", start: "2027-03-14T01:30", end: "2027-03-14T03:30" });
  expect(result).toMatchObject({ ok: true, target: mode });
  expect(body(wire, 0)).toEqual({ scopes: [write] });
  expect(wire.mock.calls[2][0]).toBe(GRAPH_BASE + "/me/events/E%3D/calendar?$select=id");
  expect(wire.mock.calls[3][0]).toContain(eventPath + "?$select=");
  expect(wire.mock.calls[4][0]).toBe(eventPath);
  expect(wire.mock.calls[4][1]).toMatchObject({ method: "PATCH", headers: { "If-Match": 'W/"revision"' } });
  expect(body(wire, 4)).toEqual({ subject: "Updated", start: { dateTime: "2027-03-14T01:30:00", timeZone: "Pacific Standard Time" },
    end: { dateTime: "2027-03-14T03:30:00", timeZone: "Pacific Standard Time" } });
});

it.each(["cancel", "accept", "decline"])("submits %s once to the verified event action", async verb => {
  const organizer = verb === "cancel";
  const wire = mockHttpsSeq(grant(write), calendars, parent, json({ ...event, isOrganizer: organizer }), ["", 202]);
  const tools = registered({ ...profile([write], [cancel, rsvp]), allowCalendarDeletion: true });
  const result = organizer ? await call(tools[cancel], { ...target, comment: "Changed" }) :
    await call(tools[rsvp], { ...target, response: verb, send_response: true, comment: "Changed" });
  expect(result).toMatchObject({ accepted: true, action: verb });
  expect(wire.mock.calls[4][0]).toBe(eventPath + "/" + verb);
  expect(wire.mock.calls[4][1].method).toBe("POST");
  expect(body(wire, 4)).toEqual(organizer ? { comment: "Changed" } : { sendResponse: true, comment: "Changed" });
  expect(wire).toHaveBeenCalledTimes(5);
});

it("does not replay a failed cancellation", async () => {
  const wire = mockHttpsSeq(grant(write), calendars, parent, json(event), json({ error: "private" }, 503));
  const tool = registered({ ...profile([write], [cancel]), allowCalendarDeletion: true })[cancel];
  expect(await call(tool, target)).toMatchObject({ error: expect.stringMatching(/503/) });
  expect(wire).toHaveBeenCalledTimes(5);
});

it("paginates master categories and scopes create, color and delete requests to one mailbox", async () => {
  const path = GRAPH_BASE + "/me/outlook/masterCategories";
  const continuation = path + "?%24skiptoken=Ab%2Bcd%3D";
  const row = { id: "c/=", displayName: "Project", color: "preset1" };
  const wire = mockHttpsSeq(grant(settings), page([], continuation), page([row]), grant(manage),
    json(row, 201), json({ ...row, color: "preset24" }), ["", 204]);
  const tools = registered(profile([manage], ["list", "create", "update", "delete"].map(verb => category + verb)));
  expect(await call(tools[category + "list"], {})).toMatchObject({ categories: [
    { category_id: "c/=", name: "Project", color: "preset1" }], count: 1, truncated: false });
  expect(await call(tools[category + "create"], { name: "Project", color: "preset1" })).toMatchObject({ ok: true });
  expect(await call(tools[category + "update"], { category_id: row.id, color: "preset24" })).toMatchObject({ ok: true });
  expect(await call(tools[category + "delete"], { category_id: row.id, confirm_category_id: row.id })).toMatchObject({ ok: true });
  expect(body(wire, 0)).toEqual({ scopes: [settings] });
  expect(body(wire, 3)).toEqual({ scopes: [manage] });
  expect([1, 2, 4, 5, 6].map(i => [wire.mock.calls[i][1].method, wire.mock.calls[i][0]])).toEqual([
    ["GET", path], ["GET", continuation], ["POST", path], ["PATCH", path + "/c%2F%3D"], ["DELETE", path + "/c%2F%3D"],
  ]);
  expect(body(wire, 4)).toEqual({ displayName: "Project", color: "preset1" });
  expect(body(wire, 5)).toEqual({ color: "preset24" });
});

it("isolates automatic reply settings, clears external text for none and never replays a failed PATCH", async () => {
  const initial = { status: "scheduled", externalAudience: "all",
    internalReplyMessage: "Away", externalReplyMessage: "Away", unrelated: "private" };
  const wire = mockHttpsSeq(grant(settings), json(initial), grant(manage), json({ error: "private" }, 503),
    json({ automaticRepliesSetting: { status: "disabled", externalAudience: "none" } }));
  const tools = registered(profile([manage], [inspect, automatic, disable]));
  expect(await call(tools[inspect], {})).toMatchObject({ status: "scheduled", external_audience: "all",
    internal_message: "Away", external_message: "Away" });
  expect(await call(tools[automatic], away)).toMatchObject({ error: expect.stringMatching(/503/) });
  expect(await call(tools[disable], { confirm_disable: true })).toMatchObject({ status: "disabled" });
  expect(wire).toHaveBeenCalledTimes(5);
  expect(wire.mock.calls[1][0]).toBe(GRAPH_BASE + "/me/mailboxSettings/automaticRepliesSetting");
  expect(body(wire, 0)).toEqual({ scopes: [settings] });
  expect(body(wire, 2)).toEqual({ scopes: [manage] });
  expect(body(wire, 3)).toMatchObject({ automaticRepliesSetting: { externalAudience: "none", externalReplyMessage: "" } });
  expect(body(wire, 4)).toEqual({ automaticRepliesSetting: { status: "disabled", externalAudience: "none" } });
});
