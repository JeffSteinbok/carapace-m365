import { Type, type Static } from "@sinclair/typebox";
import { Value } from "@sinclair/typebox/value";
import { graphId } from "@carapace/m365-graph-auth";
import { calendarEventPath, GRAPH_BASE } from "./graph-url.js";
import {
  graphGet, graphPatch, graphPost, httpRequest, readCollection, scopedCalendarPath,
  shareableSensitivity, type OutlookCalendarConfig,
} from "./handlers.js";
import { id, optionalTool, text } from "./optional-tool.js";
import { pacific, range, timePair, wallTime, windowFor } from "./pacific.js";

const calendar = Type.Union([Type.Literal("personal"), Type.Literal("family")]);
const view = Type.Object({ calendar, ...range });
type Window = ReturnType<typeof windowFor>;
type Interval = { start: number; end: number };

async function calendarView(access: string, path: string, window: Window, fields: string) {
  const params = new URLSearchParams({
    startDateTime: window.startDateTime, endDateTime: window.endDateTime, $top: "100", $select: fields,
  });
  // UTC distinguishes the two occurrences of 01:30 on a fall-back day.
  return (await readCollection(access, path + "/calendarView?" + params, "calendar", {
    headers: { Prefer: 'outlook.timezone="UTC"' },
  })).rows;
}

const utc = Type.Object({ timeZone: Type.Literal("UTC"), dateTime: Type.String({
  pattern: "^\\d{4}-\\d\\d-\\d\\dT\\d\\d:\\d\\d:\\d\\d(?:\\.\\d{1,7})?Z?$",
}) });

function instant(value: unknown) {
  if (!Value.Check(utc, value)) throw new Error("Missing UTC calendar time");
  const ms = Date.parse(value.dateTime.replace(/Z$/, "") + "Z");
  if (!Number.isFinite(ms) || new Date(ms).toISOString().slice(0, 19) !== value.dateTime.slice(0, 19)) {
    throw new Error("Invalid calendar time");
  }
  return ms;
}

function interval(row: Record<string, unknown>) {
  const start = instant(row.start);
  const end = instant(row.end);
  if (end <= start) throw new Error("Invalid calendar interval");
  return { start, end };
}

function merged(intervals: Interval[]) {
  const result: Interval[] = [];
  for (const item of intervals.sort((a, b) => a.start - b.start)) {
    const last = result.at(-1);
    if (last && last.end >= item.start) last.end = Math.max(last.end, item.end);
    else result.push(item);
  }
  return result.map(({ start, end }) => ({ start: pacific(start), end: pacific(end) }));
}

const freeBusy = optionalTool("m365_calendars_free_busy", "Read masked Pacific availability",
  "Return only merged busy intervals on one permitted calendar for up to 31 inclusive Pacific days. Gaps are free.",
  ["Calendars.ReadBasic"], view, async (params, token, config) => {
    const window = windowFor(params);
    const access = await token();
    const path = await scopedCalendarPath(access, config, params.calendar);
    const rows = await calendarView(access, path, window, "start,end,showAs,isCancelled");
    const busy: Interval[] = [];
    for (const row of rows) {
      if (row.isCancelled === true || row.showAs === "free" || row.showAs === "workingElsewhere") continue;
      const event = interval(row);
      const start = Math.max(event.start, window.start);
      const end = Math.min(event.end, window.end);
      if (end > start) busy.push({ start, end });
    }
    return { ...params, busy: merged(busy), truncated: false };
  }, { calendar: "read" });

const email = Type.String({ pattern: "^[^\\s@,;<>]+@[^\\s@,;<>]+$", maxLength: 320 });
const slotMs = 30 * 60_000;
const utcTime = (ms: number) => ({ dateTime: new Date(ms).toISOString().slice(0, 19), timeZone: "UTC" });

const schedule = optionalTool("m365_calendars_get_schedule", "Check work availability",
  "Work only. Check 1–20 addresses for up to 31 inclusive Pacific days. Unknown schedules must not be treated as free.",
  ["Calendars.ReadBasic"], Type.Object({ ...range, schedules: Type.Array(email, { minItems: 1, maxItems: 20 }) }),
  async (params, token) => {
    const { start, end } = windowFor(params);
    const schedules = params.schedules.map(address => address.toLowerCase());
    if (new Set(schedules).size !== schedules.length) throw new Error("Duplicate schedule address");
    const result = await graphPost(await token(), "/me/calendar/getSchedule", {
      schedules, startTime: utcTime(start), endTime: utcTime(end), availabilityViewInterval: 30,
    }) as Record<string, unknown>;
    const rows = result.value;
    if (!Array.isArray(rows) || result["@odata.nextLink"] !== undefined) throw new Error("Incomplete work schedules");
    // Never pass Graph scheduleItems, error strings, names or working hours through.
    return { after: params.after, before: params.before, schedules: schedules.map(address => {
      const matches = rows.filter(row => typeof row?.scheduleId === "string" && row.scheduleId.toLowerCase() === address);
      const slots = matches[0]?.availabilityView;
      if (matches.length !== 1 || matches[0].error || typeof slots !== "string" ||
          slots.length !== (end - start) / slotMs || /[^0123]/.test(slots)) {
        return { address, status: "unknown" };
      }
      const busy: Interval[] = [];
      for (let i = 0; i < slots.length; i++) {
        if (slots[i] !== "0") busy.push({ start: start + i * slotMs, end: start + (i + 1) * slotMs });
      }
      return { address, status: "known", busy: merged(busy) };
    }) };
  }, { calendar: "read", workOnly: true });

const eventType = Type.Union([
  Type.Literal("singleInstance"), Type.Literal("seriesMaster"), Type.Literal("occurrence"), Type.Literal("exception"),
]);
const eventInfo = Type.Object({
  id, type: eventType, isCancelled: Type.Boolean(), sensitivity: Type.Optional(Type.String()),
  seriesMasterId: Type.Optional(Type.Union([id, Type.Null()])),
  originalStart: Type.Optional(Type.Union([Type.String(), Type.Null()])),
});

function privateFamily(config: OutlookCalendarConfig, key: string, sensitivity: unknown) {
  return key === "family" && config.maskPrivateFamilyEvents && !shareableSensitivity(sensitivity);
}

async function eventPath(access: string, calendarPath: string, mailboxPath: string) {
  // Event IDs are mailbox-wide. Verify the actual parent independently
  // before inspecting or changing any ID supplied by the caller.
  const parent = await graphGet(access, mailboxPath + "/calendar?$select=id") as Record<string, unknown>;
  if (!Value.Check(id, parent.id) || "/me/calendars/" + graphId(parent.id) !== calendarPath) {
    throw new Error("Event is outside the selected calendar");
  }
  return calendarPath + mailboxPath.slice("/me".length);
}

const instances = optionalTool("m365_calendars_instances", "Inspect occurrences and exceptions",
  "List event IDs, occurrence types, series IDs and Pacific times. Optionally specify series_id to include series-wide cancellation keys.",
  ["Calendars.Read"], Type.Object({ ...view.properties, series_id: Type.Optional(id) }),
  async (params, token, config) => {
    const window = windowFor(params);
    const series = params.series_id && calendarEventPath(params.series_id);
    const access = await token();
    const path = await scopedCalendarPath(access, config, params.calendar);
    let cancelled_occurrences: string[] | undefined;
    if (series) {
      const masterPath = await eventPath(access, path, series);
      const master = await graphGet(access, masterPath +
        "?$select=id,type,sensitivity,cancelledOccurrences") as Record<string, unknown>;
      if (master.id !== params.series_id || master.type !== "seriesMaster" ||
          privateFamily(config, params.calendar, master.sensitivity) ||
          !Value.Check(Type.Array(id), master.cancelledOccurrences)) {
        throw new Error("Could not verify the series and its cancellations");
      }
      cancelled_occurrences = master.cancelledOccurrences;
    }
    const rows = await calendarView(access, path, window,
      "id,type,seriesMasterId,originalStart,isCancelled,sensitivity,start,end");
    const events = [];
    for (const row of rows) {
      if (!Value.Check(eventInfo, row) || row.type === "seriesMaster" ||
          (row.type !== "singleInstance" && !row.seriesMasterId)) throw new Error("Invalid calendar instance");
      if (params.series_id && row.seriesMasterId !== params.series_id) continue;
      const { start, end } = interval(row);
      const times = { start: pacific(start), end: pacific(end) };
      if (privateFamily(config, params.calendar, row.sensitivity)) {
        events.push({ ...times, private: true });
        continue;
      }
      const original = row.originalStart;
      events.push({ ...times, event_id: row.id, type: row.type, series_id: row.seriesMasterId,
        cancelled: row.isCancelled, original_start: typeof original === "string" && original.endsWith("Z")
          ? pacific(instant({ dateTime: original, timeZone: "UTC" })) : undefined });
    }
    return { ...params, events, cancelled_occurrences, truncated: false };
  }, { calendar: "read" });

const target = Type.Object({
  calendar, event_id: id, target: Type.Union([Type.Literal("single"), Type.Literal("occurrence"), Type.Literal("series")]),
  confirm_event_id: id,
});
const writable = Type.Intersect([eventInfo, Type.Object({
  isOrganizer: Type.Boolean(), "@odata.etag": Type.String({ pattern: '^(?:W/)?"[A-Za-z0-9+/=_-]{1,2048}"$' }),
})]);

async function checkedEvent(params: Static<typeof target>, token: () => Promise<string>, config: OutlookCalendarConfig,
  organizer: boolean) {
  if (params.event_id !== params.confirm_event_id) throw new Error("Confirm the exact event ID");
  const mailboxPath = calendarEventPath(params.event_id);
  const access = await token();
  const calendarPath = await scopedCalendarPath(access, config, params.calendar);
  const path = await eventPath(access, calendarPath, mailboxPath);
  const event = await graphGet(access, path + "?$select=id,type,seriesMasterId,isOrganizer,isCancelled,sensitivity");
  if (!Value.Check(writable, event) || event.id !== params.event_id || event.isCancelled ||
      event.isOrganizer !== organizer || privateFamily(config, params.calendar, event.sensitivity)) {
    throw new Error("Cannot verify event, role or access. Check Outlook.");
  }
  const actual = event.type === "seriesMaster" ? "series" : event.type === "singleInstance" ? "single" : "occurrence";
  if (actual !== params.target || (actual === "occurrence" && (!event.seriesMasterId || event.seriesMasterId === event.id))) {
    throw new Error("Target does not match the event type. Use the exact occurrence or series master ID.");
  }
  return { access, path, headers: { "If-Match": event["@odata.etag"] } };
}

const edit = optionalTool("m365_calendars_edit", "Edit a specific occurrence, series or event",
  "Organizer only. Confirm the target with the user first. Editing a series can affect exceptions and notify attendees.",
  ["Calendars.ReadWrite"], Type.Object({ ...target.properties, subject: Type.Optional(text), location: Type.Optional(text),
    start: Type.Optional(wallTime), end: Type.Optional(wallTime) }),
  async (params, token, config) => {
    const { subject, location, start, end } = params;
    if (!!start !== !!end || !(subject || location || start)) throw new Error("Supply a subject, location or paired start and end");
    const patch = { subject, location: location && { displayName: location }, ...(start && end && timePair(start, end)) };
    const { access, path, headers } = await checkedEvent(params, token, config, true);
    const result = await graphPatch(access, path, patch, headers) as Record<string, unknown>;
    if (result.id !== params.event_id) throw new Error("Unverified edit. Check Outlook before retrying.");
    return { ok: true, event_id: params.event_id, target: params.target };
  }, { calendar: "write" });

async function action(params: Static<typeof target>, token: () => Promise<string>, config: OutlookCalendarConfig,
  verb: "cancel" | "accept" | "tentativelyAccept" | "decline", body: object) {
  const { access, path, headers } = await checkedEvent(params, token, config, verb === "cancel");
  const res = await httpRequest("POST", GRAPH_BASE + path + "/" + verb, access, JSON.stringify(body), headers);
  if (res.status !== 202) throw new Error("Unverified response. Check Outlook before retrying.");
  return { accepted: true, action: verb, event_id: params.event_id, target: params.target };
}

const cancel = optionalTool("m365_calendars_cancel", "Cancel an organizer meeting",
  "After user confirmation, cancel the exact event, occurrence or entire series. Graph sends cancellations to attendees.",
  ["Calendars.ReadWrite"], Type.Object({ ...target.properties, comment: Type.Optional(text) }),
  async (params, token, config) => action(params, token, config, "cancel", { comment: params.comment ?? "" }),
  { calendar: "write", cancellation: true });

const rsvp = optionalTool("m365_calendars_rsvp", "Respond to a meeting",
  "Confirm the invitation, response and whether to notify the organizer. Declining may remove the event from the calendar.",
  ["Calendars.ReadWrite"], Type.Object({ ...target.properties,
    response: Type.Union([Type.Literal("accept"), Type.Literal("tentative"), Type.Literal("decline")]),
    send_response: Type.Boolean(), comment: Type.Optional(text),
  }),
  async (params, token, config) => {
    if (!params.send_response && params.comment) throw new Error("A comment requires send_response");
    const verb = params.response === "tentative" ? "tentativelyAccept" : params.response;
    const result = await action(params, token, config, verb, { sendResponse: params.send_response, comment: params.comment });
    return { ...result, send_response: params.send_response };
  }, { calendar: "write" });

export const calendarTools = [freeBusy, schedule, instances, edit, cancel, rsvp];
