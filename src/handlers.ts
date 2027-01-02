/**
 * Outlook Calendar — core handlers.
 *
 * Pure logic with no knowledge of how it's invoked (plugin vs CLI).
 * Config is passed in; handlers never read env vars or plugin APIs directly.
 */

import { MAIL_COUNT_LIMIT, MAIL_REQUEST_LIMIT, readApprovedFiles, type TransferContext } from "./local-file.js";
import { composeMailBody, textToHtml, type MailSignature, type SignatureOptions } from "./mail-signature.js";
import { createHash } from "node:crypto";
import { resolve } from "node:path";
import {
  GraphTokenManager,
  graphRequest,
  getDisallowedGraphScopes,
  checkMicrosoftApp,
  graphId,
  graphError,
  isM365FeatureEnabled,
  type GraphTokenManagerOptions,
} from "@carapace/m365-graph-auth";
import { DEFAULT_DIRECT_TOKEN_STATE_PATH, DirectTokenStateStore } from "./direct-token-state.js";
import { calendarEventPath, continuationPath, GRAPH_BASE } from "./graph-url.js";

// ---------------------------------------------------------------------------
// Types
// ---------------------------------------------------------------------------

export interface OutlookCalendarConfig {
  accountId?: string;
  clientId: string;
  clientSecret: string;
  refreshToken: string;
  tenant: string;
  tokenBrokerUrl: string;
  tokenBrokerSecret: string;
  directTokenStatePath: string;
  features: string[];
  oneDriveDeniedPaths?: string[];
  attachmentSaveDirectory?: string;
  mailSignature?: MailSignature;
  transferContext?: TransferContext;
  personalCalendarNames: string[];
  familyCalendarNames: string[];
  familyCalendarIdHash?: string;
  maskPrivateFamilyEvents?: boolean;
}

// ---------------------------------------------------------------------------
// Constants
// ---------------------------------------------------------------------------

const PAGE_LIMIT = 50;
const GRAPH_JSON_LIMIT = 8 * 1024 * 1024;
const SAVE_FILE_LIMIT = 25 * 1024 * 1024;
const SAVE_TOTAL_LIMIT = 50 * 1024 * 1024;
const SAVE_COUNT_LIMIT = 20;
const SCOPES = {
  calendarRead: ["Calendars.Read"],
  calendarWrite: ["Calendars.ReadWrite"],
  mailRead: ["Mail.Read"],
  mailSend: ["Mail.Send"],
  mailWrite: ["Mail.ReadWrite"],
  tasksRead: ["Tasks.Read"],
  tasksWrite: ["Tasks.ReadWrite"],
} as const;
const CALENDAR_DEFAULTS: Record<string, string[]> = {
  personal: ["calendar", "personal"],
  family: ["family v2", "your family", "family"],
};
const TASK_LIST_DEFAULTS = ["tasks", "to do"];

function taskReadScopes(config: OutlookCalendarConfig): readonly string[] {
  return isM365FeatureEnabled(config.features, "Tasks.ReadWrite")
    ? SCOPES.tasksWrite
    : SCOPES.tasksRead;
}

// ---------------------------------------------------------------------------
// HTTP helpers
// ---------------------------------------------------------------------------

function httpGet(url: string, token: string, extraHeaders: Record<string, string> = {}, maxResponseBytes?: number): Promise<{ status: number; data: string }> {
  return httpRequest("GET", url, token, undefined, extraHeaders, maxResponseBytes);
}

function httpPostJson(url: string, token: string, body: string): Promise<{ status: number; data: string }> {
  return httpRequest("POST", url, token, body);
}

export async function httpRequest(
  method: "GET" | "POST" | "PATCH" | "DELETE",
  url: string,
  token: string,
  body?: string,
  extraHeaders: Record<string, string> = {},
  maxResponseBytes = GRAPH_JSON_LIMIT,
): Promise<{ status: number; data: string }> {
  const headers: Record<string, string> = {
    Authorization: `Bearer ${token}`,
    Accept: "application/json",
    ...extraHeaders,
  };
  if (body !== undefined) headers["Content-Type"] ??= "application/json";
  if (body !== undefined && Buffer.byteLength(body) > GRAPH_JSON_LIMIT) {
    throw new Error("Microsoft Graph request exceeds 8 MiB");
  }
  const response = await graphRequest({ method, url, headers, body, maxResponseBytes });
  if (response.status === 401) invalidateGraphToken(token);
  if (response.status < 200 || response.status >= 300) throw graphError(response.status, response.body);
  return { status: response.status, data: response.body.toString("utf8") };
}

// ---------------------------------------------------------------------------
// Token / Graph
// ---------------------------------------------------------------------------

const tokenManagers = new Map<string, GraphTokenManager>();

function getAuthConfigError(config: OutlookCalendarConfig): string | undefined {
  if (config.tokenBrokerUrl) {
    return config.tokenBrokerSecret
      ? undefined
      : "M365_TOKEN_BROKER_SECRET must be set when a token broker is configured";
  }
  if (!config.clientId) {
    return "Set M365_CLIENT_ID and M365_REFRESH_TOKEN, or configure the token broker";
  }
  return undefined;
}

export function tokenManagerKey(config: OutlookCalendarConfig): string {
  const mode = config.tokenBrokerUrl ? "broker" : "direct";
  const identity = config.tokenBrokerUrl
    ? {
        tokenBrokerUrl: config.tokenBrokerUrl,
        tokenBrokerSecret: config.tokenBrokerSecret,
      }
    : {
        clientId: config.clientId,
        clientSecret: config.clientSecret,
        tenant: config.tenant,
        directTokenStatePath: config.directTokenStatePath,
      };
  const digest = createHash("sha256").update(JSON.stringify([config.accountId, identity])).digest("hex");
  return `${mode}:${digest}`;
}

function getTokenManager(config: OutlookCalendarConfig): GraphTokenManager {
  const key = tokenManagerKey(config);
  let manager = tokenManagers.get(key);
  if (!manager) {
    let options: GraphTokenManagerOptions;
    if (config.tokenBrokerUrl) {
      options = {
        tokenBrokerUrl: config.tokenBrokerUrl,
        tokenBrokerSecret: config.tokenBrokerSecret,
      };
    } else {
      const store = new DirectTokenStateStore(config.directTokenStatePath);
      const persistedToken = store.load().refreshToken;
      const refreshToken = persistedToken || config.refreshToken;
      if (!refreshToken) {
        throw new Error(
          "Set M365_REFRESH_TOKEN or configure the token broker",
        );
      }
      if (!persistedToken) store.save({ refreshToken });
      options = {
        clientId: config.clientId,
        clientSecret: config.clientSecret || undefined,
        refreshToken,
        tenant: config.tenant,
        onRefreshToken: async (rotatedToken) => {
          store.save({ refreshToken: rotatedToken });
        },
      };
    }
    manager = new GraphTokenManager(options);
    tokenManagers.set(key, manager);
  }
  return manager;
}

export async function getGraphAccessToken(
  config: OutlookCalendarConfig,
  scopes: readonly string[],
): Promise<string> {
  if (getDisallowedGraphScopes(scopes, config.features).length) {
    throw new Error("Requested access is disabled for this Microsoft 365 account");
  }
  if (!config.tokenBrokerUrl) {
    checkMicrosoftApp(config.tenant, config.clientId);
    if (config.tenant.toLowerCase() !== "consumers" && resolve(config.directTokenStatePath) === DEFAULT_DIRECT_TOKEN_STATE_PATH) {
      throw new Error("Set a separate directTokenStatePath for this Microsoft tenant");
    }
  }
  const configError = getAuthConfigError(config);
  if (configError) throw new Error(configError);
  return getTokenManager(config).getAccessToken(scopes);
}

export function invalidateGraphToken(token: string): void {
  for (const manager of tokenManagers.values()) manager.invalidateAccessToken(token);
}

function parseGraphJson<T = unknown>(data: string): T {
  let result;
  try {
    result = JSON.parse(data);
  } catch {
    throw new Error("Microsoft Graph returned invalid JSON");
  }
  if (!result || typeof result !== "object" || result.error) {
    throw new Error("Microsoft Graph returned an invalid response");
  }
  return result;
}

export async function graphGet(token: string, path: string, extraHeaders: Record<string, string> = {}, maxResponseBytes?: number): Promise<unknown> {
  const res = await httpGet(`${GRAPH_BASE}${path}`, token, extraHeaders, maxResponseBytes);
  return parseGraphJson(res.data);
}

type GraphRow = Record<string, unknown>;

export async function readCollection(token: string, initial: string, resource: string, options: {
  headers?: Record<string, string>;
  limit?: number;
  matches?: (row: GraphRow) => boolean;
  verifyPage?: () => Promise<void>;
  maxResponseBytes?: number;
} = {}) {
  const rows: GraphRow[] = [];
  const seen = new Set<string>();
  let path = initial;
  const calendar = resource === "calendar";
  const invalid = calendar ? "Microsoft Graph returned an invalid calendar continuation link"
    : `Invalid Microsoft Graph ${resource} continuation link`;
  for (;;) {
    seen.add(path);
    const page = await graphGet(token, path, options.headers, options.maxResponseBytes) as GraphRow;
    if (options.verifyPage) await options.verifyPage();
    if (!Array.isArray(page.value) || page.value.some(row => !row || typeof row !== "object" || Array.isArray(row))) {
      throw new Error(calendar ? "Microsoft Graph did not return a calendar page"
        : `Invalid Microsoft Graph ${resource === "mail" ? "mail search" : resource} response`);
    }
    const next = page["@odata.nextLink"];
    if (next !== undefined && typeof next !== "string") throw new Error(invalid);
    const continuation = next === undefined ? undefined : continuationPath(next, initial, invalid);
    if (continuation && seen.has(continuation)) {
      throw new Error(`Microsoft Graph repeated a ${resource} continuation link during pagination`);
    }
    for (const row of page.value) {
      if (options.matches && !options.matches(row)) continue;
      if (rows.length === options.limit) return { rows, truncated: true };
      rows.push(row);
    }
    if (!continuation) return { rows, truncated: false };
    if (rows.length === options.limit || seen.size >= PAGE_LIMIT) {
      // Calendar windows and lookup tables feed access checks and writes.
      // Never use a partial set for those operations.
      if (!options.limit) throw new Error(`Microsoft Graph ${resource} query exceeded the ${PAGE_LIMIT}-page limit`);
      return { rows, truncated: true };
    }
    path = continuation;
  }
}

export async function graphPost(token: string, path: string, body: unknown): Promise<unknown> {
  const bodyStr = JSON.stringify(body);
  const res = await httpPostJson(`${GRAPH_BASE}${path}`, token, bodyStr);
  if (!res.data || res.data.trim() === "") return { success: true };
  return parseGraphJson(res.data);
}

export async function graphPatch(token: string, path: string, body: unknown, headers?: Record<string, string>): Promise<unknown> {
  const bodyStr = JSON.stringify(body);
  const { data } = await httpRequest("PATCH", `${GRAPH_BASE}${path}`, token, bodyStr, headers);
  if (!data || data.trim() === "") return { success: true };
  return parseGraphJson(data);
}

function esc(s: string): string { return s.replace(/'/g, "''"); }

export function formatMessage(m: Record<string, unknown>, includeBody = false): Record<string, unknown> {
  const from = (m.from as Record<string, Record<string, string>>)?.emailAddress ?? {};
  const result: Record<string, unknown> = {
    id: m.id,
    subject: m.subject ?? "(no subject)",
    from: `${from.name ?? ""}${from.address ? ` <${from.address}>` : ""}`.trim(),
    received: String(m.receivedDateTime ?? "").slice(0, 10),
    is_read: m.isRead,
    has_attachments: m.hasAttachments,
  };
  if (includeBody) result.body_preview = (m.bodyPreview as string ?? "").slice(0, 500);
  return result;
}

function stripHtml(input: string): string {
  return input.replace(/<[^>]+>/g, " ").replace(/\s+/g, " ").trim();
}

export function formatTask(task: Record<string, unknown>): Record<string, unknown> {
  const due = task.dueDateTime as Record<string, string> | undefined;
  const reminder = task.reminderDateTime as Record<string, string> | undefined;
  const body = task.body as Record<string, string> | undefined;
  const bodyContent = body?.content ?? "";
  return {
    id: String(task.id ?? ""),
    title: String(task.title ?? "No title"),
    status: String(task.status ?? "notStarted"),
    importance: String(task.importance ?? "normal"),
    created: String(task.createdDateTime ?? ""),
    last_modified: String(task.lastModifiedDateTime ?? ""),
    due: due?.dateTime ? { dateTime: due.dateTime, timeZone: due.timeZone ?? "" } : null,
    reminder: reminder?.dateTime ? { dateTime: reminder.dateTime, timeZone: reminder.timeZone ?? "" } : null,
    notes: bodyContent ? (body?.contentType === "html" ? stripHtml(bodyContent) : bodyContent) : "",
  };
}

async function listTaskLists(token: string): Promise<Array<Record<string, unknown>>> {
  return (await readCollection(token, "/me/todo/lists?$top=100", "task lists")).rows;
}

export async function resolveTaskList(
  token: string,
  selector?: string,
): Promise<{ id: string; name: string; lists: Array<Record<string, unknown>> }> {
  const lists = await listTaskLists(token);
  if (!lists.length) {
    throw new Error("No Microsoft To Do lists found");
  }
  const sel = selector?.trim().toLowerCase();
  const byId = selector ? lists.find(l => String(l.id ?? "") === selector) : undefined;
  const matches = sel ? lists.filter(l => String(l.displayName ?? "").trim().toLowerCase() === sel) : [];
  if (!byId && matches.length > 1) throw new Error("Ambiguous task list. Specify the list ID.");
  const byName = matches[0];
  if (sel && !byId && !byName) throw new Error("Task list not found. Check the list and account.");
  const byDefault = lists.find(l => TASK_LIST_DEFAULTS.includes(String(l.displayName ?? "").trim().toLowerCase()));
  const chosen = byId ?? byName ?? byDefault ?? lists[0];
  if (!chosen?.id) {
    throw new Error("Unable to resolve Microsoft To Do list");
  }
  return {
    id: String(chosen.id),
    name: String(chosen.displayName ?? chosen.id),
    lists,
  };
}

// ---------------------------------------------------------------------------
// Helpers
// ---------------------------------------------------------------------------

export function shareableSensitivity(value: unknown): boolean {
  return typeof value === "string" && ["normal", "personal", "confidential"].includes(value.toLowerCase());
}

function formatSharedFamilyEvent(event: Record<string, unknown>): Record<string, unknown> {
  const formatted = formatEvent(event);
  if (shareableSensitivity(event.sensitivity)) return formatted;
  return { subject: "busy (private)", start: formatted.start, end: formatted.end, show_as: "busy" };
}

function utcToLocal(s: string): string {
  try {
    const dt = new Date(s.slice(0, 19) + "Z");
    return dt.toLocaleString("en-US", { year: "numeric", month: "2-digit", day: "2-digit", hour: "numeric", minute: "2-digit", hour12: true });
  } catch { return s.slice(0, 16); }
}

function formatEvent(e: Record<string, unknown>): Record<string, unknown> {
  const start = (e.start as Record<string, string>); const end = (e.end as Record<string, string>);
  const tz = start?.timeZone ?? "UTC";
  const fmtTime = (s: string) => tz === "UTC" ? utcToLocal(s) : s.slice(0, 16);
  const attendees = ((e.attendees ?? []) as Array<Record<string, unknown>>).map(a => {
    const ea = (a.emailAddress ?? {}) as Record<string, string>;
    return { name: ea.name ?? "", email: ea.address ?? "", status: ((a.status as Record<string, string>)?.response ?? "none"), type: String(a.type ?? "required") };
  });
  const result: Record<string, unknown> = {
    id: String(e.id ?? ""),
    subject: String(e.subject ?? "No subject"), start: fmtTime(start?.dateTime ?? ""), end: fmtTime(end?.dateTime ?? ""),
    location: ((e.location as Record<string, string>)?.displayName || "No location"),
    organizer: ((e.organizer as Record<string, Record<string, string>>)?.emailAddress?.name || ((e.organizer as Record<string, Record<string, string>>)?.emailAddress?.address ?? "")),
    my_status: ((e.responseStatus as Record<string, string>)?.response ?? "none"), show_as: String(e.showAs ?? "busy"),
    is_all_day: Boolean(e.isAllDay),
    ...(typeof e.sensitivity === "string" ? { sensitivity: e.sensitivity } : {}),
  };
  if (attendees.length) result.attendees = attendees;
  const bodyObj = e.body as Record<string, string> | undefined;
  const bodyContent = bodyObj?.content;
  const bodyType = bodyObj?.contentType ?? "html";
  if (bodyContent && bodyContent.trim()) {
    let plainText: string;
    if (bodyType === "text") {
      plainText = bodyContent.replace(/\s+/g, " ").trim();
    } else {
      // HTML body: strip tags first, then collapse whitespace only.
      // Entity sequences (&amp; &lt; etc.) are left as-is — they are HTML
      // artefacts that don't need unescaping for plain-text display.
      plainText = bodyContent.replace(/<[^>]+>/g, " ").replace(/\s+/g, " ").trim();
    }
    if (plainText.length > 0) result.body = plainText;
  }
  return result;
}

const ambiguousCalendar = "Ambiguous calendar mapping. Check personal and family calendar names and the Outlook default.";

// Resolve both roles together, even when ACLs allow only one. Name priority
// selects a calendar within a role but must never override a cross-role match.
async function calendarRoutes(token: string, config: OutlookCalendarConfig) {
  const { rows } = await readCollection(token, "/me/calendars?$select=id,name,isDefaultCalendar&$top=50", "calendar");
  const pin = config.familyCalendarIdHash;
  const byName = new Map<string, string>();
  const byId = new Map<string, string>();
  let defaultId: string | undefined;
  for (const { name, id, isDefaultCalendar } of rows) {
    if (typeof name !== "string" || !name.trim() || typeof id !== "string" || !id.trim() ||
        (isDefaultCalendar !== undefined && typeof isDefaultCalendar !== "boolean")) {
      throw new Error("Invalid Microsoft Graph calendar");
    }
    const key = name.trim().toLowerCase();
    if ((byName.has(key) && (pin !== undefined || byName.get(key) !== id)) ||
        (byId.has(id) && byId.get(id) !== key)) {
      throw new Error(ambiguousCalendar);
    }
    byName.set(key, id);
    byId.set(id, key);
    if (isDefaultCalendar) {
      if (defaultId && defaultId !== id) throw new Error(ambiguousCalendar);
      defaultId = id;
    }
  }

  const matches = (names: string[]) => names.map(name => byName.get(name)).filter((id): id is string => !!id);
  const personal = matches([...config.personalCalendarNames, ...CALENDAR_DEFAULTS.personal]);
  const family = matches([...config.familyCalendarNames, ...CALENDAR_DEFAULTS.family]);
  const familyIds = new Set(family);
  if (personal.some(id => familyIds.has(id))) throw new Error(ambiguousCalendar);

  // The implicit personal route is Graph's actual default, whose name can
  // be localized or overridden. Never guess that ID from a display name.
  if (pin !== undefined) {
    // All aliases still participate in collision checks. Only the first
    // configured name AND its independently verified ID can route traffic.
    const required = byName.get(config.familyCalendarNames[0]);
    if (!required || createHash("sha256").update(required).digest("hex") !== pin ||
        !defaultId || personal[0] !== defaultId) throw new Error(ambiguousCalendar);
  }
  if (!defaultId || pin !== undefined) {
    const current = await graphGet(token, "/me/calendar?$select=id") as GraphRow;
    if (typeof current.id !== "string" || !byId.has(current.id) || (defaultId && current.id !== defaultId)) {
      throw new Error("Cannot verify the default Outlook calendar");
    }
    defaultId = current.id;
  }
  if (familyIds.has(defaultId) || rows.some(row => row.id === defaultId && row.isDefaultCalendar === false)) {
    throw new Error(ambiguousCalendar);
  }
  const ids = new Map([["personal", personal[0]], ["family", family[0]], ["default", defaultId]]);
  return { ids, byId, familyIds };
}

export async function scopedCalendarPath(token: string, config: OutlookCalendarConfig, key: string) {
  const { ids } = await calendarRoutes(token, config);
  const selected = ids.get(key);
  if (!selected) throw new Error("Calendar not found. Check the configured calendar names.");
  return "/me/calendars/" + graphId(selected);
}

// ---------------------------------------------------------------------------
// Unified config (superset of mail + calendar configs)
// ---------------------------------------------------------------------------

export type OutlookConfig = OutlookCalendarConfig;
export type OutlookMailConfig = OutlookConfig;
/** Resolve ISO datetime + optional timezone into a Graph dateTimeTimeZone object. */
function toGraphDateTime(isoStr: string, timezone: string): { dateTime: string; timeZone: string } {
  // Strip any trailing Z or offset — Graph wants wall-clock in the given tz
  const dt = isoStr.replace(/Z$/, "").replace(/[+-]\d{2}:\d{2}$/, "");
  return { dateTime: dt.length === 16 ? `${dt}:00` : dt, timeZone: timezone };
}

/** Parse duration string like "1h", "30m", "1.5h", "2h30m" into minutes. */
function parseDurationMinutes(s: string): number {
  const hours = s.match(/(\d+(?:\.\d+)?)\s*h/i);
  const mins = s.match(/(\d+(?:\.\d+)?)\s*m(?!o)/i); // avoid matching 'month'
  let total = 0;
  if (hours) total += parseFloat(hours[1]) * 60;
  if (mins) total += parseFloat(mins[1]);
  if (!hours && !mins) {
    const num = parseFloat(s);
    if (!isNaN(num)) total = num; // bare number treated as minutes
  }
  return Math.round(total);
}

/** Add minutes to an ISO datetime string (wall-clock, no tz offset). */
function addMinutes(isoStr: string, minutes: number): string {
  const clean = isoStr.replace(/Z$/, "").replace(/[+-]\d{2}:\d{2}$/, "");
  const d = new Date(clean + "Z");
  d.setUTCMinutes(d.getUTCMinutes() + minutes);
  return d.toISOString().slice(0, 19);
}

// ---------------------------------------------------------------------------
// Handlers
// ---------------------------------------------------------------------------

export async function fetchCalendar(
  config: OutlookCalendarConfig,
  params: { calendar?: string; days?: number; calendars?: string[] },
): Promise<unknown> {
  const authError = getAuthConfigError(config);
  if (authError) return { error: authError };
  const calendar = params.calendar ?? "all";
  const days = params.days ?? 7;
  const token = await getGraphAccessToken(config, SCOPES.calendarRead);
  const { ids } = await calendarRoutes(token, config);
  const start = todayLocalDate();
  const end = addDays(start, days);
  // `calendars` (set by the access-control layer) narrows "all" to the readable keys.
  const keys = params.calendars ?? (calendar === "all" ? ["personal", "family"] : [calendar]);
  const results: Record<string, unknown> = {};
  for (const key of keys) {
    const calId = ids.get(key);
    if (!calId) { results[key] = { label: key, error: "Calendar not found. Check the configured calendar names.", events: [] }; continue; }
    const qp = new URLSearchParams({ "$select": "id,subject,start,end,location,organizer,attendees,responseStatus,showAs,isAllDay,body,sensitivity", "$orderby": "start/dateTime", "$top": "100", startDateTime: queryMidnight(start), endDateTime: queryMidnight(end) }).toString();
    const events = (await readCollection(token, `/me/calendars/${graphId(calId)}/calendarView?${qp}`, "calendar")).rows.map(key === "family" && config.maskPrivateFamilyEvents ? formatSharedFamilyEvent : formatEvent);
    results[key] = { label: key === "personal" ? "Personal" : "Family", count: events.length, truncated: false, start_date: start, end_date: end, events };
  }
  return results;
}

export interface CreateEventParams {
  subject: string;
  start: string;
  is_all_day?: boolean;
  show_as?: string;
  duration?: string;
  end?: string;
  timezone?: string;
  location?: string;
  description?: string;
  attendees?: string[];
  calendar?: string;
}

export async function createEvent(
  config: OutlookCalendarConfig,
  params: CreateEventParams,
): Promise<unknown> {
  const authError = getAuthConfigError(config);
  if (authError) return { error: authError };
  if (!params.subject) return { error: "subject is required" };
  if (!params.start) return { error: "start is required" };

  const timezone = params.timezone ?? "America/Los_Angeles";
  const token = await getGraphAccessToken(config, SCOPES.calendarWrite);

  // Resolve end time
  let endIso: string;
  if (params.end) {
    endIso = params.end;
  } else {
    const durationMins = parseDurationMinutes(params.duration ?? "1h");
    endIso = addMinutes(params.start, durationMins);
  }

  // Resolve calendar ID
  const calKey = params.calendar ?? "personal";
  const calendarPath = await scopedCalendarPath(token, config, calKey);

  const body: Record<string, unknown> = { subject: params.subject };
  if (params.is_all_day) {
    // Graph requires all-day events to sit on midnight boundaries with an
    // exclusive end, i.e. the midnight after the last day the event covers.
    const startDay = params.start.slice(0, 10);
    const lastDay = params.end ? params.end.slice(0, 10) : startDay;
    body.isAllDay = true;
    body.start = { dateTime: `${startDay}T00:00:00`, timeZone: timezone };
    body.end = { dateTime: `${addDays(lastDay, 1)}T00:00:00`, timeZone: timezone };
  } else {
    body.start = toGraphDateTime(params.start, timezone);
    body.end = toGraphDateTime(endIso, timezone);
  }
  // Outlook shows all-day events as Free by default; keep that unless asked.
  if (params.show_as) body.showAs = params.show_as;
  else if (params.is_all_day) body.showAs = "free";
  if (params.location) body.location = { displayName: params.location };
  if (params.description) body.body = { contentType: "text", content: params.description };
  if (params.attendees?.length) {
    body.attendees = params.attendees.map(email => ({
      emailAddress: { address: email },
      type: "required",
    }));
  }

  const res = await httpPostJson(`${GRAPH_BASE}${calendarPath}/events`, token, JSON.stringify(body));
  const created = parseGraphJson(res.data) as Record<string, unknown>;
  return {
    success: true,
    event_id: String(created.id ?? ""),
    subject: String(created.subject ?? ""),
    start: (created.start as Record<string, string>)?.dateTime ?? "",
    end: (created.end as Record<string, string>)?.dateTime ?? "",
    timezone,
    calendar: calKey,
    web_link: String(created.webLink ?? ""),
  };
}

export interface UpdateEventParams {
  event_id: string;
  subject?: string;
  is_all_day?: boolean;
  show_as?: string;
  start?: string;
  end?: string;
  duration?: string;
  timezone?: string;
  location?: string;
  description?: string;
  add_attendees?: string[];
  remove_attendees?: string[];
  status?: "confirmed" | "tentative" | "cancelled";
}

export async function updateEvent(
  config: OutlookCalendarConfig,
  params: UpdateEventParams,
  authorize: CalendarWriteCheck,
): Promise<unknown> {
  const authError = getAuthConfigError(config);
  if (authError) return { error: authError };
  const mailboxPath = calendarEventPath(params.event_id);
  const token = await getGraphAccessToken(config, SCOPES.calendarWrite);
  const eventPath = await writableEventPath(token, config, mailboxPath, authorize);
  const patch: Record<string, unknown> = {};

  const timezone = params.timezone ?? "America/Los_Angeles";

  if (params.subject) patch.subject = params.subject;
  if (params.location !== undefined) patch.location = { displayName: params.location };
  if (params.description !== undefined) patch.body = { contentType: "text", content: params.description };

  if (params.status) {
    const showAs: Record<string, string> = { confirmed: "busy", tentative: "tentative", cancelled: "free" };
    patch.showAs = showAs[params.status] ?? "busy";
    if (params.status === "cancelled") patch.isCancelled = true;
  }

  if (params.start) {
    patch.start = toGraphDateTime(params.start, timezone);
    if (params.end) {
      patch.end = toGraphDateTime(params.end, timezone);
    } else if (params.duration) {
      patch.end = toGraphDateTime(addMinutes(params.start, parseDurationMinutes(params.duration)), timezone);
    }
  } else if (params.end) {
    patch.end = toGraphDateTime(params.end, timezone);
  }

  // Explicit free/busy wins over the coarse `status` mapping above. (`status`
  // could only reach "free" via "cancelled", which also cancels the event.)
  if (params.show_as) patch.showAs = params.show_as;

  if (params.is_all_day !== undefined) {
    patch.isAllDay = params.is_all_day;
    if (params.is_all_day) {
      // Switching to all-day requires midnight-aligned start/end with an
      // exclusive end date. Fall back to the event's current dates when the
      // caller did not supply them.
      let startDay = params.start?.slice(0, 10);
      let lastDay = params.end?.slice(0, 10);
      if (!startDay || !lastDay) {
        // Must request the calendar timezone: without it Graph answers in UTC,
        // so a local midnight reads back as e.g. 07:00 and the exclusive-end
        // correction below would not fire, shifting the event a day later.
        const cur = await graphGet(
          token,
          `${eventPath}?$select=start,end`,
          { Prefer: `outlook.timezone="${QUERY_TIMEZONE}"` },
        ) as Record<string, unknown>;
        const curStartIso = String((cur.start as Record<string, string> | undefined)?.dateTime ?? "");
        const curEndIso = String((cur.end as Record<string, string> | undefined)?.dateTime ?? "");
        startDay = startDay ?? curStartIso.slice(0, 10);
        if (!lastDay) {
          // Preserve the span of a multi-day event. An end of exactly midnight
          // is exclusive, so the last covered day is the day before it.
          const curEndDay = curEndIso.slice(0, 10);
          const endsAtMidnight = curEndIso.slice(11, 16) === "00:00";
          const derived = curEndDay && endsAtMidnight ? addDays(curEndDay, -1) : curEndDay;
          lastDay = derived && derived >= startDay ? derived : startDay;
        }
      }
      patch.start = { dateTime: `${startDay}T00:00:00`, timeZone: timezone };
      patch.end = { dateTime: `${addDays(lastDay, 1)}T00:00:00`, timeZone: timezone };
      if (!params.show_as && !params.status) patch.showAs = "free";
    }
  }

  // Attendee merge: fetch current, diff, patch full list
  if (params.add_attendees?.length || params.remove_attendees?.length) {
    const evData = await graphGet(token, `${eventPath}?$select=attendees`) as Record<string, unknown>;
    const current = ((evData.attendees ?? []) as Array<Record<string, unknown>>).map(a => {
      const ea = (a.emailAddress as Record<string, string> | undefined) ?? {};
      return { email: (ea.address ?? "").toLowerCase(), type: String(a.type ?? "required") };
    });
    const removeSet = new Set((params.remove_attendees ?? []).map(e => e.toLowerCase()));
    const kept = current.filter(a => !removeSet.has(a.email));
    const keptEmails = new Set(kept.map(a => a.email));
    const added = (params.add_attendees ?? [])
      .filter(e => !keptEmails.has(e.toLowerCase()))
      .map(e => ({ email: e.toLowerCase(), type: "required" }));
    patch.attendees = [...kept, ...added].map(a => ({
      emailAddress: { address: a.email },
      type: a.type,
    }));
  }

  if (Object.keys(patch).length === 0) {
    return { error: "No fields to update were provided" };
  }

  const res = await httpRequest("PATCH", `${GRAPH_BASE}${eventPath}`, token, JSON.stringify(patch));
  const updated = parseGraphJson(res.data) as Record<string, unknown>;
  return {
    success: true,
    event_id: String(updated.id ?? params.event_id),
    subject: String(updated.subject ?? ""),
    start: (updated.start as Record<string, string>)?.dateTime ?? "",
    end: (updated.end as Record<string, string>)?.dateTime ?? "",
  };
}

type CalendarWriteCheck = (calendar: string) => { error: string } | undefined;

// Legacy writes accept mailbox-wide event IDs. Bind every read and write
// following the parent lookup to the same validated calendar.
async function writableEventPath(
  token: string, config: OutlookCalendarConfig, mailboxPath: string, authorize: CalendarWriteCheck,
) {
  const parent = await graphGet(token, mailboxPath + "/calendar?$select=id,name") as GraphRow;
  const { ids, byId, familyIds } = await calendarRoutes(token, config);
  if (typeof parent.id !== "string" || !byId.has(parent.id) ||
      (parent.name !== undefined && (typeof parent.name !== "string" ||
        parent.name.trim().toLowerCase() !== byId.get(parent.id)))) {
    throw new Error("Cannot verify the event calendar");
  }
  const key = parent.id === ids.get("personal") ? "personal" : parent.id === ids.get("family") ? "family" :
    "other:" + (parent.name ?? "unknown");
  // Standalone CLI users may have no ACL. A pin still excludes every
  // other event parent, including a renamed share or secondary alias.
  if (config.familyCalendarIdHash !== undefined && key.startsWith("other:")) {
    throw new Error("Event is outside the selected calendars");
  }
  const denied = authorize(key);
  if (denied) throw new Error(denied.error);
  const path = "/me/calendars/" + graphId(parent.id) + mailboxPath.slice("/me".length);
  if (config.maskPrivateFamilyEvents && familyIds.has(parent.id)) {
    const event = await graphGet(token, path + "?$select=sensitivity") as GraphRow;
    if (!shareableSensitivity(event.sensitivity)) throw new Error("Private shared events can be changed by their owner.");
  }
  return path;
}

export interface DeleteEventParams {
  event_id: string;
}

export async function deleteEvent(
  config: OutlookCalendarConfig,
  params: DeleteEventParams,
  authorize: CalendarWriteCheck,
): Promise<unknown> {
  const authError = getAuthConfigError(config);
  if (authError) return { error: authError };
  const mailboxPath = calendarEventPath(params.event_id);
  const token = await getGraphAccessToken(config, SCOPES.calendarWrite);
  const eventPath = await writableEventPath(token, config, mailboxPath, authorize);
  await httpRequest("DELETE", `${GRAPH_BASE}${eventPath}`, token);
  return { success: true, event_id: params.event_id };
}

// ---------------------------------------------------------------------------
// createMeeting — send invite to attendees
// ---------------------------------------------------------------------------

export interface CreateMeetingParams {
  to: string | string[];
  cc?: string[];
  subject: string;
  start: string;
  duration?: string;
  end?: string;
  location?: string;
  description?: string;
  timezone?: string;
  signature?: string;
}

export async function createMeeting(
  config: OutlookCalendarConfig,
  params: CreateMeetingParams,
): Promise<unknown> {
  if (!params.subject?.trim()) return { error: "subject is required" };
  if (!params.start?.trim()) return { error: "start is required" };
  const toList = Array.isArray(params.to) ? params.to : [params.to];
  if (!toList.length || !toList.some((address) => address?.trim())) {
    return { error: "to is required" };
  }
  const authError = getAuthConfigError(config);
  if (authError) return { error: authError };
  const token = await getGraphAccessToken(config, SCOPES.calendarWrite);
  const tz = params.timezone ?? "America/Los_Angeles";
  const start = toGraphDateTime(params.start, tz);
  const endDt = params.end
    ? toGraphDateTime(params.end, tz)
    : { dateTime: addMinutes(params.start, parseDurationMinutes(params.duration ?? "1h")), timeZone: tz };

  const ccList = params.cc ?? [];
  const attendees = [
    ...toList.map(e => ({ emailAddress: { address: e }, type: "required" })),
    ...ccList.map(e => ({ emailAddress: { address: e }, type: "optional" })),
  ];

  const body: Record<string, unknown> = {
    subject: params.subject,
    start,
    end: endDt,
    attendees,
    ...(params.location ? { location: { displayName: params.location } } : {}),
    ...(params.description ? { body: { contentType: "Text", content: params.description } } : {}),
  };

  const calendarPath = await scopedCalendarPath(token, config, "default");
  const res = await httpPostJson(`${GRAPH_BASE}${calendarPath}/events`, token, JSON.stringify(body));
  const created = parseGraphJson(res.data) as Record<string, unknown>;
  return {
    ok: true,
    id: created.id,
    iCalUId: created.iCalUId,
    subject: created.subject,
    start: (created.start as Record<string, string>)?.dateTime,
    end: (created.end as Record<string, string>)?.dateTime,
    webLink: created.webLink,
    message: `✓ Meeting created: ${params.subject}`,
  };
}

// ---------------------------------------------------------------------------
// queryEvents — filter events by date range / text / attendee / UID
// ---------------------------------------------------------------------------

export interface QueryEventsParams {
  after?: string;
  before?: string;
  text?: string;
  attendee?: string;
  uid?: string;
  calendar?: string;
}

/** Calendar timezone used when interpreting and returning query results. */
export const QUERY_TIMEZONE = "America/Los_Angeles";

const queryOffset = new Intl.DateTimeFormat("en-US", { timeZone: QUERY_TIMEZONE, timeZoneName: "longOffset" });

export function queryMidnight(date: string): string {
  // 08:00 UTC is midnight or 01:00 Pacific, before any DST change that day.
  const offset = queryOffset.formatToParts(new Date(`${date}T08:00:00Z`))
    .find(part => part.type === "timeZoneName")!.value.slice(3);
  return `${date}T00:00:00${offset}`;
}

/** Today's date in QUERY_TIMEZONE as YYYY-MM-DD (toISOString would give UTC). */
function todayLocalDate(): string {
  return new Date().toLocaleDateString("en-CA", { timeZone: QUERY_TIMEZONE });
}

/** Shift a YYYY-MM-DD date string by N days without timezone drift. */
export function addDays(date: string, days: number): string {
  const dt = new Date(`${date}T00:00:00Z`);
  dt.setUTCDate(dt.getUTCDate() + days);
  return dt.toISOString().split("T")[0];
}

export function validQueryDate(value: string): boolean {
  return /^\d{4}-\d{2}-\d{2}$/.test(value) && Number.isFinite(Date.parse(value)) && addDays(value, 0) === value;
}

export async function queryEvents(
  config: OutlookCalendarConfig,
  params: QueryEventsParams,
): Promise<unknown> {
  const hasDateRange = !params.uid && (params.after !== undefined || params.before !== undefined);
  const startDate = hasDateRange ? params.after ?? todayLocalDate() : undefined;
  let lastDay: string | undefined;
  let endDate: string | undefined;
  if (startDate !== undefined) {
    if (!validQueryDate(startDate) || (params.before !== undefined && !validQueryDate(params.before))) {
      return { error: "Use valid YYYY-MM-DD dates for after and before." };
    }
    if (params.before !== undefined && params.before < startDate) {
      return { error: "before must be on or after after." };
    }
    lastDay = params.before ?? addDays(startDate, 90);
    endDate = addDays(lastDay, 1);
    if (!validQueryDate(endDate)) return { error: "Calendar query end date is out of range." };
  }
  const authError = getAuthConfigError(config);
  if (authError) return { error: authError };
  const token = await getGraphAccessToken(config, SCOPES.calendarRead);

  const esc = (s: string) => s.replace(/'/g, "''");

  // Pin every query mode to the checked ID, including the implicit default.
  const calendarBase = await scopedCalendarPath(token, config, params.calendar ?? "default");

  if (params.calendar === "family" && config.maskPrivateFamilyEvents &&
      (params.uid || params.text || params.attendee)) {
    return { error: "Use a date range without identity filters for this shared calendar" };
  }

  if (params.uid) {
    const filter = encodeURIComponent(`iCalUId eq '${esc(params.uid)}'`);
    const { rows } = await readCollection(token, `${calendarBase}/events?$filter=${filter}`, "calendar");
    return { events: rows.map(formatEvent), truncated: false };
  }

  const format = params.calendar === "family" && config.maskPrivateFamilyEvents
    ? formatSharedFamilyEvent : formatEvent;

  const applyFilters = (events: Array<Record<string, unknown>>) => {
    let out = events;
    if (params.text) {
      const needle = params.text.toLowerCase();
      out = out.filter(e => String(e.subject ?? "").toLowerCase().includes(needle));
    }
    if (params.attendee) {
      const att = params.attendee.toLowerCase();
      out = out.filter(e =>
        (e.attendees as Array<Record<string, string>> | undefined)?.some(
          a => a.email?.toLowerCase() === att,
        ),
      );
    }
    return out;
  };

  // Date-bounded queries go through calendarView rather than /me/events.
  // /me/events returns recurring series masters (not their occurrences) and
  // filtering it on start/end drops all-day and multi-day events that straddle
  // a boundary. calendarView expands recurrences and returns anything
  // overlapping the window, which is what a "what's on this date" query means.
  if (startDate !== undefined && lastDay !== undefined && endDate !== undefined) {
    // `before` names a day the caller wants included, so the half-open window
    // runs to the start of the following day.
    const qp = new URLSearchParams({
      "$select": "id,subject,start,end,location,organizer,attendees,responseStatus,showAs,isAllDay,body,sensitivity",
      "$orderby": "start/dateTime",
      "$top": "200",
      startDateTime: queryMidnight(startDate),
      endDateTime: queryMidnight(endDate),
    }).toString();

    // Without an explicit calendar this queries the default calendar only.
    // "personal"/"family" resolve by name the same way m365_calendars_fetch does.
    const viewPath = `${calendarBase}/calendarView?${qp}`;

    const { rows } = await readCollection(token, viewPath, "calendar", {
      headers: { Prefer: `outlook.timezone="${QUERY_TIMEZONE}"` },
    });
    const events = applyFilters(rows.map(format));
    return { calendar: params.calendar ?? "default", start_date: startDate, end_date: lastDay, count: events.length, events, truncated: false };
  }

  // No date bounds: plain event list for text/attendee search.
  const qs = params.text
    ? `?$filter=${encodeURIComponent(`contains(subject,'${esc(params.text)}')`)}&$top=50&$orderby=start/dateTime`
    : `?$top=20&$orderby=start/dateTime`;
  const { rows } = await readCollection(token, `${calendarBase}/events${qs}`, "calendar");
  const events = applyFilters(rows.map(format));
  return { count: events.length, events, truncated: false };
}
export async function getInbox(
  config: OutlookMailConfig,
  params: { limit?: number; unread?: boolean; folder?: string },
): Promise<unknown> {
  const authError = getAuthConfigError(config);
  if (authError) return { error: authError };
  const limit = params.limit ?? 10;
  if (!Number.isInteger(limit) || limit < 1 || limit > 1000) {
    return { error: "limit must be an integer from 1 to 1000" };
  }
  const folder = params.folder ?? "inbox";
  let path = `/me/mailFolders/${graphId(folder)}/messages?$top=${limit}&$select=subject,from,receivedDateTime,isRead,hasAttachments,bodyPreview&$orderby=receivedDateTime%20desc`;
  if (params.unread) path += "&$filter=isRead%20eq%20false";
  const token = await getGraphAccessToken(config, SCOPES.mailRead);
  const { rows, truncated } = await readCollection(token, path, "mail", { limit });
  return { messages: rows.map(m => formatMessage(m, true)), count: rows.length, truncated };
}

export async function searchMail(
  config: OutlookMailConfig,
  params: { query?: string; from?: string; subject?: string; since?: string; before?: string; limit?: number },
): Promise<unknown> {
  const authError = getAuthConfigError(config);
  if (authError) return { error: authError };
  const limit = params.limit ?? 10;
  if (!Number.isInteger(limit) || limit < 1 || limit > 1000) {
    return { error: "limit must be an integer from 1 to 1000" };
  }
  const dayStart = (date: string): number => {
    const ms = Date.parse(date + "T00:00:00Z");
    if (!/^\d{4}-\d{2}-\d{2}$/.test(date) || !Number.isFinite(ms)
        || new Date(ms).toISOString().slice(0, 10) !== date) {
      throw new Error("since and before must use valid YYYY-MM-DD dates");
    }
    return ms;
  };
  const since = params.since === undefined ? undefined : dayStart(params.since);
  const until = params.before === undefined ? undefined : dayStart(params.before) + 86_400_000;
  if (since !== undefined && until !== undefined && since >= until) {
    return { error: "since must be on or before before" };
  }
  if (until !== undefined && new Date(until).getUTCFullYear() > 9999) {
    return { error: "before must be earlier than 9999-12-31" };
  }

  const query = params.query?.trim();
  const sender = params.from?.trim();
  const subject = params.subject;
  const structured = Boolean(sender || subject || since !== undefined || until !== undefined);
  const options = new URLSearchParams({
    $top: String(query && structured ? Math.max(limit, 100) : limit),
    $select: "subject,from,receivedDateTime,isRead,bodyPreview",
  });
  if (query) {
    const phrase = JSON.stringify(query);
    options.set("$search", JSON.stringify(`(subject:${phrase} OR body:${phrase})`));
  } else {
    // Graph requires the sort property to lead any OData filter.
    options.set("$orderby", "receivedDateTime desc");
    const filters: string[] = [];
    if (since !== undefined) filters.push(`receivedDateTime ge ${new Date(since).toISOString()}`);
    if (until !== undefined) filters.push(`receivedDateTime lt ${new Date(until).toISOString()}`);
    if (filters.length === 0 && (sender || subject)) {
      filters.push("receivedDateTime ge 0001-01-01T00:00:00Z");
    }
    if (sender) filters.push(`from/emailAddress/address eq '${esc(sender)}'`);
    if (subject) filters.push(`contains(subject,'${esc(subject)}')`);
    if (filters.length) options.set("$filter", filters.join(" and "));
  }

  const token = await getGraphAccessToken(config, SCOPES.mailRead);
  const { rows, truncated } = await readCollection(token, `/me/messages?${options}`, "mail", {
    limit,
    matches(message) {
      // Graph cannot combine $search and $filter.
      if (!query || !structured) return true;
      const from = message.from as { emailAddress?: { address?: string } } | undefined;
      const received = Date.parse(String(message.receivedDateTime));
      if (sender && from?.emailAddress?.address?.toLowerCase() !== sender.toLowerCase()) return false;
      if (subject && !String(message.subject ?? "").toLowerCase().includes(subject.toLowerCase())) return false;
      if (since !== undefined && !(received >= since)) return false;
      return until === undefined || received < until;
    },
  });
  return { messages: rows.map(m => formatMessage(m, true)), count: rows.length, truncated };
}

export async function readMessage(
  config: OutlookMailConfig,
  params: { message_id: string },
): Promise<unknown> {
  const msgId = params.message_id?.trim();
  if (!msgId) return { error: "message_id is required" };
  const authError = getAuthConfigError(config);
  if (authError) return { error: authError };
  const token = await getGraphAccessToken(config, SCOPES.mailRead);
  const data = await graphGet(token, `/me/messages/${graphId(msgId)}`) as Record<string, unknown>;
  if (typeof data.id !== "string" || !data.id.trim()) throw new Error("Microsoft Graph returned a message without an ID");
  const body = (data.body as Record<string, string> | undefined);
  return { ...formatMessage(data), body: body?.content ?? "", content_type: body?.contentType ?? "" };
}

export async function saveAttachments(
  config: OutlookMailConfig,
  params: { message_id: string; output_dir?: string; content_types?: string[] },
): Promise<unknown> {
  const { link, lstat, mkdtemp, realpath, rm, rmdir, stat, unlink, writeFile } = await import("node:fs/promises");
  const { basename, isAbsolute, join } = await import("node:path");
  const msgId = params.message_id?.trim();
  if (!msgId) return { error: "message_id is required" };
  const configuredDir = config.attachmentSaveDirectory;
  if (!configuredDir || !isAbsolute(configuredDir)) {
    return { error: "Set attachmentSaveDirectory to a dedicated absolute directory before saving attachments" };
  }
  if (params.output_dir !== undefined && params.output_dir !== configuredDir) {
    return { error: "output_dir must match attachmentSaveDirectory" };
  }
  const destination = await realpath(configuredDir);
  const directoryStat = await stat(destination);
  if (!directoryStat.isDirectory()) {
    return { error: "attachmentSaveDirectory must resolve to an existing directory" };
  }
  if (process.platform !== "win32" && (directoryStat.mode & 0o077) !== 0) {
    return { error: "attachmentSaveDirectory must be private on Unix (for example, mode 0700)" };
  }
  const authError = getAuthConfigError(config);
  if (authError) return { error: authError };
  const token = await getGraphAccessToken(config, SCOPES.mailRead);
  const filters = params.content_types ?? ["image/*"];
  const path = `/me/messages/${graphId(msgId)}/attachments`;
  const { rows, truncated } = await readCollection(token, `${path}?$select=id,name,contentType,size,isInline`,
    "attachments", { maxResponseBytes: 1024 * 1024, limit: 1000 });
  const warnings: string[] = [];
  if (truncated) warnings.push("Only part of the attachment metadata was processed.");
  let remaining = SAVE_TOTAL_LIMIT;
  let downloads = 0;
  const saved: string[] = [];
  const skippedExisting: string[] = [];
  let staging: string | undefined;
  try {
    for (const att of rows) {
      const ct = String(att.contentType ?? "");
      const matches = filters.some(f => f.endsWith("/*") ? ct.startsWith(f.slice(0, -1)) : ct === f);
      if (!matches || typeof att.id !== "string" || !att.id) continue;
      if (att["@odata.type"] && att["@odata.type"] !== "#microsoft.graph.fileAttachment") continue;
      const originalName = String(att.name ?? "");
      const leaf = basename(originalName);
      const reservedOnWindows = process.platform === "win32" && (
        /[<>:"|?*\x00-\x1f]|[. ]$/.test(leaf) ||
        /^(?:con|prn|aux|nul|com[1-9¹²³]|lpt[1-9¹²³])(?:\.|$)/i.test(leaf)
      );
      const name = leaf && leaf !== "." && leaf !== ".." && !leaf.includes("\0") && !reservedOnWindows
        ? leaf
        : `attachment-${createHash("sha256").update(originalName).digest("hex").slice(0, 12)}`;
      const file = join(destination, name);
      if (downloads >= SAVE_COUNT_LIMIT || remaining === 0) {
        warnings.push("Stopped at the limit of 20 downloads or 50 MiB per call.");
        break;
      }
      if (typeof att.size !== "number" || !Number.isSafeInteger(att.size) || att.size < 0) {
        warnings.push(`Skipped ${name} because its size is unknown.`);
        continue;
      }
      if (att.size > SAVE_FILE_LIMIT || att.size > remaining) {
        warnings.push(`Skipped ${name} because it exceeds the ${att.size > SAVE_FILE_LIMIT ? "25 MiB file" : "50 MiB total"} limit.`);
        continue;
      }
      const existing = await lstat(file).catch((error: NodeJS.ErrnoException) => {
        if (error.code !== "ENOENT") throw error;
      });
      if (existing) {
        skippedExisting.push(name);
        continue;
      }

      // Read raw bytes so the transport enforces both budgets before buffering.
      downloads++;
      const response = await graphRequest({
        method: "GET",
        url: `${GRAPH_BASE}${path}/${graphId(att.id)}/$value`,
        headers: { Authorization: `Bearer ${token}` },
        maxResponseBytes: Math.min(SAVE_FILE_LIMIT, remaining),
      });
      if (response.status === 401) invalidateGraphToken(token);
      if (response.status !== 200) throw graphError(response.status, response.body, "Attachment download");
      remaining -= response.body.length;

      // Stage the complete file before exposing its name. link() creates the
      // destination atomically and fails if anything already occupies it.
      staging ??= await mkdtemp(join(destination, ".m365-attachments-"));
      const stagedFile = join(staging, "attachment");
      await writeFile(stagedFile, response.body, { flag: "wx", mode: 0o600 });
      try {
        await link(stagedFile, file);
        saved.push(file);
      } catch (error) {
        const code = (error as NodeJS.ErrnoException).code;
        if (code === "EEXIST") {
          skippedExisting.push(name);
        } else if (code && ["ENOTSUP", "EOPNOTSUPP", "ENOSYS", "EXDEV", "EPERM"].includes(code)) {
          throw new Error("attachmentSaveDirectory must allow hard links. Choose a supported local filesystem or check its permissions.");
        } else {
          throw error;
        }
      }
      await unlink(stagedFile);
    }
  } finally {
    if (staging) {
      await rm(join(staging, "attachment"), { force: true });
      await rmdir(staging);
    }
  }
  return { saved, count: saved.length, truncated: warnings.length > 0, skipped_existing: skippedExisting, ...(warnings.length && { warnings }) };
}

// ---------------------------------------------------------------------------
// Send / Reply / Forward / Move / Flag handlers
// ---------------------------------------------------------------------------

// Share the cap across plugin entries in the gateway, including reloads.
// Hold each slot until Graph finishes, while the encoded request is retained.
const attachmentSlots = Symbol.for("carapace-m365.attachmentSlots");
const gateway = globalThis as typeof globalThis & { [attachmentSlots]?: Set<string> };
const activeAccounts = gateway[attachmentSlots] ??= new Set<string>();
const GATEWAY_ATTACHMENT_LIMIT = 4;

interface DraftParams extends SignatureOptions {
  to?: string | string[];
  cc?: string[];
  subject?: string;
  body?: string;
  attachment?: string[];
  in_reply_to?: string;
}
interface SendParams extends DraftParams {
  to: string | string[];
  subject: string;
  body: string;
  references?: string;
}

function withAttachmentLimits<T extends DraftParams>(
  execute: (config: OutlookMailConfig, params: T) => Promise<unknown>,
) {
  return async (config: OutlookMailConfig, params: T): Promise<unknown> => {
    const refs = params.attachment;
    if (refs === undefined || (Array.isArray(refs) && !refs.length)) return execute(config, params);
    if (!Array.isArray(refs) || refs.length > MAIL_COUNT_LIMIT) {
      throw new Error(`At most ${MAIL_COUNT_LIMIT} attachments are allowed`);
    }
    const account = config.transferContext?.account;
    if (!account) throw new Error("Local attachments are disabled for this account");
    if (activeAccounts.has(account) || activeAccounts.size >= GATEWAY_ATTACHMENT_LIMIT) {
      throw new Error("Attachment processing is busy. Retry later.");
    }
    // Bound raw fields before constructing recipient objects and serializing
    // the exact envelope. Empty addresses also cost JSON and object space.
    let bytes = 0;
    const signature = params.omit_signature === true ? undefined : params.signature;
    for (const value of [params.subject, params.body, signature, params.in_reply_to, params.to, params.cc]) {
      for (const field of Array.isArray(value) ? value : [value ?? ""]) {
        bytes += Buffer.byteLength(field) + (Array.isArray(value) ? 32 : 0);
        if (bytes > MAIL_REQUEST_LIMIT) throw new Error("Encoded mail request size limit exceeded");
      }
    }
    activeAccounts.add(account);
    try {
      return await execute(config, params);
    } finally {
      activeAccounts.delete(account);
    }
  };
}

async function attachFiles(
  config: OutlookMailConfig, action: "send" | "draft", refs: string[], message: Record<string, unknown>,
  to: string[], cc: string[] = [],
) {
  const target = { to: to.map(s => s.trim()), cc: cc.map(s => s.trim()) };
  const attachment = (name: string, contentBytes = "") => ({
    "@odata.type": "#microsoft.graph.fileAttachment", name, contentBytes,
  });
  const files = await readApprovedFiles(config.transferContext, action, refs, () => target, names => {
    const draft = { ...message, attachments: names.map(name => attachment(name)) };
    const request = action === "send" ? { message: draft, saveToSentItems: true } : draft;
    return Buffer.byteLength(JSON.stringify(request));
  });
  message.attachments = files.map(({ name, data }) => attachment(name, data.toString("base64")));
}

export const saveDraft = withAttachmentLimits<DraftParams>(async (config, params) => {
  const authError = getAuthConfigError(config);
  if (authError) return { error: authError };

  const toList = params.to ? (Array.isArray(params.to) ? params.to : [params.to]) : [];
  const message: Record<string, unknown> = {
    subject: params.subject ?? "",
    body: await composeMailBody(config, params),
  };
  if (toList.length) {
    message.toRecipients = toList.map(e => ({ emailAddress: { address: e.trim() } }));
  }
  if (params.cc?.length) {
    message.ccRecipients = params.cc.map(e => ({ emailAddress: { address: e.trim() } }));
  }
  if (params.in_reply_to) {
    message.internetMessageHeaders = [{ name: "In-Reply-To", value: params.in_reply_to }];
  }
  if (params.attachment?.length) {
    await attachFiles(config, "draft", params.attachment, message, toList, params.cc);
  }

  const token = await getGraphAccessToken(config, SCOPES.mailWrite);
  const res = await graphPost(token, "/me/messages", message) as Record<string, unknown>;
  return { ok: true, draft_id: res.id, message: `✓ Draft saved: ${params.subject ?? "(no subject)"}` };
});

export function mailAccepted(description: string) {
  return { ok: true, accepted: true, delivery: "pending", message: `Graph accepted ${description}. Delivery pending.` };
}

export const sendMessage = withAttachmentLimits<SendParams>(async (config, params) => {
  if (!params.subject?.trim()) return { error: "subject is required" };
  if (!params.body?.trim()) return { error: "body is required" };

  const toList = Array.isArray(params.to) ? params.to : [params.to];
  if (!toList.length || !toList.some((address) => address?.trim())) return { error: "to is required" };
  const authError = getAuthConfigError(config);
  if (authError) return { error: authError };

  const message: Record<string, unknown> = {
    subject: params.subject,
    body: await composeMailBody(config, params),
    toRecipients: toList.map(e => ({ emailAddress: { address: e.trim() } })),
  };
  if (params.cc?.length) {
    message.ccRecipients = params.cc.map(e => ({ emailAddress: { address: e.trim() } }));
  }
  if (params.in_reply_to) {
    message.internetMessageHeaders = [{ name: "In-Reply-To", value: params.in_reply_to }];
  }

  if (params.attachment?.length) {
    await attachFiles(config, "send", params.attachment, message, toList, params.cc);
  }

  const token = await getGraphAccessToken(config, SCOPES.mailSend);
  await graphPost(token, "/me/sendMail", {
    message,
    saveToSentItems: true,
  });

  const attNote = params.attachment?.length ? ` (${params.attachment.length} attachment(s))` : "";
  return mailAccepted(`mail to ${toList.join(", ")}: ${params.subject}${attNote}`);
});

interface GraphReplyDraft {
  id?: string;
  isDraft?: boolean;
  conversationId?: string;
  body?: { contentType?: string; content?: string };
  error?: unknown;
}

function prependReply(reply: string, html: boolean, quote: string, quoteHtml: boolean) {
  if (!html && !quoteHtml) return { contentType: "text", content: reply + "\n\n" + quote };

  // Graph can return an entire HTML document. Keep its head and styles intact.
  const prefix = (html ? reply : textToHtml(reply)) + "<br><br>";
  const original = quoteHtml ? quote : textToHtml(quote);
  const bodyTag = /<body\b[^>]*>/i;
  const content = bodyTag.test(original)
    ? original.replace(bodyTag, tag => tag + prefix)
    : prefix + original;
  return { contentType: "html", content };
}

export async function saveReplyDraft(
  config: OutlookMailConfig,
  params: SignatureOptions & { message_id: string; body: string; content_type?: "text" | "html" },
  replyAll: boolean,
): Promise<unknown> {
  const id = params.message_id?.trim();
  if (!id || id === "." || id === "..") return { error: "A valid message_id is required" };
  if (!params.body?.trim()) return { error: "body is required" };
  const format = params.content_type ?? "text";
  if (format !== "text" && format !== "html") return { error: "content_type must be text or html" };
  const reply = await composeMailBody(config, params, format);

  const token = await getGraphAccessToken(config, SCOPES.mailWrite);
  const action = replyAll ? "createReplyAll" : "createReply";
  const draft = await graphPost(token, `/me/messages/${graphId(id)}/${action}`, {}) as GraphReplyDraft;
  if (draft.isDraft !== true || !draft.id?.trim() || draft.id === "." || draft.id === ".." || draft.id === id) {
    return { error: "Graph did not return a new reply draft. Check Outlook Drafts before retrying." };
  }
  const ids = { draft_id: draft.id, conversation_id: draft.conversationId };
  const quote = draft.body?.content;
  const type = draft.body?.contentType?.toLowerCase();
  if (!quote?.trim() || (type !== "text" && type !== "html")) {
    return { ...ids, error: "Graph returned no usable quoted body. The reply draft was left unchanged." };
  }
  const body = prependReply(reply.content, reply.contentType === "HTML", quote, type === "html");
  try {
    const updated = await graphPatch(token, `/me/messages/${graphId(draft.id)}`, { body }) as GraphReplyDraft;
    const conversationId = updated.conversationId ?? draft.conversationId;
    if (!updated.error && updated.isDraft === true && updated.id === draft.id && conversationId?.trim()) {
      return { ok: true, draft_id: updated.id, conversation_id: conversationId, is_draft: true, message: "Reply saved as an unsent draft." };
    }
  } catch {
    // The draft already exists even if Graph disconnected during the update.
  }
  return { ...ids, error: "Could not verify the reply update. Check this draft before retrying." };
}

export async function replyToMessage(
  config: OutlookMailConfig,
  params: SignatureOptions & {
    message_id: string;
    body: string;
    reply_all?: boolean;
  },
): Promise<unknown> {
  const msgId = params.message_id?.trim();
  if (!msgId) return { error: "message_id is required" };
  if (!params.body?.trim()) return { error: "body is required" };

  const authError = getAuthConfigError(config);
  if (authError) return { error: authError };
  const { content } = await composeMailBody(config, params, "comment");
  const token = await getGraphAccessToken(config, SCOPES.mailSend);
  const endpoint = params.reply_all
    ? `/me/messages/${graphId(msgId)}/replyAll`
    : `/me/messages/${graphId(msgId)}/reply`;

  await graphPost(token, endpoint, { comment: content });
  return mailAccepted(params.reply_all ? "reply-all" : "reply");
}

export async function forwardMessage(
  config: OutlookMailConfig,
  params: {
    message_id: string;
    to: string | string[];
    comment?: string;
  },
): Promise<unknown> {
  const msgId = params.message_id?.trim();
  if (!msgId) return { error: "message_id is required" };
  const toList = Array.isArray(params.to) ? params.to : [params.to];
  if (!toList.length || !toList.some((address) => address?.trim())) return { error: "to is required" };

  const authError = getAuthConfigError(config);
  if (authError) return { error: authError };
  const token = await getGraphAccessToken(config, SCOPES.mailSend);
  const payload: Record<string, unknown> = {
    toRecipients: toList.map(e => ({ emailAddress: { address: e.trim() } })),
  };
  if (params.comment) payload.comment = params.comment;

  await graphPost(token, `/me/messages/${graphId(msgId)}/forward`, payload);
  return mailAccepted(`forward to ${toList.join(", ")}`);
}

export async function moveMessage(
  config: OutlookMailConfig,
  params: { message_id: string; destination_folder: string },
): Promise<unknown> {
  const msgId = params.message_id?.trim();
  if (!msgId) return { error: "message_id is required" };
  if (!params.destination_folder?.trim()) return { error: "destination_folder is required" };

  const authError = getAuthConfigError(config);
  if (authError) return { error: authError };
  const token = await getGraphAccessToken(config, SCOPES.mailWrite);
  const res = await graphPost(token, `/me/messages/${graphId(msgId)}/move`, { destinationId: params.destination_folder }) as Record<string, unknown>;
  return { ok: true, new_id: res.id ?? null };
}

export async function flagMessage(
  config: OutlookMailConfig,
  params: { message_id: string; flag_status: "flagged" | "complete" | "notFlagged" },
): Promise<unknown> {
  const msgId = params.message_id?.trim();
  if (!msgId) return { error: "message_id is required" };

  const authError = getAuthConfigError(config);
  if (authError) return { error: authError };
  const token = await getGraphAccessToken(config, SCOPES.mailWrite);
  await graphPatch(token, `/me/messages/${graphId(msgId)}`, { flag: { flagStatus: params.flag_status } });
  return { ok: true, flag_status: params.flag_status };
}

// ---------------------------------------------------------------------------
// markMessage — patch read/flag/importance in one call
// ---------------------------------------------------------------------------

export async function markMessage(
  config: OutlookMailConfig,
  params: {
    message_id: string;
    read?: boolean;
    flag_status?: "flagged" | "notFlagged" | "complete";
    importance?: "normal" | "high" | "low";
  },
): Promise<unknown> {
  const authError = getAuthConfigError(config);
  if (authError) return { error: authError };
  const msgId = params.message_id?.trim();
  if (!msgId) return { error: "message_id is required" };

  const patch: Record<string, unknown> = {};
  if (params.read !== undefined) patch.isRead = params.read;
  if (params.flag_status !== undefined) patch.flag = { flagStatus: params.flag_status };
  if (params.importance !== undefined) patch.importance = params.importance;
  if (Object.keys(patch).length === 0) return { error: "At least one of read, flag_status, or importance must be provided" };

  const token = await getGraphAccessToken(config, SCOPES.mailWrite);
  await graphPatch(token, `/me/messages/${graphId(msgId)}`, patch);
  return { ok: true, ...patch };
}

// ---------------------------------------------------------------------------
// labelMessage — add/remove Outlook categories
// ---------------------------------------------------------------------------

export async function labelMessage(
  config: OutlookMailConfig,
  params: {
    message_id: string;
    add?: string[];
    remove?: string[];
  },
): Promise<unknown> {
  const authError = getAuthConfigError(config);
  if (authError) return { error: authError };
  const msgId = params.message_id?.trim();
  if (!msgId) return { error: "message_id is required" };
  if (!params.add?.length && !params.remove?.length) return { error: "At least one of add or remove must be provided" };

  const token = await getGraphAccessToken(config, SCOPES.mailWrite);

  // Fetch current categories
  const current = await graphGet(token, `/me/messages/${graphId(msgId)}?$select=categories`) as Record<string, unknown>;
  const currentCats: string[] = (current.categories as string[] | undefined) ?? [];

  // Compute updated set (case-insensitive deduplication)
  const removeSet = new Set((params.remove ?? []).map(c => c.toLowerCase()));
  const kept = currentCats.filter(c => !removeSet.has(c.toLowerCase()));
  const keptLower = new Set(kept.map(c => c.toLowerCase()));
  const toAdd = (params.add ?? []).filter(c => !keptLower.has(c.toLowerCase()));
  const newCats = [...kept, ...toAdd];

  await graphPatch(token, `/me/messages/${graphId(msgId)}`, { categories: newCats });
  return { ok: true, categories: newCats };
}

// ---------------------------------------------------------------------------
// deleteMessage — soft or permanent delete
// ---------------------------------------------------------------------------

export async function deleteMessage(
  config: OutlookMailConfig,
  params: { message_id: string; permanent?: boolean },
): Promise<unknown> {
  const authError = getAuthConfigError(config);
  if (authError) return { error: authError };
  const msgId = params.message_id?.trim();
  if (!msgId) return { error: "message_id is required" };

  const token = await getGraphAccessToken(config, SCOPES.mailWrite);

  if (params.permanent) {
    // Hard delete — irrecoverable
    await graphPost(token, `/me/messages/${graphId(msgId)}/permanentDelete`, {});
    return { ok: true, permanent: true, message_id: msgId };
  } else {
    // Soft delete — moves to Deleted Items
    await httpRequest("DELETE", `${GRAPH_BASE}/me/messages/${graphId(msgId)}`, token);
    return { ok: true, permanent: false, message_id: msgId };
  }
}

// ---------------------------------------------------------------------------
// listOrCreateFolder — list mail folders or create one
// ---------------------------------------------------------------------------

export async function listOrCreateFolder(
  config: OutlookMailConfig,
  params: { create_name?: string },
): Promise<unknown> {
  const authError = getAuthConfigError(config);
  if (authError) return { error: authError };

  const token = await getGraphAccessToken(config, SCOPES.mailWrite);

  if (params.create_name?.trim()) {
    const res = await graphPost(token, "/me/mailFolders", { displayName: params.create_name.trim() }) as Record<string, unknown>;
    return {
      ok: true,
      created: true,
      folder: {
        id: String(res.id ?? ""),
        name: String(res.displayName ?? params.create_name),
        total_items: Number(res.totalItemCount ?? 0),
        unread_items: Number(res.unreadItemCount ?? 0),
      },
    };
  }

  // List all top-level mail folders
  const { rows, truncated } = await readCollection(token, "/me/mailFolders?$top=100&$select=id,displayName,totalItemCount,unreadItemCount", "mail folders", { limit: 1000 });
  const folders = rows.map(f => ({
    id: String(f.id ?? ""),
    name: String(f.displayName ?? ""),
    total_items: Number(f.totalItemCount ?? 0),
    unread_items: Number(f.unreadItemCount ?? 0),
  }));
  return { count: folders.length, folders, truncated };
}

// ---------------------------------------------------------------------------
// To Do / Tasks handlers
// ---------------------------------------------------------------------------

export interface ListTasksParams {
  task_list?: string;
}

export async function listTaskListsHandler(
  config: OutlookMailConfig,
): Promise<unknown> {
  const authError = getAuthConfigError(config);
  if (authError) return { error: authError };
  const token = await getGraphAccessToken(config, taskReadScopes(config));
  const lists = await listTaskLists(token);
  return {
    count: lists.length, truncated: false,
    lists: lists.map(list => ({
      id: String(list.id ?? ""),
      display_name: String(list.displayName ?? ""),
      is_default: Boolean(list.wellknownListName || list.isDefault),
    })),
  };
}

export async function listTasks(
  config: OutlookMailConfig,
  params: { task_list?: string; include_completed?: boolean; limit?: number },
): Promise<unknown> {
  const authError = getAuthConfigError(config);
  if (authError) return { error: authError };
  const limit = params.limit ?? 20;
  if (!Number.isInteger(limit) || limit < 1 || limit > 1000) return { error: "limit must be an integer from 1 to 1000" };
  const token = await getGraphAccessToken(config, taskReadScopes(config));
  const resolved = await resolveTaskList(token, params.task_list);
  const { rows, truncated } = await readCollection(token, `/me/todo/lists/${graphId(resolved.id)}/tasks?$top=100`, "tasks", {
    limit, matches: task => !!params.include_completed || task.status !== "completed",
  });
  return {
    list_id: resolved.id,
    list_name: resolved.name,
    count: rows.length, truncated,
    tasks: rows.map(formatTask),
  };
}

export interface CreateTaskParams {
  title: string;
  task_list?: string;
  due?: string;
  reminder?: string;
  notes?: string;
  importance?: "low" | "normal" | "high";
}

export async function createTask(
  config: OutlookMailConfig,
  params: CreateTaskParams,
): Promise<unknown> {
  if (!params.title?.trim()) return { error: "title is required" };
  const authError = getAuthConfigError(config);
  if (authError) return { error: authError };
  const token = await getGraphAccessToken(config, SCOPES.tasksWrite);
  const resolved = await resolveTaskList(token, params.task_list);
  const payload: Record<string, unknown> = { title: params.title.trim() };
  if (params.notes) payload.body = { contentType: "text", content: params.notes };
  if (params.importance) payload.importance = params.importance;
  if (params.due) payload.dueDateTime = toGraphDateTime(params.due, "America/Los_Angeles");
  if (params.reminder) payload.reminderDateTime = toGraphDateTime(params.reminder, "America/Los_Angeles");
  const res = await graphPost(token, `/me/todo/lists/${graphId(resolved.id)}/tasks`, payload) as Record<string, unknown>;
  return {
    ok: true,
    list_id: resolved.id,
    list_name: resolved.name,
    task: formatTask(res),
  };
}

export interface UpdateTaskParams {
  task_id: string;
  task_list?: string;
  title?: string;
  due?: string;
  reminder?: string;
  notes?: string;
  importance?: "low" | "normal" | "high";
  status?: "notStarted" | "inProgress" | "completed";
}

export async function updateTask(
  config: OutlookMailConfig,
  params: UpdateTaskParams,
): Promise<unknown> {
  if (!params.task_id?.trim()) return { error: "task_id is required" };
  const authError = getAuthConfigError(config);
  if (authError) return { error: authError };
  const token = await getGraphAccessToken(config, SCOPES.tasksWrite);
  const resolved = await resolveTaskList(token, params.task_list);
  const payload: Record<string, unknown> = {};
  if (params.title !== undefined) payload.title = params.title.trim();
  if (params.notes !== undefined) payload.body = { contentType: "text", content: params.notes };
  if (params.importance) payload.importance = params.importance;
  if (params.status) payload.status = params.status;
  if (params.due !== undefined) payload.dueDateTime = params.due ? toGraphDateTime(params.due, "America/Los_Angeles") : null;
  if (params.reminder !== undefined) payload.reminderDateTime = params.reminder ? toGraphDateTime(params.reminder, "America/Los_Angeles") : null;
  if (!Object.keys(payload).length) return { error: "No fields to update were provided" };
  const res = await graphPatch(
    token,
    `/me/todo/lists/${graphId(resolved.id)}/tasks/${graphId(params.task_id)}`,
    payload,
  ) as Record<string, unknown>;
  return {
    ok: true,
    list_id: resolved.id,
    list_name: resolved.name,
    task: formatTask(res),
  };
}

export async function completeTask(
  config: OutlookMailConfig,
  params: { task_id: string; task_list?: string },
): Promise<unknown> {
  return updateTask(config, { task_id: params.task_id, task_list: params.task_list, status: "completed" });
}

export async function deleteTask(
  config: OutlookMailConfig,
  params: { task_id: string; task_list?: string },
): Promise<unknown> {
  if (!params.task_id?.trim()) return { error: "task_id is required" };
  const authError = getAuthConfigError(config);
  if (authError) return { error: authError };
  const token = await getGraphAccessToken(config, SCOPES.tasksWrite);
  const resolved = await resolveTaskList(token, params.task_list);
  await httpRequest(
    "DELETE",
    `${GRAPH_BASE}/me/todo/lists/${graphId(resolved.id)}/tasks/${graphId(params.task_id)}`,
    token,
  );
  return { ok: true, list_id: resolved.id, list_name: resolved.name, task_id: params.task_id };
}
