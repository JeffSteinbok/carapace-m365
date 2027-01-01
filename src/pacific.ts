import { Type } from "@sinclair/typebox";
import { addDays, QUERY_TIMEZONE, queryMidnight, validQueryDate } from "./handlers.js";

const local = new Intl.DateTimeFormat("en-CA", {
  timeZone: QUERY_TIMEZONE, timeZoneName: "longOffset", hourCycle: "h23",
  year: "numeric", month: "2-digit", day: "2-digit", hour: "2-digit", minute: "2-digit", second: "2-digit",
});

export function pacific(ms: number) {
  const p = Object.fromEntries(local.formatToParts(ms).map(part => [part.type, part.value]));
  return p.year + "-" + p.month + "-" + p.day + "T" + p.hour + ":" + p.minute + ":" + p.second + p.timeZoneName.slice(3);
}

const date = Type.String({ description: "Inclusive Pacific date, YYYY-MM-DD.", pattern: "^\\d{4}-\\d{2}-\\d{2}$" });
export const range = { after: date, before: date };

export function windowFor({ after, before }: { after: string; before: string }) {
  if (!validQueryDate(after) || !validQueryDate(before) || after < "1900-01-01" || before < after ||
      before > addDays(after, 30) || !validQueryDate(addDays(before, 1))) {
    throw new Error("Specify a valid Pacific date range of 1 to 31 days");
  }
  const startDateTime = queryMidnight(after);
  const endDateTime = queryMidnight(addDays(before, 1));
  return { startDateTime, endDateTime, start: Date.parse(startDateTime), end: Date.parse(endDateTime) };
}

export const wallTime = Type.String({
  description: "Pacific wall time YYYY-MM-DDTHH:mm. Avoid ambiguous or missing times at DST changes.",
  pattern: "^\\d{4}-\\d{2}-\\d{2}T(?:[01]\\d|2[0-3]):[0-5]\\d$",
});

function wall(value: string) {
  const dateTime = value + ":00";
  // Only accept a time with exactly one Pacific instant. Graph receives a
  // zone, not a fixed offset, so a changed series keeps its local time.
  const matches = ["-07:00", "-08:00"].filter(offset => {
    const ms = Date.parse(dateTime + offset);
    return Number.isFinite(ms) && pacific(ms) === dateTime + offset;
  });
  if (matches.length !== 1) throw new Error("Invalid, missing or ambiguous Pacific time");
  return { dateTime, timeZone: "Pacific Standard Time" };
}

export function timePair(start: string, end: string) {
  if (start >= end) throw new Error("End must follow start");
  return { start: wall(start), end: wall(end) };
}
