export const GRAPH_BASE = "https://graph.microsoft.com/v1.0";

export function calendarEventPath(eventId: string): string {
  if (typeof eventId !== "string" || !/^[A-Za-z0-9_+=-]+$/.test(eventId)) {
    throw new Error("A single Microsoft Graph event ID is required");
  }
  return `/me/events/${encodeURIComponent(eventId)}`;
}

function graphContinuationUrl(next: string, errorMessage: string): URL {
  if (typeof next !== "string" || next.length > 16384 ||
      !/^https:\/\/graph\.microsoft\.com\/v1\.0\//i.test(next) || /[\s\\#\x00-\x1f]/.test(next) ||
      /\/(?:\.|%2e){1,2}(?:\/|$)/i.test(next.split("?")[0])) throw new Error(errorMessage);
  let url: URL;
  try {
    url = new URL(next);
  } catch {
    throw new Error(errorMessage);
  }
  if (!url.search || url.origin !== new URL(GRAPH_BASE).origin || url.username || url.password || url.hash || url.href.endsWith("#")) {
    throw new Error(errorMessage);
  }
  return url;
}

function resourceSegments(pathname: string): string[] {
  // Decode each segment separately so an escaped slash stays inside the ID.
  // Graph may emit /collection('id') instead of /collection/id.
  const segments = pathname.split("/").map(segment => decodeURIComponent(segment));
  const index = segments[3] === "todo" ? 4 : 3;
  function expandKey(at: number, pattern: RegExp) {
    const key = pattern.exec(segments[at] ?? "");
    if (key) segments.splice(at, 1, key[1], key[2].replace(/''/g, "'"));
  }
  expandKey(index, /^(calendars|mailFolders|lists|messages)\('((?:[^']|'')+)'\)$/);
  if (segments[3] === "onenote") expandKey(4, /^(notebooks|sections)\('((?:[^']|'')+)'\)$/);
  if (segments[3] === "drive") expandKey(4, /^(items)\('((?:[^']|'')+)'\)$/);
  if (segments[3] === "todo" && segments[4] === "lists") {
    expandKey(6, /^(tasks)\('((?:[^']|'')+)'\)$/);
  }
  segments[1] = (segments[1] ?? "").toLowerCase();
  return segments;
}

export function continuationPath(next: string, initial: string, errorMessage: string): string {
  const url = graphContinuationUrl(next, errorMessage);
  let actual: string[];
  let expected: string[];
  try {
    actual = resourceSegments(url.pathname);
    expected = resourceSegments(new URL(`${GRAPH_BASE}${initial}`).pathname);
  } catch {
    throw new Error(errorMessage);
  }
  if (actual.length !== expected.length || actual.some((segment, index) => segment !== expected[index])) {
    throw new Error(errorMessage);
  }
  const resourceStart = url.pathname.indexOf("/", 1);
  return url.pathname.slice(resourceStart) + url.search;
}

export const calendarContinuationPath = continuationPath;

export const RULE_COLLECTION = "/me/mailFolders/inbox/messageRules";

export function inboxRulePath(id: string): string {
  if (typeof id !== "string" || !/^[A-Za-z0-9_+-]{1,1024}={0,2}$/.test(id)) {
    throw new Error("A single Microsoft Graph Inbox rule ID is required");
  }
  return `${RULE_COLLECTION}/${encodeURIComponent(id)}`;
}

export function ruleContinuationPath(next: unknown): string {
  const error = "Invalid Microsoft Graph Inbox rule continuation";
  if (typeof next !== "string" || !/^https:\/\/graph\.microsoft\.com\/v1\.0\//i.test(next) ||
      /[\s\\#]/.test(next)) throw new Error(error);
  const url = graphContinuationUrl(next, error);
  // Accept Graph's OData key spelling too. Never follow /users, another folder
  // or a rule item. Keep opaque continuation query bytes intact.
  const path = next.split("?")[0].slice(GRAPH_BASE.length);
  if (!url.search ||
      !/^\/me\/mailFolders(?:\/inbox|\((?:'|%27)inbox(?:'|%27)\))\/messageRules$/i.test(path)) {
    throw new Error(error);
  }
  return path + url.search;
}
