import { setTimeout as delay } from "node:timers/promises";

export function graphId(value: string): string {
  if (typeof value !== "string" || !value.trim() || value === "." || value === "..") {
    throw new Error("A non-empty Graph ID without dot segments is required");
  }
  return encodeURIComponent(value);
}

// Server messages can contain IDs, mail, credentials or signed download URLs.
const codes = new Set([
  "ErrorInvalidIdMalformed", "ErrorInvalidIdEmpty", "ErrorInvalidId", "ErrorItemNotFound",
  "ErrorAccessDenied", "ErrorInvalidRequest", "ErrorInvalidRecipients", "ErrorMailboxNotEnabledForRESTAPI",
  "Request_BadRequest", "InvalidAuthenticationToken", "Authorization_RequestDenied", "InefficientFilter",
  "BadRequest", "ResourceNotFound", "TooManyRequests", "ServiceUnavailable",
  "accessDenied", "invalidRequest", "itemNotFound", "nameAlreadyExists", "quotaLimitReached",
]);

export function graphError(status: number, data: string | Buffer, operation = "Microsoft Graph request"): Error {
  let code: unknown;
  try {
    code = JSON.parse(data.toString())?.error?.code;
  } catch {
    // A proxy can return plain text or no body.
  }
  const detail = typeof code === "string" && codes.has(code) ? " " + code : "";
  const help = status === 401 ? " Check authentication and sign in again if needed."
    : status === 403 ? " Check the account, permissions and delegated consent."
    : status === 404 ? " Check the item and selected account."
    : status === 429 ? " Throttled. Wait before retrying."
    : status >= 500 ? " Check the operation status before retrying." : "";
  return new Error(`${operation} failed (HTTP ${status})${detail}.${help}`);
}

// Retry only reads. Don't replay a possibly accepted mutation, or retry
// earlier than Graph requests when its delay exceeds our wait budget.
export async function retryGraphRead<T extends { status: number }>(
  get: () => Promise<T>, retryAfter: (response: T) => string | null | undefined,
): Promise<T> {
  for (let attempt = 0; ; attempt++) {
    const response = await get();
    if (attempt >= 2 || ![429, 500, 502, 503, 504].includes(response.status)) return response;
    const value = retryAfter(response);
    const wait = value && /^\d+$/.test(value) ? Number(value) * 1000 : Date.parse(value ?? "") - Date.now();
    if (wait > 5000) return response;
    await delay(Math.max(250 * 2 ** attempt, wait || 0));
  }
}
