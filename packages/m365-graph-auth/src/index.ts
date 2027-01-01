import { retryGraphRead } from "./graph.js";
export * from "./graph.js";
import http from "node:http";
import https from "node:https";
import { M365_FEATURE_POLICY, checkMicrosoftApp, hasGraphGrants } from "./feature-policy.js";

export {
  checkMicrosoftApp,
  PERSONAL_CLIENT_ID,
  DEFAULT_M365_FEATURES,
  M365_FEATURE_POLICY,
  M365_FEATURES,
  UnknownM365FeatureError,
  deriveAllowedGraphScopes,
  deriveFeatureGraphScopes,
  expandM365Features,
  getDisallowedGraphScopes,
  inferM365FeaturesFromScopes,
  isM365FeatureEnabled,
  isWorkTenant,
  normalizeGraphScopeNames,
  normalizeM365Features,
  parseM365Features,
} from "./feature-policy.js";

export type M365Feature = keyof typeof M365_FEATURE_POLICY;

export const DEFAULT_TOKEN_BROKER_URL = "http://127.0.0.1:18790/token";
const tokenUrlForTenant = (tenant: string): string =>
  `https://login.microsoftonline.com/${encodeURIComponent(tenant)}/oauth2/v2.0/token`;

export interface HttpResponse {
  status: number;
  headers: http.IncomingHttpHeaders;
  body: Buffer;
}

export interface HttpRequestOptions {
  method: string;
  url: string;
  headers?: Record<string, string>;
  body?: string | Buffer;
  timeoutMs?: number;
  maxResponseBytes?: number;
}

export type HttpRequest = (options: HttpRequestOptions) => Promise<HttpResponse>;

export interface GraphTokenManagerOptions {
  clientId?: string;
  clientSecret?: string;
  refreshToken?: string;
  tenant?: string;
  tokenUrl?: string;
  tokenBrokerUrl?: string;
  tokenBrokerSecret?: string;
  expirySkewMs?: number;
  request?: HttpRequest;
  now?: () => number;
  onRefreshToken?: (refreshToken: string) => void | Promise<void>;
}

export interface AccessToken {
  accessToken: string;
  expiresAt: number;
  workTenant?: true;
}

interface TokenResponse {
  work_tenant?: unknown;
  scope?: unknown;
  access_token?: string;
  expires_in?: number;
  refresh_token?: string;
  error?: string;
  error_description?: string;
}

export function normalizeScopes(scopes: readonly string[]): string[] {
  const unique = new Map<string, string>();
  for (const value of scopes) {
    const scope = value.trim();
    if (scope) unique.set(scope.toLowerCase(), scope);
  }
  return [...unique.entries()]
    .sort(([left], [right]) => left.localeCompare(right))
    .map(([, scope]) => scope);
}

class TransportError extends Error {}

const sendHttp: HttpRequest = ({
  method,
  url,
  headers = {},
  body,
  timeoutMs = 30_000,
  maxResponseBytes,
}) => new Promise((resolve, reject) => {
  const parsed = new URL(url);
  const transport = parsed.protocol === "http:" ? http : https;
  const requestHeaders = { ...headers };
  if (body !== undefined && requestHeaders["Content-Length"] === undefined) {
    requestHeaders["Content-Length"] = String(Buffer.byteLength(body));
  }
  // After headers Node can report an interruption only on IncomingMessage.
  // Keep error listeners through close, but never process a second outcome.
  let settled = false;
  function fail(error: Error) {
    if (settled) return;
    settled = true;
    reject(error);
  }
  const req = transport.request(url, {
    method,
    headers: requestHeaders,
    timeout: timeoutMs,
  }, (res) => {
    const chunks: Buffer[] = [];
    let bytes = 0;
    const interrupted = () => {
      if (!settled) fail(new TransportError("Incomplete HTTP response. Check the operation status before retrying."));
    };
    res.on("error", interrupted);
    res.once("aborted", interrupted);
    res.once("close", interrupted);
    res.on("data", (chunk: Buffer | string) => {
      if (settled) return;
      const buffer = Buffer.isBuffer(chunk) ? chunk : Buffer.from(chunk);
      bytes += buffer.length;
      if (maxResponseBytes !== undefined && bytes > maxResponseBytes) {
        fail(new TransportError(`Microsoft Graph response exceeded ${maxResponseBytes} bytes`));
        res.destroy();
        return;
      }
      chunks.push(buffer);
    });
    res.once("end", () => {
      if (settled) return;
      if (res.complete === false || res.aborted) return interrupted();
      settled = true;
      resolve({
        status: res.statusCode ?? 0,
        headers: res.headers,
        body: Buffer.concat(chunks),
      });
    });
  });
  req.on("error", () => fail(new TransportError("HTTP connection failed. Check connectivity and operation status before retrying.")));
  req.on("timeout", () => {
    if (settled) return;
    fail(new TransportError(`HTTP request timed out after ${timeoutMs}ms`));
    req.destroy();
  });
  if (body !== undefined) req.write(body);
  req.end();
});

export const nodeHttpRequest: HttpRequest = async options => {
  try {
    return await sendHttp(options);
  } catch (error) {
    if (error instanceof TransportError) throw error;
    throw new Error("HTTP request failed. Check configuration and operation status before retrying.");
  }
};

export function graphRequest(options: HttpRequestOptions) {
  const send = () => nodeHttpRequest(options);
  return options.method === "GET"
    ? retryGraphRead(send, response => response.headers?.["retry-after"])
    : send();
}

/** A rejected grant must invalidate the cached token, even across a broker. */
export class GrantError extends Error {}

function parseTokenResponse(response: HttpResponse, source: string, scopes: string[]): TokenResponse {
  const Failure = response.status >= 500 || response.status === 429 ? Error : GrantError;
  let parsed: TokenResponse;
  try {
    parsed = JSON.parse(response.body.toString("utf8")) as TokenResponse;
  } catch {
    throw new Failure(`${source} returned HTTP ${response.status} with an invalid JSON response`);
  }
  if (!parsed || typeof parsed !== "object" || Array.isArray(parsed)) {
    throw new Failure(`${source} returned HTTP ${response.status} without a JSON object`);
  }
  if (response.status < 200 || response.status >= 300 || parsed.error) {
    const detail = parsed.error === "invalid_grant"
      ? "invalid_grant — Check consent and sign in again with the intended account."
      : parsed.error === "scope_not_allowed" || parsed.error === "invalid_scope"
        ? "Check requested scopes, consent and configured features."
        : "Check credentials, account and delegated consent.";
    throw new Failure(`${source} failed (HTTP ${response.status}): ${detail}`);
  }
  if (typeof parsed.access_token !== "string" || !parsed.access_token.trim() || /\s/.test(parsed.access_token)) {
    throw new Failure(`${source} returned HTTP ${response.status} without an access_token`);
  }
  // OAuth permits omission when unchanged. Legacy brokers also omit scope.
  if (parsed.scope !== undefined && !hasGraphGrants(parsed.scope, scopes)) {
    throw new GrantError(`${source} returned incomplete scopes. Check delegated consent for this account.`);
  }
  return parsed;
}

export function validateBrokerUrl(value: string): string {
  const url = URL.parse(value);
  if (!url || !/^https?:\/\//i.test(value) || url.username || url.password || /[?#\\\s]/.test(value)) {
    throw new Error("Use an absolute token broker URL without credentials, query or fragment");
  }
  if (url.protocol === "https:") return url.toString();
  const loopback = url.hostname === "127.0.0.1"
    || url.hostname === "::1"
    || url.hostname === "[::1]"
    || url.hostname === "localhost";
  if (url.protocol !== "http:" || !loopback) {
    throw new Error("Token broker URLs must use HTTPS, except for loopback HTTP");
  }
  return url.toString();
}

export class GraphTokenManager {
  private readonly options: GraphTokenManagerOptions;
  private readonly request: HttpRequest;
  private readonly now: () => number;
  private readonly expirySkewMs: number;
  private readonly cache = new Map<string, AccessToken>();
  private refreshToken?: string;
  private mutex: Promise<void> = Promise.resolve();

  constructor(options: GraphTokenManagerOptions) {
    this.options = options;
    this.request = options.request ?? nodeHttpRequest;
    this.now = options.now ?? Date.now;
    this.expirySkewMs = options.expirySkewMs ?? 60_000;
    this.refreshToken = options.refreshToken;
    if (options.tokenBrokerUrl) validateBrokerUrl(options.tokenBrokerUrl);
  }

  async getAccessToken(scopes: readonly string[]): Promise<string> {
    return (await this.getToken(scopes)).accessToken;
  }

  async getToken(scopes: readonly string[]): Promise<AccessToken> {
    const normalized = normalizeScopes(scopes);
    if (normalized.length === 0 || normalized.some(scope => /\s/.test(scope))) {
      throw new Error("At least one Microsoft Graph scope is required");
    }
    const key = normalized.map((scope) => scope.toLowerCase()).join(" ");
    const cached = this.cache.get(key);
    if (cached && cached.expiresAt > this.now() + this.expirySkewMs) {
      return cached;
    }

    return this.runExclusive(async () => {
      const current = this.cache.get(key);
      if (current && current.expiresAt > this.now() + this.expirySkewMs) {
        return current;
      }
      try {
        const token = this.options.tokenBrokerUrl
          ? await this.requestBrokerToken(normalized)
          : await this.refreshDirectly(normalized);
        this.cache.set(key, token);
        return token;
      } catch (error) {
        if (error instanceof GrantError) {
          this.cache.delete(key);
          throw error;
        }
        const stillValid = this.cache.get(key);
        if (stillValid && stillValid.expiresAt > this.now()) {
          return stillValid;
        }
        throw error;
      }
    });
  }

  invalidateAccessToken(rejected: string): void {
    for (const [key, token] of this.cache) {
      if (token.accessToken === rejected) this.cache.delete(key);
    }
  }

  invalidate(scopes?: readonly string[]): void {
    if (!scopes) {
      this.cache.clear();
      return;
    }
    const key = normalizeScopes(scopes).map((scope) => scope.toLowerCase()).join(" ");
    this.cache.delete(key);
  }

  private async runExclusive<T>(work: () => Promise<T>): Promise<T> {
    const previous = this.mutex;
    let release: () => void = () => {};
    this.mutex = new Promise<void>((resolve) => {
      release = resolve;
    });
    await previous;
    try {
      return await work();
    } finally {
      release();
    }
  }

  private async requestBrokerToken(scopes: string[]): Promise<AccessToken> {
    const secret = this.options.tokenBrokerSecret;
    if (!secret) {
      throw new Error("A token broker secret is required when tokenBrokerUrl is configured");
    }
    const response = await this.request({
      method: "POST",
      maxResponseBytes: 1024 * 1024,
      url: validateBrokerUrl(this.options.tokenBrokerUrl ?? DEFAULT_TOKEN_BROKER_URL),
      headers: {
        Authorization: `Bearer ${secret}`,
        Accept: "application/json",
        "Content-Type": "application/json",
      },
      body: JSON.stringify({ scopes }),
    });
    const parsed = parseTokenResponse(response, "Microsoft 365 token broker", scopes);
    const token = this.toCachedToken(parsed);
    if (parsed.work_tenant === true) token.workTenant = true;
    return token;
  }

  private async refreshDirectly(scopes: string[]): Promise<AccessToken> {
    if (!this.options.clientId) {
      throw new Error("M365_CLIENT_ID must be set for direct token refresh");
    }
    checkMicrosoftApp(this.options.tenant ?? "consumers", this.options.clientId);
    if (!this.refreshToken) {
      throw new Error("M365_REFRESH_TOKEN must be set for direct token refresh");
    }
    const params: Record<string, string> = {
      client_id: this.options.clientId,
      refresh_token: this.refreshToken,
      grant_type: "refresh_token",
      scope: scopes.join(" "),
    };
    if (this.options.clientSecret) params.client_secret = this.options.clientSecret;
    const response = await this.request({
      method: "POST",
      maxResponseBytes: 1024 * 1024,
      url: this.options.tokenUrl ?? tokenUrlForTenant(this.options.tenant ?? "consumers"),
      headers: {
        Accept: "application/json",
        "Content-Type": "application/x-www-form-urlencoded",
      },
      body: new URLSearchParams(params).toString(),
    });
    const parsed = parseTokenResponse(response, "Microsoft OAuth token refresh", scopes);
    if (parsed.refresh_token && parsed.refresh_token !== this.refreshToken) {
      await this.options.onRefreshToken?.(parsed.refresh_token);
      this.refreshToken = parsed.refresh_token;
    }
    return this.toCachedToken(parsed);
  }

  private toCachedToken(parsed: TokenResponse): AccessToken {
    return {
      accessToken: parsed.access_token as string,
      expiresAt: this.now() + Math.max(1, parsed.expires_in ?? 3600) * 1000,
    };
  }
}
