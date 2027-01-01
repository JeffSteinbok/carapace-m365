import { describe, expect, it, vi } from "vitest";
import {
  DEFAULT_M365_FEATURES,
  GraphTokenManager,
  deriveAllowedGraphScopes,
  inferM365FeaturesFromScopes,
  isM365FeatureEnabled,
  parseM365Features,
  retryGraphRead,
  type HttpRequest,
  type HttpResponse,
} from "../src/index.js";

function response(body: Record<string, unknown>, status = 200): HttpResponse {
  return {
    status,
    headers: {},
    body: Buffer.from(JSON.stringify(body)),
  };
}

describe("Microsoft 365 feature policy", () => {
  it("strictly normalizes features and preserves the default feature set", () => {
    expect(parseM365Features(undefined)).toEqual(DEFAULT_M365_FEATURES);
    expect(parseM365Features(" MAIL.READ,Mail.Read,files.readwrite ")).toEqual([
      "Mail.Read",
      "Files.ReadWrite",
    ]);
    expect(() => parseM365Features("Mail.Read,unknown")).toThrow(
      "Unknown Microsoft 365 feature(s): unknown",
    );
    expect(() => parseM365Features(["Mail.Read", 42])).toThrow(
      "Microsoft 365 features must be strings",
    );
  });

  it("applies write-to-read implications when deriving allowed scopes", () => {
    expect(isM365FeatureEnabled(["Mail.ReadWrite"], "Mail.Read")).toBe(true);
    expect(isM365FeatureEnabled(["Mail.Send"], "Mail.Read")).toBe(false);
    expect(deriveAllowedGraphScopes(["Calendars.ReadWrite", "Files.ReadWrite"])).toEqual([
      "Calendars.ReadWrite",
      "Files.ReadWrite",
      "Calendars.Read",
      "Files.Read",
    ]);
  });

  it("keeps rule scopes opt-in and requests both names only for rule writers", () => {
    expect(deriveAllowedGraphScopes(DEFAULT_M365_FEATURES).join()).not.toContain("MailboxSettings");
    expect(deriveAllowedGraphScopes(["MailboxSettings.Read"])).toEqual(["MailboxSettings.Read"]);
    expect(deriveAllowedGraphScopes(["MailboxSettings.ReadWrite"])).toEqual([
      "MailboxSettings.ReadWrite", "MailboxSettings.Read",
    ]);
    expect(inferM365FeaturesFromScopes(["mailboxsettings.readwrite"])).toEqual({
      features: ["MailboxSettings.ReadWrite"], unknownScopes: [],
    });
  });

  it("infers only features represented by exact known scope names", () => {
    expect(inferM365FeaturesFromScopes([
      "mail.read",
      "Files.ReadWrite",
      "User.Read",
    ])).toEqual({
      features: ["Mail.Read", "Files.ReadWrite"],
      unknownScopes: ["User.Read"],
    });
  });
});

describe("GraphTokenManager", () => {
  it("normalizes scopes and caches access tokens", async () => {
    const request = vi.fn<HttpRequest>().mockResolvedValue(response({
      access_token: "cached-token",
      expires_in: 3600,
    }));
    const manager = new GraphTokenManager({
      clientId: "client",
      refreshToken: "refresh",
      request,
    });

    expect(await manager.getAccessToken(["Mail.Read", "mail.read"])).toBe("cached-token");
    expect(await manager.getAccessToken(["mail.read"])).toBe("cached-token");
    expect(request).toHaveBeenCalledTimes(1);
    expect(String(request.mock.calls[0][0].body)).toContain("scope=mail.read");
    expect(String(request.mock.calls[0][0].body)).not.toContain("client_secret");
  });

  it("keeps OAuth tokens for rule reads, writes and ordinary mail separate", async () => {
    const request = vi.fn<HttpRequest>(async ({ body }) => response({
      access_token: new URLSearchParams(String(body)).get("scope"),
    }));
    const manager = new GraphTokenManager({ clientId: "client", refreshToken: "refresh", request });
    for (const scope of ["MailboxSettings.Read", "MailboxSettings.ReadWrite", "Mail.Read", "MailboxSettings.Read"]) {
      expect(await manager.getAccessToken([scope])).toBe(scope);
    }
    expect(request).toHaveBeenCalledTimes(3);
  });

  it("serializes refreshes across different scope sets", async () => {
    let active = 0;
    let maxActive = 0;
    const releases: Array<() => void> = [];
    const request: HttpRequest = async () => {
      active += 1;
      maxActive = Math.max(maxActive, active);
      await new Promise<void>((resolve) => releases.push(resolve));
      active -= 1;
      return response({ access_token: `token-${releases.length}`, expires_in: 3600 });
    };
    const manager = new GraphTokenManager({
      clientId: "client",
      refreshToken: "refresh",
      request,
    });

    const first = manager.getAccessToken(["Mail.Read"]);
    const second = manager.getAccessToken(["Files.Read"]);
    await vi.waitFor(() => expect(releases).toHaveLength(1));
    releases.shift()?.();
    await vi.waitFor(() => expect(releases).toHaveLength(1));
    releases.shift()?.();
    await Promise.all([first, second]);
    expect(maxActive).toBe(1);
  });

  it("persists rotated refresh tokens before using them", async () => {
    const persisted: string[] = [];
    const request = vi.fn<HttpRequest>()
      .mockResolvedValueOnce(response({
        access_token: "first",
        expires_in: 1,
        refresh_token: "rotated",
      }))
      .mockImplementationOnce(async (options) => {
        expect(String(options.body)).toContain("refresh_token=rotated");
        return response({ access_token: "second", expires_in: 3600 });
      });
    let now = 1_000;
    const manager = new GraphTokenManager({
      clientId: "client",
      refreshToken: "initial",
      expirySkewMs: 0,
      now: () => now,
      request,
      onRefreshToken: async (token) => {
        persisted.push(token);
      },
    });

    expect(await manager.getAccessToken(["Mail.Read"])).toBe("first");
    now += 1_001;
    expect(await manager.getAccessToken(["Mail.Read"])).toBe("second");
    expect(persisted).toEqual(["rotated"]);
  });

  it("authenticates broker requests and never falls back to direct refresh", async () => {
    const request = vi.fn<HttpRequest>().mockImplementation(async (options) => {
      expect(options.url).toBe("http://127.0.0.1:18790/token");
      expect(options.headers?.Authorization).toBe("Bearer broker-secret");
      expect(JSON.parse(String(options.body))).toEqual({ scopes: ["Mail.Read"] });
      throw new Error("broker unavailable");
    });
    const manager = new GraphTokenManager({
      clientId: "client",
      refreshToken: "direct-refresh",
      tokenBrokerUrl: "http://127.0.0.1:18790/token",
      tokenBrokerSecret: "broker-secret",
      request,
    });

    await expect(manager.getAccessToken(["Mail.Read"])).rejects.toThrow("broker unavailable");
    expect(request).toHaveBeenCalledTimes(1);
  });

  it("uses a still-valid cached token during a broker outage", async () => {
    let now = 1_000;
    const request = vi.fn<HttpRequest>()
      .mockResolvedValueOnce(response({ access_token: "local-cache", expires_in: 30 }))
      .mockRejectedValueOnce(new Error("broker unavailable"));
    const manager = new GraphTokenManager({
      tokenBrokerUrl: "http://127.0.0.1:18790/token",
      tokenBrokerSecret: "broker-secret",
      expirySkewMs: 60_000,
      now: () => now,
      request,
    });

    expect(await manager.getAccessToken(["Mail.Read"])).toBe("local-cache");
    now += 1_000;
    expect(await manager.getAccessToken(["Mail.Read"])).toBe("local-cache");
    expect(request).toHaveBeenCalledTimes(2);
  });

  it("rejects a null token response with the source and status", async () => {
    const manager = new GraphTokenManager({
      clientId: "client", refreshToken: "refresh-secret",
      request: async () => ({ status: 200, headers: {}, body: Buffer.from("null") }),
    });
    await expect(manager.getAccessToken(["Mail.Read"])).rejects.toThrow(
      "Microsoft OAuth token refresh returned HTTP 200 without a JSON object",
    );
  });

  it("surfaces OAuth errors without exposing request credentials", async () => {
    const request = vi.fn<HttpRequest>().mockResolvedValue(response({
      error: "invalid_grant",
      error_description: "private details refresh-secret client-secret",
    }, 400));
    const manager = new GraphTokenManager({
      clientId: "client",
      clientSecret: "client-secret",
      refreshToken: "refresh-secret",
      request,
    });

    await expect(manager.getAccessToken(["Files.Read"])).rejects.toThrow(
      /^Microsoft OAuth token refresh failed .*invalid_grant — Check consent and sign in again with the intended account\.$/,
    );
  });
});

it("retries throttled and transient reads but respects long Retry-After delays", async () => {
  const read = vi.fn().mockResolvedValueOnce({ status: 429 })
    .mockResolvedValueOnce({ status: 503 }).mockResolvedValueOnce({ status: 200 });
  expect((await retryGraphRead(read, () => undefined)).status).toBe(200);
  const busy = vi.fn().mockResolvedValue({ status: 429 });
  expect((await retryGraphRead(busy, () => "60")).status).toBe(429);
  expect(busy).toHaveBeenCalledOnce();
});

it.each(["direct", "broker"])("checks all reported grants before cache or rotation in %s mode", async mode => {
  const request = vi.fn<HttpRequest>()
    .mockResolvedValueOnce(response({ access_token: "cached", expires_in: 20, scope: "Mail.Read Files.Read" }))
    .mockResolvedValueOnce(response({ access_token: "partial", scope: "Mail.Read", refresh_token: "private" }))
    .mockResolvedValueOnce(response({ access_token: "full", scope: "mail.read https://graph.microsoft.com/Files.Read" }));
  const onRefreshToken = vi.fn();
  const config = mode === "direct" ? { clientId: "own", tenant: "organizations", refreshToken: "mock" }
    : { tokenBrokerUrl: "https://broker.example.invalid/token/work", tokenBrokerSecret: "mock" };
  const manager = new GraphTokenManager({ ...config, request, onRefreshToken });
  const scopes = ["Mail.Read", "Files.Read"];
  expect(await manager.getAccessToken(scopes)).toBe("cached");
  await expect(manager.getAccessToken(scopes)).rejects.toThrow("incomplete scopes");
  expect(onRefreshToken).not.toHaveBeenCalled();
  expect(await manager.getAccessToken(scopes)).toBe("full");
  expect(request).toHaveBeenCalledTimes(3);
});

it("never retries a token request or falls back after explicit denial", async () => {
  const request = vi.fn<HttpRequest>()
    .mockResolvedValueOnce(response({ access_token: "cached", expires_in: 30 }))
    .mockResolvedValueOnce(response({ error: "scope_not_allowed" }, 403));
  const manager = new GraphTokenManager({
    tokenBrokerUrl: "https://broker.example.invalid/token", tokenBrokerSecret: "mock", request,
  });
  await manager.getAccessToken(["Mail.Read"]);
  await expect(manager.getAccessToken(["Mail.Read"])).rejects.toThrow("HTTP 403");
  expect(request).toHaveBeenCalledTimes(2);
});
