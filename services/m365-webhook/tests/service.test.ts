import { afterEach, describe, expect, it, vi } from "vitest";
import http from "node:http";
import https from "node:https";
import { PassThrough } from "node:stream";
import { mkdirSync, readFileSync, rmSync, statSync, writeFileSync } from "node:fs";
import { resolve } from "node:path";
import {
  DEFAULT_M365_FEATURES,
  GrantError,
  GraphTokenManager,
  nodeHttpRequest,
  type HttpRequest,
} from "@carapace/m365-graph-auth";
import { ActionRegistry } from "carapace-mail-runtime";
import {
  createServiceServer,
  ensureSubscription,
  type AccountContext,
  validateAgentRoutes,
} from "../src/index.js";
import * as dispatch from "../src/dispatch.js";
import { handleNotification, readBody } from "../src/handlers.js";
import { GraphClient } from "../src/graph.js";
import { StateStore } from "../src/state.js";

const scratch = resolve("services", "m365-webhook", ".test-state");
const validAuthorization = ["Bearer", "expected-secret"].join(" ");

afterEach(() => {
  rmSync(scratch, { recursive: true, force: true });
});

function callServer(
  port: number,
  options: {
    authorization?: string;
    path?: string;
    method?: "GET" | "POST";
    body?: unknown;
  },
): Promise<{ status: number; body: string }> {
  return new Promise((resolveRequest, reject) => {
    const body = JSON.stringify(options.body ?? {});
    const req = http.request({
      hostname: "127.0.0.1",
      port,
      path: options.path ?? "/token",
      method: options.method ?? "POST",
      headers: {
        ...(options.authorization ? { Authorization: options.authorization } : {}),
        "Content-Type": "application/json",
        "Content-Length": String(Buffer.byteLength(body)),
      },
    }, (res) => {
      let responseBody = "";
      res.on("data", (chunk: Buffer | string) => {
        responseBody += chunk.toString();
      });
      res.on("end", () => resolveRequest({
        status: res.statusCode ?? 0,
        body: responseBody,
      }));
    });
    req.on("error", reject);
    req.end(body);
  });
}

describe("Graph webhook requests", () => {

  it("rejects malformed targets, batches and misrouted notifications on a single account", async () => {
    const store = new StateStore(resolve(scratch, "single.json"));
    store.save({ subscriptionId: "current" });
    const fetchMessage = vi.fn().mockResolvedValue({ id: "fresh" });
    const config = {
      tokenPath: "/token", tokenBrokerSecret: "expected-secret", webhookPath: "/m365/webhook",
      features: [...DEFAULT_M365_FEATURES],
    };
    const server = createServiceServer({
      config, notificationStore: store, clientState: "state", registry: new ActionRegistry(),
      getPipelineRules: () => [], notifyChannel: "test", notifyTarget: "test", pipelineWorkspace: scratch,
      tokenSource: { getToken: vi.fn().mockRejectedValue(new Error("private-token")) },
      graph: { fetchMessage } as unknown as GraphClient,
    });
    await new Promise<void>(done => server.listen(0, "127.0.0.1", done));
    const port = (server.address() as { port: number }).port;
    const item = { subscriptionId: "current", clientState: "state", resourceData: { id: "fresh" } };
    const post = (value: unknown[]) => callServer(port, { path: "/m365/webhook", body: { value } });
    try {
      expect((await callServer(port, { path: "//[" })).status).toBe(400);
      expect((await post(Array(1001).fill(item))).status).toBe(400);
      const failed = await callServer(port, { authorization: validAuthorization, body: { scopes: ["Mail.Read"] } });
      expect(failed.status).toBe(502);
      expect(failed.body).not.toContain("private-token");
      await post([{ ...item, subscriptionId: "old" }, { ...item, clientState: "wrong" },
        { ...item, resourceData: { id: ".." } }, { ...item, resourceData: { id: {} } }]);
      expect(fetchMessage).not.toHaveBeenCalled();
      await post([item]);
      await vi.waitFor(() => expect(fetchMessage).toHaveBeenCalledWith("fresh"));
      config.features = ["Mail.Send"];
      await post([{ ...item, resourceData: { id: "disabled" } }]);
      expect(fetchMessage).toHaveBeenCalledOnce();
    } finally {
      await new Promise<void>(done => server.close(() => done()));
    }
  });

  it("echoes validation tokens on POST only and keeps the root alias", async () => {
    const server = createServiceServer({
      config: {
        tokenPath: "/token",
        tokenBrokerSecret: "expected-secret",
        webhookPath: "/m365/webhook",
        features: [...DEFAULT_M365_FEATURES],
      },
      tokenSource: { getToken: vi.fn() },
    });
    await new Promise<void>((done) => server.listen(0, "127.0.0.1", done));
    const address = server.address();
    if (!address || typeof address === "string") throw new Error("Expected a TCP address");
    try {
      for (const path of ["/m365/webhook?validationToken=sample", "/?validationToken=sample"]) {
        await expect(callServer(address.port, { path })).resolves.toEqual({ status: 200, body: "sample" });
        await expect(callServer(address.port, { path, method: "GET" })).resolves.toMatchObject({ status: 405 });
      }
    } finally {
      await new Promise<void>((done) => server.close(() => done()));
    }
  });

  it("decodes the entire request body within the raw byte limit", async () => {
    const text = Buffer.from("🦀");
    const req = new PassThrough();
    const body = readBody(req as unknown as http.IncomingMessage, text.length);
    req.write(text.subarray(0, 2));
    req.end(text.subarray(2));
    await expect(body).resolves.toBe("🦀");

    const oversized = new PassThrough();
    const oversizedBody = readBody(oversized as unknown as http.IncomingMessage, text.length - 1);
    oversized.end(text);
    await expect(oversizedBody).rejects.toThrow("request body too large");
  });
});

describe("m365 webhook token broker", () => {
  it("evicts both near-expiry tokens on a partial grant, even if the next refresh fails transiently", async () => {
    const oauthResponse = (status: number, body: object) => ({
      status, headers: {}, body: Buffer.from(JSON.stringify(body)),
    });
    const outage = oauthResponse(503, { error: "temporarily_unavailable" });
    const refresh = vi.fn<HttpRequest>()
      .mockResolvedValueOnce(oauthResponse(200, {
        access_token: "cached-secret", scope: "Mail.Read Mail.Send", expires_in: 45,
      }))
      .mockResolvedValueOnce(outage)
      .mockResolvedValueOnce(oauthResponse(200, {
        access_token: "partial-secret", scope: "Mail.Send", refresh_token: "rotated-secret",
      }))
      .mockResolvedValueOnce(outage);
    const onRefreshToken = vi.fn();
    const broker = new GraphTokenManager({
      clientId: "client", refreshToken: "refresh-secret", request: refresh, onRefreshToken,
    });
    const server = createServiceServer({
      config: {
        tokenPath: "/token", tokenBrokerSecret: "expected-secret", webhookPath: "/webhook",
        features: [...DEFAULT_M365_FEATURES],
      },
      tokenSource: broker,
    });
    await new Promise<void>(done => server.listen(0, "127.0.0.1", done));
    const port = (server.address() as { port: number }).port;
    const responses: Array<{ status: number; body: unknown }> = [];
    const client = new GraphTokenManager({
      tokenBrokerUrl: `http://127.0.0.1:${port}/token`, tokenBrokerSecret: "expected-secret",
      request: async options => {
        const response = await nodeHttpRequest(options);
        responses.push({ status: response.status, body: JSON.parse(response.body.toString()) });
        return response;
      },
    });
    const graph = new GraphClient(client);
    const graphRequest = vi.spyOn(https, "request").mockImplementation(() => {
      throw new Error("Unexpected Graph request");
    });
    try {
      // Prime both caches inside the 60-second refresh window. A genuine
      // outage can use the still-valid token before the grant is denied.
      expect(await client.getAccessToken(["Mail.Read"])).toBe("cached-secret");
      expect(await client.getAccessToken(["Mail.Read"])).toBe("cached-secret");
      const denied = graph.fetchMessage("message");
      await expect(denied).rejects.toBeInstanceOf(GrantError);
      await expect(denied).rejects.toThrow(
        /^Microsoft 365 token broker failed \(HTTP 403\): Check credentials, account and delegated consent\.$/,
      );
      expect(responses[2]).toEqual({ status: 403, body: { error: "grant_denied" } });
      await expect(graph.fetchMessage("message")).rejects.toThrow(/HTTP 502/);
      expect(responses.map(response => response.status)).toEqual([200, 200, 403, 502]);
      expect(refresh).toHaveBeenCalledTimes(4);
      expect(onRefreshToken).not.toHaveBeenCalled();
      expect(graphRequest).not.toHaveBeenCalled();
    } finally {
      graphRequest.mockRestore();
      await new Promise<void>(done => server.close(() => done()));
    }
  });

  it("requires the configured bearer secret", async () => {
    const getToken = vi.fn().mockResolvedValue({
      accessToken: "broker-token",
      expiresAt: Date.now() + 3_600_000,
    });
    const server = createServiceServer({
      config: {
        tokenPath: "/token",
        tokenBrokerSecret: "expected-secret",
        webhookPath: "/m365/webhook",
        features: [...DEFAULT_M365_FEATURES],
      },
      tokenSource: { getToken },
    });
    await new Promise<void>((resolveListen) => server.listen(0, "127.0.0.1", resolveListen));
    const address = server.address();
    const port = typeof address === "object" && address ? address.port : 0;

    const unauthorized = await callServer(port, {
      authorization: "Bearer wrong-secret",
      body: { scopes: ["Mail.Read"] },
    });
    const authorized = await callServer(port, {
      authorization: "Bearer expected-secret",
      body: { scopes: ["Mail.Read"] },
    });
    await new Promise<void>((resolveClose) => server.close(() => resolveClose()));

    expect(unauthorized.status).toBe(401);
    expect(authorized.status).toBe(200);
    expect(JSON.parse(authorized.body).access_token).toBe("broker-token");
    expect(getToken).toHaveBeenCalledOnce();
    expect(getToken).toHaveBeenCalledWith(["Mail.Read"]);
  });

  it("allows only scopes authorized by the service feature allowlist", async () => {
    const getToken = vi.fn().mockResolvedValue({
      accessToken: "broker-token",
      expiresAt: Date.now() + 3_600_000,
    });
    const server = createServiceServer({
      config: {
        tokenPath: "/token",
        tokenBrokerSecret: "expected-secret",
        webhookPath: "/m365/webhook",
        features: ["Files.Read"],
      },
      tokenSource: { getToken },
    });
    await new Promise<void>((resolveListen) => server.listen(0, "127.0.0.1", resolveListen));
    const address = server.address();
    const port = typeof address === "object" && address ? address.port : 0;

    const allowed = await callServer(port, {
      authorization: validAuthorization,
      body: { scopes: ["files.read"] },
    });
    const denied = await callServer(port, {
      authorization: validAuthorization,
      body: { scopes: ["Files.ReadWrite"] },
    });
    const unknown = await callServer(port, {
      authorization: validAuthorization,
      body: { scopes: ["User.Read"] },
    });
    await new Promise<void>((resolveClose) => server.close(() => resolveClose()));

    expect(allowed.status).toBe(200);
    expect(denied.status).toBe(403);
    expect(JSON.parse(denied.body)).toMatchObject({
      error: "scope_not_allowed",
    });
    expect(unknown.status).toBe(403);
    expect(getToken).toHaveBeenCalledOnce();
    expect(getToken).toHaveBeenCalledWith(["files.read"]);
  });

  it("atomically persists refresh-token rotation without losing subscription state", async () => {
    const path = resolve(scratch, "state.json");
    const store = new StateStore(path);
    store.save({
      refreshToken: "initial",
      subscriptionId: "subscription-1",
      expirationDateTime: "2026-08-07T00:00:00.000Z",
    });
    const request: HttpRequest = async () => ({
      status: 200,
      headers: {},
      body: Buffer.from(JSON.stringify({
        access_token: "access",
        expires_in: 3600,
        refresh_token: "rotated",
      })),
    });
    const manager = new GraphTokenManager({
      clientId: "client",
      refreshToken: "initial",
      request,
      onRefreshToken: async (refreshToken) => {
        store.update({ refreshToken });
      },
    });

    await manager.getAccessToken(["Mail.Read"]);
    expect(store.load()).toEqual({
      refreshToken: "rotated",
      subscriptionId: "subscription-1",
      expirationDateTime: "2026-08-07T00:00:00.000Z",
    });
  });

  it("reuses a valid persisted Graph subscription after restart", async () => {
    const store = new StateStore(resolve(scratch, "subscription-state.json"));
    const state = {
      refreshToken: "refresh",
      subscriptionId: "subscription-1",
      expirationDateTime: new Date(Date.now() + 24 * 60 * 60 * 1000).toISOString(),
      notificationUrl: "https://example.test/m365/webhook",
      clientState: "client-state",
    };
    store.save(state);
    const createSubscription = vi.fn();
    const renewSubscription = vi.fn();
    const deleteSubscription = vi.fn();
    const graph = {
      createSubscription,
      renewSubscription,
      deleteSubscription,
    } as unknown as GraphClient;

    await ensureSubscription(graph, store, {
      webhookUrl: "https://example.test/m365/webhook",
      clientState: "client-state",
    });

    expect(createSubscription).not.toHaveBeenCalled();
    expect(renewSubscription).not.toHaveBeenCalled();
    expect(deleteSubscription).not.toHaveBeenCalled();
    expect(store.load()).toEqual(state);
  });

  it("replaces a persisted Graph subscription when its configuration changes", async () => {
    const store = new StateStore(resolve(scratch, "changed-subscription-state.json"));
    store.save({
      refreshToken: "refresh",
      subscriptionId: "subscription-old",
      expirationDateTime: new Date(Date.now() + 24 * 60 * 60 * 1000).toISOString(),
      notificationUrl: "https://old.example.test/m365/webhook",
      clientState: "old-client-state",
    });
    const deleteSubscription = vi.fn().mockResolvedValue(undefined);
    const renewSubscription = vi.fn();
    const createSubscription = vi.fn().mockResolvedValue({
      id: "subscription-new",
      expirationDateTime: "2026-08-07T00:00:00.000Z",
    });
    const graph = {
      createSubscription,
      renewSubscription,
      deleteSubscription,
    } as unknown as GraphClient;

    await ensureSubscription(graph, store, {
      webhookUrl: "https://new.example.test/m365/webhook",
      clientState: "new-client-state",
    });

    expect(deleteSubscription).toHaveBeenCalledWith("subscription-old");
    expect(renewSubscription).not.toHaveBeenCalled();
    expect(createSubscription).toHaveBeenCalledWith(expect.objectContaining({
      notificationUrl: "https://new.example.test/m365/webhook",
      clientState: "new-client-state",
    }));
    expect(store.load()).toEqual({
      refreshToken: "refresh",
      subscriptionId: "subscription-new",
      expirationDateTime: "2026-08-07T00:00:00.000Z",
      notificationUrl: "https://new.example.test/m365/webhook",
      clientState: "new-client-state",
    });
  });

  it("replaces a legacy Graph subscription without persisted configuration", async () => {
    const store = new StateStore(resolve(scratch, "legacy-subscription-state.json"));
    store.save({
      refreshToken: "refresh",
      subscriptionId: "subscription-legacy",
      expirationDateTime: new Date(Date.now() + 24 * 60 * 60 * 1000).toISOString(),
    });
    const deleteSubscription = vi.fn().mockResolvedValue(undefined);
    const createSubscription = vi.fn().mockResolvedValue({
      id: "subscription-new",
      expirationDateTime: "2026-08-07T00:00:00.000Z",
    });
    const graph = {
      createSubscription,
      renewSubscription: vi.fn(),
      deleteSubscription,
    } as unknown as GraphClient;

    await ensureSubscription(graph, store, {
      webhookUrl: "https://example.test/m365/webhook",
      clientState: "client-state",
    });

    expect(deleteSubscription).toHaveBeenCalledWith("subscription-legacy");
    expect(createSubscription).toHaveBeenCalledOnce();
    expect(store.load()).toEqual({
      refreshToken: "refresh",
      subscriptionId: "subscription-new",
      expirationDateTime: "2026-08-07T00:00:00.000Z",
      notificationUrl: "https://example.test/m365/webhook",
      clientState: "client-state",
    });
  });

  it("does not create a replacement when old subscription cleanup fails", async () => {
    const store = new StateStore(resolve(scratch, "failed-cleanup-state.json"));
    store.save({
      subscriptionId: "subscription-old",
      expirationDateTime: new Date(Date.now() + 24 * 60 * 60 * 1000).toISOString(),
      notificationUrl: "https://old.example.test/m365/webhook",
      clientState: "old-client-state",
    });
    const deleteSubscription = vi.fn().mockRejectedValue(new Error("Graph unavailable"));
    const createSubscription = vi.fn();
    const graph = {
      createSubscription,
      renewSubscription: vi.fn(),
      deleteSubscription,
    } as unknown as GraphClient;

    await expect(ensureSubscription(graph, store, {
      webhookUrl: "https://new.example.test/m365/webhook",
      clientState: "new-client-state",
    })).rejects.toThrow("refusing replacement");

    expect(createSubscription).not.toHaveBeenCalled();
    expect(store.load().subscriptionId).toBe("subscription-old");
  });

  it("sends only each gate's selected fields and keeps both logs content-free", async () => {
    mkdirSync(scratch, { recursive: true });
    const requests = resolve(scratch, "requests.jsonl");
    const log_file = resolve(scratch, "gates.jsonl");
    const command = [process.execPath, "-e", `
      require("node:fs").appendFileSync(process.argv[1], process.argv[2] + "\\n");
      const req = JSON.parse(process.argv[2]);
      console.log(JSON.stringify(req.purpose === "mail-gate.none"
        ? { status: "unavailable", reason: "private failure" }
        : { status: "ok", answers: { urgent: { probabilityTrue: 0.8 } } }));
    `, requests, "{params}"];
    const questions = { urgent: { type: "boolean", instructions: "Urgent?", criteria: { true: "yes", false: "no" } } };
    const decision_gates = {
      minimal: { questions },
      domain: { questions, fields: ["senderDomain"] },
      excerpt: { questions, fields: ["bodyExcerpt"], body_chars: 7 },
      legacy: { questions, body_chars: 3 },
      none: { questions, fields: [], body_chars: 100, on_unavailable: "block" },
      invalid: { questions, fields: ["unknown"] },
    };
    const registry = new ActionRegistry();
    const handler = vi.fn(async () => []);
    registry.register("test", handler);
    const logger = vi.fn();
    const graph = { fetchMessage: async () => ({
      id: "private-id", subject: "private subject", bodyPreview: "private body",
      from: { emailAddress: { name: "private name", address: "private@example.test" } },
    }) } as unknown as GraphClient;
    await handleNotification(JSON.stringify({ value: [{ clientState: "ok", resourceData: { id: "private-id" } }] }), {
      graph, registry, logger, clientState: "ok", pipelineWorkspace: scratch,
      notifyChannel: "test", notifyTarget: "test",
      runtimeConfig: { decisions: { command, log_file }, decision_gates },
      pipelineRules: Object.keys(decision_gates).map(gate => ({ id: "rule", gate, actions: ["test"], continue: true })),
    });
    const lines = (file: string) => readFileSync(file, "utf8").trim().split("\n").map(line => JSON.parse(line));
    expect(lines(requests).map(req => req.request.state.email)).toEqual([
      { subject: "private subject" }, { senderDomain: "example.test" }, { bodyExcerpt: "private" },
      { subject: "private subject", bodyExcerpt: "pri" }, {},
    ]);
    expect(handler).toHaveBeenCalledTimes(4);
    expect(lines(log_file)).toEqual(Object.keys(decision_gates).map((gate, i) => ({
      ts: expect.stringMatching(/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}\.\d{3}Z$/),
      gate, latency_ms: expect.any(Number), decision: i < 4 ? "pass" : i === 4 ? "unavailable" : "invalid",
      p: i < 4 ? { urgent: 0.8 } : {}, outcome: i < 4 ? "run" : "skip",
    })));
    expect(JSON.stringify(logger.mock.calls)).not.toMatch(/private|example\.test/);
    for (const line of lines(log_file)) expect(logger).toHaveBeenCalledWith(JSON.stringify(line));
  });

  it("releases failures before dispatch and deduplicates after a delivery drop", async () => {
    const store = new StateStore(resolve(scratch, "notification-state.json"));
    const fetchMessage = vi.fn().mockRejectedValueOnce(new Error("Graph unavailable")).mockResolvedValue({
      id: "message-1",
      subject: "Test message",
      from: { emailAddress: { address: "sender@example.test" } },
    });
    const graph = { fetchMessage } as unknown as GraphClient;
    const notification = JSON.stringify({
      value: [
        { clientState: "client-state", resourceData: { id: "message-1" } },
      ],
    });
    const options = {
      graph,
      clientState: "client-state",
      pipelineRules: [],
      registry: new ActionRegistry(),
      runtimeConfig: {},
      notifyChannel: "test",
      notifyTarget: "target",
      pipelineWorkspace: scratch,
      notificationStore: store,
    };

    const delivery = vi.spyOn(dispatch, "dispatchResults")
      .mockRejectedValueOnce(new Error("delivery exhausted"));
    try {
      await handleNotification(notification, options);
      expect(store.load().processedNotificationIds).toBeUndefined();

      await handleNotification(notification, options);
      await handleNotification(notification, options);

      expect(fetchMessage).toHaveBeenCalledTimes(2);
      expect(delivery).toHaveBeenCalledOnce();
      expect(store.load().processedNotificationIds).toEqual(["message-1"]);
    } finally {
      delivery.mockRestore();
    }
  });

  it("deduplicates a notification in a fresh state store while its handoff is pending", async () => {
    const statePath = resolve(scratch, "pending-handoff.json");
    const fetchMessage = vi.fn().mockResolvedValue({ id: "pending", subject: "Test message" });
    const options = {
      graph: { fetchMessage } as unknown as GraphClient,
      clientState: "client-state",
      pipelineRules: [],
      registry: new ActionRegistry(),
      runtimeConfig: {},
      notifyChannel: "test",
      notifyTarget: "owner",
      pipelineWorkspace: scratch,
      notificationStore: new StateStore(statePath),
    };
    const notification = JSON.stringify({
      value: [{ clientState: "client-state", resourceData: { id: "pending" } }],
    });
    let finish!: () => void;
    const pending = new Promise<void>((resolve) => { finish = resolve; });
    const delivery = vi.spyOn(dispatch, "dispatchResults")
      .mockReturnValueOnce(pending)
      .mockResolvedValue(undefined);
    const original = handleNotification(notification, options);
    try {
      await vi.waitFor(() => expect(delivery).toHaveBeenCalledOnce());
      await handleNotification(notification, { ...options, notificationStore: new StateStore(statePath) });

      expect(fetchMessage).toHaveBeenCalledOnce();
      expect(delivery).toHaveBeenCalledOnce();
    } finally {
      finish();
      await original;
      delivery.mockRestore();
    }
  });
});

describe("multiple broker accounts", () => {
  it("isolates bearer credentials, routes, notification state and logs", async () => {
    const account = (id: string, legacyTokenPath: boolean) => {
      const store = new StateStore(resolve(scratch, id + ".json"));
      store.save({ subscriptionId: id + "-subscription" });
      const fetchMessage = vi.fn().mockRejectedValue(new Error(id + "-mail-error"));
      const logger = vi.fn();
      const config = {
        tokenPath: "/token",
        tokenBrokerSecret: id + "-secret",
        webhookPath: "/m365/webhook",
        features: [...DEFAULT_M365_FEATURES],
      };
      const context: AccountContext = {
        config,
        accountId: id,
        legacyTokenPath,
        tokenSource: {
          getToken: vi.fn().mockResolvedValue({ accessToken: id + "-token", expiresAt: Date.now() + 60_000 }),
        },
        clientState: id + "-state",
        graph: { fetchMessage } as unknown as GraphClient,
        getPipelineRules: () => [],
        registry: new ActionRegistry(),
        notifyChannel: "test",
        notifyTarget: id,
        pipelineWorkspace: scratch,
        notificationStore: store,
        logger,
        checkSubscription: async () => {},
        stopWatching: () => {},
      };
      return { context, fetchMessage, logger, store };
    };
    const first = account("first", true);
    const second = account("second", false);
    first.context.config.features.push("MailboxSettings.ReadWrite", "Contacts.Read", "Calendars.ReadBasic");
    first.context.config.features.push("Files.Read", "Notes.Create", "Notes.Read", "Notes.ReadWrite");
    second.context.config.features.push("MailboxSettings.Read");
    const delivery = vi.spyOn(dispatch, "dispatchResults")
      .mockRejectedValueOnce(new Error("dropping failed delivery after 4 attempts"));
    first.fetchMessage.mockResolvedValueOnce({ id: "fresh", subject: "Test message" });
    const server = createServiceServer(first.context, [first.context, second.context]);
    await new Promise<void>((done) => server.listen(0, "127.0.0.1", done));
    const port = (server.address() as { port: number }).port;
    try {
      const body = { scopes: ["Mail.Read"] };
      const authorization = "Bearer second-secret";
      for (const input of [{ ...body, account: "first" }, { ...body, sender: "other" },
        { scopes: ["Mail.Read", "Files.ReadWrite"] }]) {
        expect((await callServer(port, { body: input, path: "/token/second", authorization })).status).toBeGreaterThanOrEqual(400);
      }
      expect((await callServer(port, { body, path: "/token/second?account=first", authorization })).status).toBe(400);
      expect(second.context.tokenSource.getToken).not.toHaveBeenCalled();
      expect((await callServer(port, { body, path: "/token/second", authorization: "Bearer first-secret" })).status).toBe(403);
      expect((await callServer(port, { body, path: "/token/unknown", authorization: "Bearer first-secret" })).status).toBe(403);
      expect(JSON.parse((await callServer(port, { body, authorization: "Bearer first-secret" })).body).access_token).toBe("first-token");
      expect(JSON.parse((await callServer(port, { body, path: "/token/second", authorization: "Bearer second-secret" })).body).access_token).toBe("second-token");

      for (const scope of ["MailboxSettings.Read", "MailboxSettings.ReadWrite", "Contacts.Read", "Calendars.ReadBasic",
        "Files.Read", "Notes.Create", "Notes.Read", "Notes.ReadWrite"]) {
        const body = { scopes: [scope] };
        expect((await callServer(port, { body, authorization: "Bearer first-secret" })).status).toBe(200);
        expect(first.context.tokenSource.getToken).toHaveBeenLastCalledWith([scope]);
        expect((await callServer(port, { body, path: "/token/second", authorization: "Bearer second-secret" })).status)
          .toBe(scope === "MailboxSettings.Read" ? 200 : 403);
      }
      const calls = vi.mocked(first.context.tokenSource.getToken).mock.calls.length;
      for (const scope of ["Notes.Read.All", "Notes.ReadWrite.All", "Files.ReadWrite"]) {
        expect((await callServer(port, { body: { scopes: [scope] }, authorization: "Bearer first-secret" })).status).toBe(403);
      }
      expect(first.context.tokenSource.getToken).toHaveBeenCalledTimes(calls);
      expect(second.context.tokenSource.getToken).not.toHaveBeenCalledWith(["MailboxSettings.ReadWrite"]);
      expect(second.context.tokenSource.getToken).not.toHaveBeenCalledWith(["Contacts.Read"]);
      expect(second.context.tokenSource.getToken).not.toHaveBeenCalledWith(["Calendars.ReadBasic"]);

      const item = (subscriptionId: string, clientState: string, id: string) => ({ subscriptionId, clientState, resourceData: { id } });
      first.store.completeNotification("seen");
      const result = await callServer(port, { path: "/m365/webhook", body: { value: [
        item("unknown", "first-state", "ignore"),
        item("first-subscription", "second-state", "crossed"),
        item("second-subscription", "first-state", "crossed"),
        item("first-subscription", "first-state", "seen"),
        item("second-subscription", "second-state", "seen"),
        item("first-subscription", "first-state", "fresh"),
      ] } });
      expect(result.status).toBe(202);
      await vi.waitFor(() => expect(first.logger).toHaveBeenCalledWith(expect.stringContaining("dropping failed delivery")));
      expect(first.fetchMessage.mock.calls).toEqual([["fresh"]]);
      expect(second.fetchMessage.mock.calls).toEqual([["seen"]]);
      expect(first.logger).not.toHaveBeenCalledWith(expect.stringContaining("second-mail-error"));
      expect(second.logger).not.toHaveBeenCalledWith(expect.stringContaining("first-mail-error"));

      const sharedLog = vi.spyOn(console, "log").mockImplementation(() => {});
      try {
        const forgedId = "forged-notification-id";
        const forged = await callServer(port, {
          path: "/m365/webhook", body: { value: [item(forgedId, "first-statz", "forged")] },
        });
        expect(forged.status).toBe(202);
        expect(first.fetchMessage).toHaveBeenCalledOnce();
        expect(second.fetchMessage).toHaveBeenCalledOnce();
        expect(sharedLog).toHaveBeenCalledOnce();
        expect(sharedLog.mock.calls[0]?.[0]).not.toContain(forgedId);
        expect(sharedLog.mock.calls[0]?.[0]).not.toContain("first-statz");

        const mixed = await callServer(port, {
          path: "/m365/webhook", body: { value: [
            item(forgedId, "invalid", "ignore"),
            item("first-subscription", "first-state", "independent"),
          ] },
        });
        expect(mixed.status).toBe(202);
        await vi.waitFor(() => expect(first.fetchMessage).toHaveBeenCalledWith("independent"));
      } finally {
        sharedLog.mockRestore();
      }

      first.store.update({ subscriptionId: "duplicated" });
      second.store.update({ subscriptionId: "duplicated" });
      const duplicate = await callServer(port, {
        path: "/m365/webhook", body: { value: [item("duplicated", "first-state", "duplicate")] },
      });
      expect(duplicate.status).toBe(202);
      expect(first.fetchMessage).toHaveBeenCalledTimes(2);
      expect(second.fetchMessage).toHaveBeenCalledOnce();

      second.store.update({ subscriptionId: "new-subscription" });
      const retried = await callServer(port, {
        path: "/m365/webhook", body: { value: [item("new-subscription", "second-state", "retried")] },
      });
      expect(retried.status).toBe(202);
      await vi.waitFor(() => expect(second.fetchMessage).toHaveBeenCalledWith("retried"));
    } finally {
      delivery.mockRestore();
      await new Promise<void>((done) => server.close(() => done()));
    }
  });
});

describe("account rule routes", () => {
  const rules = (agent: string, session: string) => ({
    mail_rules: [{ id: "summary", actions: [{ name: "prompt_email", params: { agent, session } }] }],
  });

  it("allows agent and session routes inside the same account", () => {
    const config = rules("reader", "agent:reader:mail");
    expect(validateAgentRoutes(config, ["reader"])).toBe(config);
  });

  it("refuses prompt actions, session overrides and decisions outside the account", () => {
    expect(() => validateAgentRoutes(rules("main", "agent:main:mail"), ["reader"])).toThrow(/allowlist/);
    expect(() => validateAgentRoutes(rules("reader", "agent:main:mail"), ["reader"])).toThrow(/allowlist/);
    expect(() => validateAgentRoutes({ decisions: { agent: "main" } }, ["reader"])).toThrow(/allowlist/);
    expect(() => validateAgentRoutes({ decision_gates: { test: { agent: "main" } } }, ["reader"])).toThrow(/allowlist/);
  });
});

it("keeps private webhook state out of errors and never reuses predictable temp files", () => {
  mkdirSync(scratch, { recursive: true });
  const file = resolve(scratch, "credentials.json");
  const store = new StateStore(file);
  writeFileSync(file, "private-token");
  expect(() => store.load()).toThrow(/^Could not read Microsoft 365 webhook state. Check file contents and permissions\.$/);
  const occupied = file + "." + process.pid + ".tmp";
  writeFileSync(occupied, "existing");
  store.save({ refreshToken: "private-token" });
  expect(readFileSync(occupied, "utf8")).toBe("existing");
  if (process.platform !== "win32") expect(statSync(file).mode & 0o777).toBe(0o600);
});
