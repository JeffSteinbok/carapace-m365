import { afterEach, describe, expect, it, vi } from "vitest";

const execFile = vi.hoisted(() => vi.fn());
const refused = "Gateway not reachable at ws://127.0.0.1:18789 (ECONNREFUSED).";
const refusedOutput = JSON.stringify({ ok: false, error: { type: "cli_error", message: refused } });

vi.mock("node:child_process", () => ({ execFile }));

import { deliver, dispatchResults, handoffToAgent } from "../src/dispatch.js";

afterEach(() => {
  execFile.mockReset();
  vi.useRealTimers();
});

describe("m365 webhook command dispatch", () => {
  it("starts message delivery without blocking the event loop", () => {
    deliver("hello", "discord", "target");

    expect(execFile).toHaveBeenCalledOnce();
    expect(execFile.mock.calls[0]?.[0]).toBe("openclaw");
    expect(execFile.mock.calls[0]?.[1]).toEqual([
      "message",
      "send",
      "--channel",
      "discord",
      "--target",
      "target",
      "--message",
      "hello",
    ]);
    expect(execFile.mock.calls[0]?.[2]).toMatchObject({ timeout: 30_000 });
    expect(execFile.mock.calls[0]?.[3]).toBeTypeOf("function");
  });

  it("delivers after a 60-second Gateway outage without redoing successful deliveries", async () => {
    vi.useFakeTimers();
    const logger = vi.fn();
    const outageStarted = Date.now();
    execFile.mockImplementation((_command, args, _options, callback) => {
      const unavailable = args.at(-1) === "retry me" && Date.now() - outageStarted < 60_000;
      callback(unavailable ? new Error("gateway unavailable") : null, "", "");
    });

    const delivery = dispatchResults([
      { kind: "message", payload: { message: "retry me" } },
      { kind: "message", payload: { message: "send once" } },
    ], { channel: "test", target: "owner", allowedAgents: undefined, logger });

    await vi.advanceTimersByTimeAsync(64_999);
    expect(execFile).toHaveBeenCalledTimes(3);
    await vi.advanceTimersByTimeAsync(1);
    await delivery;

    expect(execFile.mock.calls.map(([, args]) => args.at(-1))).toEqual([
      "retry me", "send once", "retry me", "retry me",
    ]);
    expect(logger).toHaveBeenCalledWith("delivery failed, attempt 1/4");
    expect(JSON.stringify(logger.mock.calls)).not.toMatch(/gateway unavailable|retry me|send once/);
  });

  it("reports all failures and stops after the fourth handoff attempt", async () => {
    vi.useFakeTimers();
    const logger = vi.fn();
    execFile.mockImplementation((_command, _args, _options, callback) => {
      callback(Object.assign(new Error("connection refused"), { code: 1 }), refusedOutput, refused);
    });

    const delivery = handoffToAgent("main", "review this", undefined, undefined, logger);
    const failure = expect(delivery).rejects.toThrow("dropping failed agent handoff after 4 attempts");
    await vi.advanceTimersByTimeAsync(179_999);
    expect(execFile).toHaveBeenCalledTimes(3);
    await vi.advanceTimersByTimeAsync(1);
    await failure;

    expect(execFile).toHaveBeenCalledTimes(4);
    expect(logger.mock.calls.flat()).toEqual([1, 2, 3, 4].map(
      (attempt) => `agent handoff failed, attempt ${attempt}/4`,
    ));
  });

  it.each([
    ["a disconnected accepted run", { code: 1 }, "", "Gateway agent call connection closed (accepted run test-run)."],
    ["a refusal with a prior accepted run", { code: 1 }, JSON.stringify({
      ...JSON.parse(refusedOutput), runId: "test-run",
    }), refused],
    ["a buffer overflow", { code: "ERR_CHILD_PROCESS_STDIO_MAXBUFFER" }, refusedOutput, refused],
  ])("does not start another agent run after %s", async (_label, errorFields, stdout, stderr) => {
    vi.useFakeTimers();
    const logger = vi.fn();
    execFile.mockImplementation((_command, _args, _options, callback) => {
      callback(Object.assign(new Error("CLI failed"), errorFields), stdout, stderr);
    });

    await expect(handoffToAgent("main", "review this", undefined, undefined, logger))
      .rejects.toThrow("without retry: Gateway acceptance could not be ruled out");
    await vi.runAllTimersAsync();
    expect(execFile).toHaveBeenCalledOnce();
    expect(logger).toHaveBeenCalledWith(expect.stringContaining("agent handoff failed"));
  });

  it("keeps agent handoff bounded without waiting synchronously", () => {
    handoffToAgent("main", "review this", "mail:1");

    expect(execFile).toHaveBeenCalledOnce();
    expect(execFile.mock.calls[0]?.[1]).toContain("--session-key");
    expect(execFile.mock.calls[0]?.[2]).toMatchObject({ timeout: 150_000 });
    expect(execFile.mock.calls[0]?.[3]).toBeTypeOf("function");
  });

  it("delivers a handoff reply to the owner's channel when one is given", () => {
    handoffToAgent("mail-reader", "summarize", "agent:mail-reader:imessage:direct:owner", {
      channel: "imessage",
      target: "owner@example.com",
    });

    const args = execFile.mock.calls[0]?.[1] as string[];
    expect(args.slice(args.indexOf("--reply-channel"), args.indexOf("--reply-channel") + 4)).toEqual([
      "--reply-channel",
      "imessage",
      "--reply-to",
      "owner@example.com",
    ]);
    expect(args.at(-2)).toBe("--message");
  });

  it("leaves the route to the session when no reply target is given", () => {
    handoffToAgent("main", "review this");

    expect(execFile.mock.calls[0]?.[1]).not.toContain("--reply-channel");
  });

  it("routes rule handoffs to the configured notify channel", () => {
    dispatchResults(
      [{ kind: "agent_handoff", payload: { agent: "mail-reader", message: "summarize" } }],
      { channel: "imessage", target: "owner@example.com", allowedAgents: undefined },
    );

    const args = execFile.mock.calls[0]?.[1] as string[];
    expect(args).toContain("mail-reader");
    expect(args).toContain("--reply-to");
    expect(args).toContain("owner@example.com");
  });
  it("refuses cross-account agents and session overrides at dispatch", () => {
    const logger = vi.fn();
    dispatchResults([
      { kind: "agent_handoff", payload: { agent: "main", message: "wrong agent" } },
      { kind: "agent_handoff", payload: { agent: "reader", session: "agent:main:mail", message: "wrong session" } },
      { kind: "agent_handoff", payload: { agent: "reader", session: "agent:reader:mail", message: "allowed" } },
    ], { channel: "imessage", target: "recipient", allowedAgents: ["reader"], logger });
    expect(execFile).toHaveBeenCalledOnce();
    expect(execFile.mock.calls[0]?.[1]).toContain("allowed");
    expect(logger.mock.calls.filter(([message]) => message.includes("outside the account allowlist"))).toHaveLength(2);
  });
});
