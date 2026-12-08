import { afterEach, describe, expect, it, vi } from "vitest";

const execFile = vi.hoisted(() => vi.fn());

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

  it("retries a failed message after backoff without redoing successful deliveries", async () => {
    vi.useFakeTimers();
    const logger = vi.fn();
    execFile.mockImplementationOnce((_command, _args, _options, callback) => {
      callback(new Error("gateway unavailable"), "", "");
    }).mockImplementation((_command, _args, _options, callback) => {
      callback(null, "", "");
    });

    const delivery = dispatchResults([
      { kind: "message", payload: { message: "retry me" } },
      { kind: "message", payload: { message: "send once" } },
    ], { channel: "test", target: "owner", allowedAgents: undefined, logger });

    await vi.advanceTimersByTimeAsync(4_999);
    expect(execFile).toHaveBeenCalledTimes(2);
    await vi.advanceTimersByTimeAsync(1);
    await delivery;

    expect(execFile.mock.calls.map(([, args]) => args.at(-1))).toEqual([
      "retry me", "send once", "retry me",
    ]);
    expect(logger).toHaveBeenCalledWith("delivery failed, attempt 1/3: gateway unavailable");
  });

  it("reports all failures and stops after the third handoff attempt", async () => {
    vi.useFakeTimers();
    const logger = vi.fn();
    execFile.mockImplementation((_command, _args, _options, callback) => {
      callback(Object.assign(new Error("terminated"), { killed: true }), "", "gateway timeout");
    });

    const delivery = handoffToAgent("main", "review this", undefined, undefined, logger);
    const failure = expect(delivery).rejects.toThrow("agent handoff failed after 3 attempts");
    await vi.advanceTimersByTimeAsync(19_999);
    expect(execFile).toHaveBeenCalledTimes(2);
    await vi.advanceTimersByTimeAsync(1);
    await failure;

    expect(execFile).toHaveBeenCalledTimes(3);
    expect(logger.mock.calls.flat()).toEqual([1, 2, 3].map(
      (attempt) => `agent handoff failed (timed out after 150s), attempt ${attempt}/3: gateway timeout`,
    ));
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
