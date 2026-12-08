import { execFile } from "node:child_process";
import {
  dispatchResults as dispatchActionResults,
  type ActionResult,
} from "carapace-mail-runtime";
import { log } from "./config.js";

const RETRY_DELAYS_MS = [0, 15_000, 50_000, 115_000];

function isAgentGatewayConnectionRefused(stdout: string): boolean {
  try {
    const failure = JSON.parse(stdout);
    return failure?.ok === false && failure.runId === undefined
      && failure.error?.type === "cli_error" && typeof failure.error.message === "string"
      && /^Gateway not reachable at wss?:\/\/\S+ \(ECONNREFUSED\)\.(?:\r?\n|$)/.test(failure.error.message);
  } catch {
    return false;
  }
}

async function dispatchCommand(
  args: string[],
  timeout: number,
  description: string,
  logger: typeof log,
  retryAgentOnlyBeforeAcceptance = false,
): Promise<void> {
  for (const [index, delay] of RETRY_DELAYS_MS.entries()) {
    if (delay) await new Promise<void>((resolve) => setTimeout(resolve, delay));
    const outcome = await new Promise<"delivered" | "retry" | "drop">((resolve) => {
      execFile("openclaw", args, { timeout, maxBuffer: 256 * 1024, windowsHide: true },
        (error, stdout, stderr) => {
          if (!error) {
            resolve("delivered");
            return;
          }
          const detail = stderr.trim().slice(0, 200) || error.message;
          const timedOut = error.killed ? ` (timed out after ${timeout / 1000}s)` : "";
          logger(`${description} failed${timedOut}, attempt ${index + 1}/${RETRY_DELAYS_MS.length}: ${detail}`);
          // The CLI can lose its connection while the Gateway continues an accepted run.
          const connectionRefused = error.code === 1 && !error.killed && !error.signal
            && isAgentGatewayConnectionRefused(stdout)
            && !stderr.includes("(accepted run ");
          resolve(!retryAgentOnlyBeforeAcceptance || connectionRefused ? "retry" : "drop");
        },
      );
    });
    if (outcome === "delivered") return;
    if (outcome === "drop") {
      throw new Error(`dropping failed ${description} without retry: Gateway acceptance could not be ruled out`);
    }
  }
  throw new Error(`dropping failed ${description} after ${RETRY_DELAYS_MS.length} attempts`);
}

export async function deliver(message: string, channel: string, target: string, logger = log): Promise<void> {
  await dispatchCommand(
    ["message", "send", "--channel", channel, "--target", target, "--message", message],
    30_000,
    "delivery",
    logger,
  );
  logger(`delivered: ${message}`);
}

/**
 * Hand an email to an agent and deliver its reply.
 *
 * `reply` names where the reply goes. Without it, OpenClaw delivers to the
 * session's own route, which only exists for agents bound to a channel (such
 * as the default agent); a dedicated agent with no bindings fails with
 * "Channel is required when multiple channels are configured".
 */
export async function handoffToAgent(
  agent: string,
  message: string,
  sessionKey?: string,
  reply?: { channel: string; target: string },
  logger = log,
): Promise<void> {
  await dispatchCommand(
    [
      "agent",
      "--agent",
      agent,
      "--json",
      "--deliver",
      "--timeout",
      "120",
      ...(sessionKey ? ["--session-key", sessionKey] : []),
      ...(reply ? ["--reply-channel", reply.channel, "--reply-to", reply.target] : []),
      "--message",
      message,
    ],
    150_000,
    "agent handoff",
    logger,
    true,
  );
  logger(`handoff delivered to agent ${agent}`);
}

export async function dispatchResults(
  results: ActionResult[],
  config: { channel: string; target: string; logger?: typeof log; allowedAgents: readonly string[] | undefined },
): Promise<void> {
  const logger = config.logger ?? log;
  const permitted = results.filter((result) => {
    if (result.kind !== "agent_handoff" || config.allowedAgents === undefined) return true;
    const agent = result.payload.agent ?? "main";
    const session = result.payload.session;
    if (typeof agent === "string" && config.allowedAgents.includes(agent)
        && (session === undefined || (typeof session === "string" && session.startsWith(`agent:${agent}:`)))) return true;
    logger("refused agent handoff outside the account allowlist");
    return false;
  });
  const deliveries: Promise<void>[] = [];
  dispatchActionResults(permitted, {
    logger,
    handlers: {
      message: (payload) => deliveries.push(deliver(
        payload.message as string,
        config.channel,
        config.target,
        logger,
      )),
      agent_handoff: (payload) => deliveries.push(handoffToAgent(
        (payload.agent as string) ?? "main",
        payload.message as string,
        payload.session as string | undefined,
        { channel: config.channel, target: config.target },
        logger,
      )),
    },
  });
  const outcomes = await Promise.allSettled(deliveries);
  const failed = outcomes.find((outcome) => outcome.status === "rejected");
  if (failed) throw failed.reason;
}
