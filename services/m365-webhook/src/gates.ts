import { appendFileSync, mkdirSync } from "node:fs";
import { homedir } from "node:os";
import { dirname } from "node:path";
import {
  buildGateRequest, commandEvaluator, judge,
  type DecisionGateConfig, type DecisionsConfig, type MailEnvelope, type MailProviderClient,
} from "carapace-mail-runtime";

const fields = ["senderDomain", "from", "subject", "receivedAt", "hasAttachments", "authentication", "bodyExcerpt"];
type Gate = DecisionGateConfig & { fields?: string[] };

// The pinned runtime's runGate logs the envelope and transport errors. Use its
// request builder and judge separately so neither log sink sees those values.
export async function gatePasses(
  name: string, envelope: MailEnvelope, provider: MailProviderClient,
  config: Record<string, unknown>, logger: (message: string) => void,
): Promise<boolean> {
  const gate = (config.decision_gates as Record<string, Gate> | undefined)?.[name];
  const cfg = (config.decisions ?? {}) as DecisionsConfig;
  const start = performance.now();
  function record(decision: string, p: Record<string, number>, pass: boolean) {
    const line = JSON.stringify({
      ts: new Date().toISOString(),
      gate: name, decision, p, latency_ms: Math.round(performance.now() - start),
      outcome: pass ? "run" : "skip",
    });
    logger(line);
    if (cfg.log_file) {
      try {
        const path = cfg.log_file.replace(/^~(?=\/)/, homedir());
        mkdirSync(dirname(path), { recursive: true });
        appendFileSync(path, line + "\n", { mode: 0o600 });
      } catch {
        // A failed audit write must not change the verdict.
      }
    }
    return pass;
  }

  if (!gate?.questions || !Object.keys(gate.questions).length) return record("invalid", {}, false);
  const defaults = (gate.body_chars ?? 0) > 0 ? ["subject", "bodyExcerpt"] : ["subject"];
  const selected = gate.fields === undefined ? defaults : gate.fields;
  if (!Array.isArray(selected) || selected.some(key => !fields.includes(key))) return record("invalid", {}, false);
  const body_chars = selected.includes("bodyExcerpt") ? gate.body_chars ?? 1500 : 0;
  if (body_chars > 0 && !envelope.body_html && !envelope.body_text) {
    try {
      envelope = await provider.fetchBody(envelope);
    } catch {
      // As in the runtime, decide with the remaining fields.
    }
  }
  let verdict;
  try {
    const req = buildGateRequest(name, { ...gate, body_chars }, envelope, cfg);
    const email = req.request.state.email as Record<string, unknown>;
    email.senderDomain = /^[^@\s]+@([a-z0-9.-]+)$/i.exec(envelope.sender_email)?.[1]?.toLowerCase() ?? "";
    req.request.state.email = Object.fromEntries(
      selected.filter(key => Object.hasOwn(email, key)).map(key => [key, email[key]]),
    );
    verdict = judge(gate, await commandEvaluator(cfg)(req));
  } catch {
    verdict = judge(gate, { status: "unavailable", reason: "evaluation failed" });
  }
  return record(verdict.decision, verdict.p, verdict.pass);
}
