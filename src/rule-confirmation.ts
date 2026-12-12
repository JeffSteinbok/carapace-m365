import { createHash, createPublicKey, randomUUID, verify } from "node:crypto";
import { Type, type Static } from "@sinclair/typebox";

export const confirmation = Type.Optional(Type.Object({
  nonce: Type.String({ maxLength: 36 }),
  signature: Type.String({ pattern: "^[A-Za-z0-9+/]{86}==$" }),
}, { additionalProperties: false, description: "Single-use owner signature over the exact approval JSON." }));

// The tool caller can copy a confirmation string from a preview. Require a
// signature from outside the agent instead. Only hashes stay in process memory.
const pending = new Map<string, { digest: string; expires: number }>();

function canonical(value: unknown): unknown {
  if (Array.isArray(value)) return value.map(canonical);
  if (value && typeof value === "object") {
    return Object.fromEntries(Object.entries(value).sort(([a], [b]) => a < b ? -1 : a > b ? 1 : 0)
      .map(([k, v]) => [k, canonical(v)]));
  }
  return value;
}

export function requireOwnerApproval(
  publicKey: string | undefined,
  accountKey: string,
  effect: Record<string, unknown>,
  approval: Static<typeof confirmation> | undefined,
) {
  if (!publicKey) throw new Error("Risky Inbox rule operations require a configured owner approval key");
  const now = Date.now();
  for (const [nonce, entry] of pending) if (entry.expires <= now) pending.delete(nonce);
  const nonce = approval?.nonce ?? randomUUID();
  const previous = pending.get(nonce);
  const expires = previous?.expires ?? now + 300_000;
  const payload = JSON.stringify(canonical({
    purpose: "carapace-m365 Inbox rule approval v1", nonce, expires, effect,
  }));
  const digest = createHash("sha256").update(accountKey).update(payload).digest("hex");
  if (!approval) {
    if (pending.size >= 128) throw new Error("Too many pending Inbox rule approvals");
    pending.set(nonce, { digest, expires });
    return { error: "Owner signature required. Review and sign the exact approval JSON.", approvalJson: payload };
  }
  if (previous?.digest !== digest) throw new Error("Expired, used or mismatched Inbox rule approval");
  const key = createPublicKey({ key: Buffer.from(publicKey, "base64"), format: "der", type: "spki" });
  if (key.asymmetricKeyType !== "ed25519" ||
      !verify(null, Buffer.from(payload), key, Buffer.from(approval.signature, "base64"))) {
    throw new Error("Invalid Inbox rule approval signature");
  }
  pending.delete(nonce);
}
