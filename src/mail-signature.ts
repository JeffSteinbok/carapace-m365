import { Type, type Static } from "@sinclair/typebox";
import { Value } from "@sinclair/typebox/value";
import { readMailSignature, type TransferContext } from "./local-file.js";

const nonempty = Type.String({ minLength: 1 });
export const mailSignatureSchema = Type.Union([
  Type.Object({ text: nonempty }, { additionalProperties: false }),
  Type.Object({ html: nonempty }, { additionalProperties: false }),
  Type.Object({
    file: nonempty,
    contentType: Type.Optional(Type.Union([Type.Literal("text"), Type.Literal("html")])),
  }, { additionalProperties: false }),
], { description: "Account signature as text, HTML or a private file. Use JSON in the CLI environment." });

export type MailSignature = Static<typeof mailSignatureSchema>;
export interface SignatureOptions {
  signature?: string;
  omit_signature?: boolean;
}

async function accountSignature(value: unknown, context?: TransferContext) {
  // The SDK CLI supplies object-valued environment settings as JSON strings.
  if (typeof value === "string") {
    try {
      value = JSON.parse(value);
    } catch {
      throw new Error("Invalid mailSignature configuration");
    }
  }
  if (!Value.Check(mailSignatureSchema, value)) throw new Error("Invalid mailSignature configuration");
  if ("file" in value) return { content: await readMailSignature(value.file, context), html: value.contentType === "html" };
  return "html" in value ? { content: value.html, html: true } : { content: value.text, html: false };
}

export function textToHtml(text: string): string {
  return text.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/\r\n?|\n/g, "<br>");
}

// Graph's immediate reply actions take a text comment. Preserve line breaks
// and common entities from the owner's HTML fragment for that representation.
const entities: Record<string, string> = { amp: "&", lt: "<", gt: ">", quot: '"', apos: "'", nbsp: " " };
function visibleText(html: string): string {
  return html.replace(/<[^<>]*>/g, tag => /^<\/?(?:br|p|div|li|tr|h[1-6])\b/i.test(tag) ? "\n" : "")
    .replace(/\n+/g, "\n")
    .replace(/&(amp|lt|gt|quot|apos|nbsp|#\d+|#x[\da-f]+);/gi, (_, entity: string) => {
      if (!entity.startsWith("#")) return entities[entity.toLowerCase()];
      const code = Number(entity.slice(1).replace(/^x/i, "0x"));
      return code <= 0x10ffff ? String.fromCodePoint(code) : "�";
    }).trim();
}

// Match a complete trailing block in the authored part only. A name in the
// middle of a sentence or in Graph's quoted history is not a signature.
function alreadySigned(body: string, signature: string) {
  const text = body.trimEnd().replace(/\r\n?/g, "\n");
  const suffix = signature.trim().replace(/\r\n?/g, "\n");
  return suffix.length > 0 && (text === suffix || text.endsWith("\n" + suffix));
}

export async function composeMailBody(
  config: { mailSignature?: MailSignature; transferContext?: TransferContext },
  params: SignatureOptions & { body?: string },
  format: "text" | "html" | "comment" = "text",
) {
  const body = params.body ?? "";
  const html = format === "html";
  const original = { contentType: html ? "HTML" : "Text", content: body };
  if (params.omit_signature === true) return original;
  if (params.signature !== undefined && typeof params.signature !== "string") throw new Error("signature must be a string");
  if (params.signature === undefined && config.mailSignature === undefined) return original;
  const signature = params.signature !== undefined
    ? { content: params.signature, html }
    : await accountSignature(config.mailSignature, config.transferContext);
  if (!signature.content.trim()) return original;

  const plain = signature.html ? visibleText(signature.content) : signature.content;
  if (format === "comment" && !plain) throw new Error("Use a signature with readable text for immediate replies");
  const sameFragment = html && signature.html && signature.content.trimStart().startsWith("<") &&
    body.trimEnd().endsWith(signature.content.trim());
  if (sameFragment || alreadySigned(html ? visibleText(body) : body, plain)) return original;
  if (format === "comment" || (!html && !signature.html)) {
    return { contentType: "Text", content: body ? body + "\n\n" + plain : plain };
  }
  const prefix = html ? body : textToHtml(body);
  const suffix = signature.html ? signature.content : textToHtml(signature.content);
  return { contentType: "HTML", content: prefix ? prefix + "<br><br>" + suffix : suffix };
}
