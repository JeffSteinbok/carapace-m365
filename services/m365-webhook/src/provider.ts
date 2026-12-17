import { mkdirSync, writeFileSync } from "node:fs";
import { basename, extname, join } from "node:path";
import type {
  AttachmentMeta,
  MailEnvelope,
  MailProviderClient,
} from "carapace-mail-runtime";
import { GraphClient } from "./graph.js";

function contentTypeAllowed(contentType: string, allowedTypes: string[]): boolean {
  return allowedTypes.some((allowed) =>
    allowed.endsWith("/*")
      ? contentType.startsWith(allowed.slice(0, -1))
      : contentType === allowed,
  );
}

function saveUnique(outputDir: string, filename: string, contents: string | Buffer): string {
  const extension = extname(filename);
  const stem = basename(filename, extension);
  let candidate = filename;
  for (let suffix = 2; ; suffix++) {
    try {
      writeFileSync(join(outputDir, candidate), contents, { flag: "wx", mode: 0o600 });
      return candidate;
    } catch (error) {
      if ((error as NodeJS.ErrnoException).code !== "EEXIST") throw error;
      candidate = `${stem}-${suffix}${extension}`;
      if (Buffer.byteLength(candidate) > 255) {
        const fallback = `attachment-${suffix}`;
        candidate = Buffer.byteLength(fallback + extension) <= 255
          ? fallback + extension
          : fallback + ".bin";
      }
    }
  }
}

export class OutlookProviderClient implements MailProviderClient {
  constructor(
    private readonly graph: GraphClient,
    private readonly logger: (message: string) => void,
  ) {}

  async fetchBody(envelope: MailEnvelope): Promise<MailEnvelope> {
    if (envelope.body_text != null || envelope.body_html != null) return envelope;
    this.logger(`fetchBody: re-fetching message ${envelope.message_id}`);
    const message = await this.graph.fetchMessage(envelope.message_id);
    const bodyHtml =
      message.body?.contentType?.toLowerCase() === "html"
        ? (message.body.content ?? null)
        : null;
    const bodyText =
      message.body?.contentType?.toLowerCase() === "text"
        ? (message.body.content ?? null)
        : (message.bodyPreview ?? null);
    return {
      ...envelope,
      body_text: bodyText,
      body_html: bodyHtml,
      raw: {
        ...(envelope.raw ?? {}),
        ...(message as unknown as Record<string, unknown>),
      },
    };
  }

  // Graph's hasAttachments is false when a message only has inline
  // attachments (e.g. USPS digest scans), so it can't gate these lookups.
  async listAttachments(envelope: MailEnvelope): Promise<AttachmentMeta[]> {
    const attachments = await this.graph.fetchAttachments(envelope.message_id);
    return attachments.map((attachment) => ({
      name: attachment.name ?? "attachment",
      content_type: attachment.contentType ?? "application/octet-stream",
      is_inline: attachment.isInline ?? false,
      content_id: attachment.contentId ?? null,
    }));
  }

  async downloadAttachments(
    envelope: MailEnvelope,
    outputDir: string,
    options?: {
      content_types?: string[] | null;
      inline_only?: boolean | null;
      include_body_html?: boolean;
    },
  ): Promise<string[]> {
    mkdirSync(outputDir, { recursive: true, mode: 0o700 });
    const saved: string[] = [];
    if (options?.include_body_html) {
      const html = envelope.body_html
        ?? ((envelope.raw as Record<string, unknown> | undefined)?.body as
          | { content?: string }
          | undefined)?.content;
      if (html) {
        saved.push(saveUnique(outputDir, "body.html", html));
      }
    }
    const attachments = await this.graph.fetchAttachments(envelope.message_id);
    let remaining = 50 * 1024 * 1024;
    let count = 0;
    for (const attachment of attachments) {
      if (!attachment.contentBytes) continue;
      const inline = attachment.isInline ?? false;
      if (options?.inline_only === true && !inline) continue;
      if (options?.inline_only === false && inline) continue;
      const contentType = attachment.contentType ?? "application/octet-stream";
      if (options?.content_types
        && !contentTypeAllowed(contentType, options.content_types)) continue;
      if (++count > 20) throw new Error("Webhook attachment count limit exceeded");
      const size = Buffer.byteLength(attachment.contentBytes, "base64");
      if (size > Math.min(remaining, 25 * 1024 * 1024)) throw new Error("Webhook attachment size limit exceeded");
      remaining -= size;
      const name = basename(attachment.name ?? `attachment-${attachment.id}.bin`);
      const filename = !name || name === "." || name === ".." ? "attachment.bin" : name;
      saved.push(saveUnique(outputDir, filename, Buffer.from(attachment.contentBytes, "base64")));
    }
    return saved;
  }
}
