import { afterEach, describe, expect, it } from "vitest";
import { existsSync, readFileSync, rmSync } from "node:fs";
import { join, resolve } from "node:path";
import type { MailEnvelope } from "carapace-mail-runtime";
import type { GraphClient } from "../src/graph.js";
import { OutlookProviderClient } from "../src/provider.js";

const scratch = resolve("services", "m365-webhook", ".test-provider");

afterEach(() => {
  rmSync(scratch, { recursive: true, force: true });
});

const envelope: MailEnvelope = {
  message_id: "msg-1",
  provider: "outlook",
  account_id: "m365",
  mailbox_id: "inbox",
  sender_name: "USPS",
  sender_email: "USPSInformeddelivery@email.informeddelivery.usps.com",
  subject: "Your Daily Digest",
  body_html: '<img src="cid:scan-1">',
  // Graph reports false when the only attachments are inline.
  has_attachments: false,
};

const graph = {
  fetchAttachments: async () => [
    {
      id: "a1",
      name: "scan-1.jpg",
      contentType: "image/jpeg",
      isInline: true,
      contentId: "scan-1",
      contentBytes: Buffer.from("jpeg").toString("base64"),
    },
  ],
} as unknown as GraphClient;

describe("OutlookProviderClient", () => {
  it("downloads inline attachments when Graph reports hasAttachments=false", async () => {
    const provider = new OutlookProviderClient(graph, () => {});
    const saved = await provider.downloadAttachments(envelope, scratch, {
      content_types: ["image/*"],
      include_body_html: true,
    });
    expect(saved).toEqual(["body.html", "scan-1.jpg"]);
    expect(existsSync(join(scratch, "scan-1.jpg"))).toBe(true);
  });

  it("keeps the body and attachments when Graph repeats a filename", async () => {
    const attachments = ["scan.jpg", "scan.jpg", "body.html"].map((name, id) => ({
      id: String(id),
      name,
      contentBytes: Buffer.from(String(id)).toString("base64"),
    }));
    const client = { fetchAttachments: async () => attachments } as unknown as GraphClient;
    const provider = new OutlookProviderClient(client, () => {});
    const saved = await provider.downloadAttachments(envelope, scratch, { include_body_html: true });
    expect(saved).toEqual(["body.html", "scan.jpg", "scan-2.jpg", "body-2.html"]);
    expect(saved.map((name) => readFileSync(join(scratch, name), "utf8"))).toEqual([
      envelope.body_html, "0", "1", "2",
    ]);
  });

  it("saves duplicates of a 255-byte filename and continues downloading", async () => {
    const filename = `${"x".repeat(251)}.jpg`;
    const attachments = [filename, filename, "next.jpg"].map((name, id) => ({
      id: String(id),
      name,
      contentBytes: Buffer.from(String(id)).toString("base64"),
    }));
    const client = { fetchAttachments: async () => attachments } as unknown as GraphClient;
    const provider = new OutlookProviderClient(client, () => {});
    const saved = await provider.downloadAttachments(envelope, scratch);
    expect(saved).toEqual([filename, "attachment-2.jpg", "next.jpg"]);
    expect(saved.map((name) => readFileSync(join(scratch, name), "utf8"))).toEqual(["0", "1", "2"]);
  });

  it("lists inline attachments when Graph reports hasAttachments=false", async () => {
    const provider = new OutlookProviderClient(graph, () => {});
    const listed = await provider.listAttachments(envelope);
    expect(listed).toEqual([
      { name: "scan-1.jpg", content_type: "image/jpeg", is_inline: true, content_id: "scan-1" },
    ]);
  });
});

