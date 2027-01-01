import { createHash } from "node:crypto";
import { Type } from "@sinclair/typebox";
import { Value } from "@sinclair/typebox/value";
import { parse, type DefaultTreeAdapterTypes } from "parse5";
import { graphId } from "@carapace/m365-graph-auth";
import { GRAPH_BASE } from "./graph-url.js";
import {
  graphGet, graphPatch, httpRequest, mailAccepted, readCollection, tokenManagerKey, type OutlookCalendarConfig,
} from "./handlers.js";
import { textToHtml } from "./mail-signature.js";
import { id, optionalTool } from "./optional-tool.js";

const address = Type.Object({ emailAddress: Type.Object({
  address: Type.String({ pattern: "^[^\\s@,;<>]+@[^\\s@,;<>]+$", maxLength: 320 }),
}) });
const recipients = Type.Array(address, { maxItems: 500 });
const draftSchema = Type.Object({
  id, isDraft: Type.Literal(true), changeKey: id,
  "@odata.etag": Type.String({ pattern: '^(?:W/)?"[A-Za-z0-9+/=_-]{1,2048}"$' }),
  subject: Type.String(), body: Type.Object({ content: Type.String(), contentType: Type.String({ pattern: "^([Hh][Tt][Mm][Ll]|[Tt][Ee][Xx][Tt])$" }) }),
  toRecipients: recipients, ccRecipients: recipients, bccRecipients: recipients, hasAttachments: Type.Boolean(),
  from: Type.Optional(Type.Union([address, Type.Null()])), sender: Type.Optional(Type.Union([address, Type.Null()])),
  replyTo: Type.Optional(recipients),
});
const attachmentSchema = Type.Object({
  id, name: Type.String(), size: Type.Integer({ minimum: 0 }), isInline: Type.Boolean(),
});

async function readDraft(token: string, path: string, draftId: string, config: OutlookCalendarConfig) {
  // hasAttachments excludes inline files. Always read the collection, even
  // when the flag is false, and never follow a partial list with a write.
  const { rows, truncated } = await readCollection(token,
    path + "/attachments?$select=id,name,size,isInline", "draft attachments", { limit: 1000, maxResponseBytes: 1024 * 1024 });
  if (truncated) throw new Error("Incomplete attachment list. Review the draft in Outlook.");
  const attachments = rows.map(row => {
    if (!Value.Check(attachmentSchema, row)) throw new Error("Invalid draft attachment metadata");
    return { id: row.id, name: row.name, size: row.size, inline: row.isInline };
  });
  const fields = "id,isDraft,changeKey,subject,body,toRecipients,ccRecipients,bccRecipients,hasAttachments,from,sender,replyTo";
  const draft = await graphGet(token, path + "?$select=" + fields);
  if (!Value.Check(draftSchema, draft) || draft.id !== draftId) {
    throw new Error("Missing, incomplete or no longer a draft. Check Outlook and review again.");
  }
  const view = {
    draft_id: draft.id, revision: draft.changeKey, subject: draft.subject,
    body: draft.body.content, content_type: draft.body.contentType,
    from: draft.from?.emailAddress.address, sender: draft.sender?.emailAddress.address,
    reply_to: draft.replyTo?.map(r => r.emailAddress.address),
    to: draft.toRecipients.map(r => r.emailAddress.address),
    cc: draft.ccRecipients.map(r => r.emailAddress.address),
    bcc: draft.bccRecipients.map(r => r.emailAddress.address),
    has_attachments: draft.hasAttachments, attachments,
  };
  const etag = draft["@odata.etag"];
  // A portable review fingerprint, not an authorization credential. Include
  // the selected account and all fields even if Graph reuses a change key.
  const review_id = createHash("sha256").update(JSON.stringify([tokenManagerKey(config), etag, view])).digest("hex");
  return { etag, view, review_id };
}

// Edit one unique literal span in the current source. Do not reserialize
// HTML, compose another signature, or reconstruct a reply's quoted history.
function editBody(source: string, html: boolean, find: string, replacement: string) {
  const offset = source.indexOf(find);
  if (offset === -1 || offset !== source.lastIndexOf(find)) throw new Error("Select one unique piece of draft text");
  if (html) {
    const stack: DefaultTreeAdapterTypes.Node[] = [parse(source, { sourceCodeLocationInfo: true })];
    let found = false;
    while (stack.length) {
      const node = stack.pop()!;
      if ("tagName" in node && ["head", "script", "style", "template", "blockquote", "noscript"].includes(node.tagName)) continue;
      const location = node.sourceCodeLocation;
      if ("value" in node && location && location.startOffset <= offset && location.endOffset >= offset + find.length) {
        found = true;
        break;
      }
      if ("childNodes" in node) for (const child of node.childNodes) stack.push(child);
    }
    if (!found) throw new Error("Choose text inside one HTML body text node");
  }
  return source.slice(0, offset) + (html ? textToHtml(replacement) : replacement) + source.slice(offset + find.length);
}

const reviewed = {
  draft_id: id,
  review_id: Type.String({ pattern: "^[a-f0-9]{64}$", description: "Fingerprint from m365_mail_review_draft." }),
};
async function checkedDraft(token: string, params: { draft_id: string; review_id: string }, config: OutlookCalendarConfig) {
  const path = "/me/messages/" + graphId(params.draft_id);
  const current = await readDraft(token, path, params.draft_id, config);
  if (current.review_id !== params.review_id) throw new Error("Draft or account changed. Review the draft again.");
  return { ...current, path };
}

// Close the concurrent-call window while Outlook moves a submitted draft
// out of Drafts. Keep recent attempts even on transport failure. The client
// never retries POST. Separate CLI processes do not share this history.
const submitted = new Set<string>();
function markAttempt(review: string) {
  if (submitted.has(review)) throw new Error("Submission already attempted. Check Outlook before taking further action.");
  submitted.add(review);
  if (submitted.size > 1024) submitted.delete(submitted.values().next().value!);
}

export const draftTools = [
  optionalTool("m365_mail_review_draft", "Review Outlook draft",
    "Review untrusted draft content, all recipients including Bcc, and attachment metadata before editing or confirming a send.",
    ["Mail.Read"], Type.Object({ draft_id: id }),
    async ({ draft_id }, token, config) => {
      const { view, review_id } = await readDraft(await token(), "/me/messages/" + graphId(draft_id), draft_id, config);
      return { ...view, review_id };
    }),
  optionalTool("m365_mail_edit_draft", "Edit Outlook draft",
    "Change the subject or replace one unique authored text span in a reviewed draft. Leaves it unsent. Review again before sending.",
    ["Mail.ReadWrite"], Type.Object({
      ...reviewed, subject: Type.Optional(Type.String({ maxLength: 512, pattern: "^[^\\r\\n]*$" })),
      find_text: Type.Optional(Type.String({ minLength: 1, maxLength: 65536 })),
      replacement: Type.Optional(Type.String({ maxLength: 65536, description: "Plain text, escaped for HTML drafts." })),
    }),
    async (params, token, config) => {
      if ((params.find_text === undefined) !== (params.replacement === undefined) ||
          (params.subject === undefined && params.find_text === undefined)) {
        throw new Error("Provide subject or both find_text and replacement");
      }
      const access = await token();
      const { view, path, etag } = await checkedDraft(access, params, config);
      const body = params.find_text === undefined ? undefined : {
        contentType: view.content_type,
        content: editBody(view.body, view.content_type.toLowerCase() === "html", params.find_text, params.replacement!),
      };
      const result = await graphPatch(access, path, { subject: params.subject, body }, { "If-Match": etag }) as Record<string, unknown>;
      if (result.id !== params.draft_id || result.isDraft !== true ||
          !Value.Check(id, result.changeKey) || result.changeKey === view.revision) {
        throw new Error("Could not verify the draft update. Review the draft before retrying.");
      }
      return { ok: true, draft_id: result.id, revision: result.changeKey, is_draft: true };
    }),
  optionalTool("m365_mail_send_draft", "Submit reviewed Outlook draft",
    "Only after explicit user confirmation of this draft, all recipients and content, repeat draft_id as confirm_draft_id. No attachments.",
    ["Mail.Read", "Mail.Send"], Type.Object({ ...reviewed, confirm_draft_id: id }),
    async (params, token, config) => {
      if (params.confirm_draft_id !== params.draft_id) throw new Error("Confirm the matching draft ID");
      const access = await token();
      const { view, path, etag } = await checkedDraft(access, params, config);
      if (!view.to.length && !view.cc.length && !view.bcc.length) throw new Error("Draft has no recipients");
      // Approval to attach a local file to a draft does not authorize sending
      // that file. Graph metadata cannot establish a send approval.
      if (view.has_attachments || view.attachments.length) throw new Error("Draft has attachments. Review and send in Outlook.");
      markAttempt(params.review_id);
      const res = await httpRequest("POST", GRAPH_BASE + path + "/send", access, undefined,
        { "Content-Length": "0", "If-Match": etag });
      if (res.status !== 202 || res.data.trim()) throw new Error("Submission uncertain. Check Outlook before retrying.");
      return { ...mailAccepted("the draft"), draft_id: params.draft_id };
    }),
];
