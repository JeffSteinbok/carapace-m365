import { createHash, randomBytes } from "node:crypto";
import { Type, type Static } from "@sinclair/typebox";
import { id, optionalTool } from "./optional-tool.js";
import { prepareLocalDownload, readApprovedFiles } from "./local-file.js";
import {
  getGraphAccessToken, invalidateGraphToken, readCollection,
  type OutlookConfig,
} from "./handlers.js";
import { isM365FeatureEnabled, graphId, graphRequest, graphError, type HttpResponse } from "@carapace/m365-graph-auth";

import { continuationPath, GRAPH_BASE } from "./graph-url.js";
export { ONEDRIVE_SIMPLE_UPLOAD_LIMIT } from "./local-file.js";
export const ONEDRIVE_DOWNLOAD_LIMIT = 100 * 1024 * 1024;
const FILES_READ = ["Files.Read"] as const;
const FILES_WRITE = ["Files.ReadWrite"] as const;

function filesReadScopes(config: OutlookConfig): readonly ["Files.Read"] | readonly ["Files.ReadWrite"] {
  return isM365FeatureEnabled(config.features, "Files.ReadWrite")
    ? FILES_WRITE
    : FILES_READ;
}

interface DriveAddress {
  item_id?: string;
  path?: string;
}

interface ParentAddress {
  parent_id?: string;
  parent_path?: string;
}

interface DriveItem {
  id?: string;
  name?: string;
  size?: number;
  webUrl?: string;
  createdDateTime?: string;
  lastModifiedDateTime?: string;
  file?: { mimeType?: string };
  folder?: { childCount?: number };
  parentReference?: { id?: string; path?: string; driveId?: string };
  remoteItem?: unknown;
  root?: unknown;
  deleted?: Record<string, unknown>;
  [key: string]: unknown;
}

async function request(
  method: string,
  url: string,
  token: string,
  body?: Buffer | string,
  contentType?: string,
  redirects = 0,
  maxResponseBytes = 4 * 1024 * 1024,
  allowRedirects = false,
): Promise<HttpResponse> {
  const headers: Record<string, string> = { Accept: "application/json" };
  if (token) headers.Authorization = `Bearer ${token}`;
  if (body !== undefined) headers["Content-Type"] = contentType ?? "application/json";
  const response = await graphRequest({ method, url, headers, body, maxResponseBytes });
  if (response.status === 401 && token) invalidateGraphToken(token);
  const location = response.headers?.location;
  if (allowRedirects && response.status >= 300 && response.status < 400 && location && redirects < 5) {
    const next = new URL(location, url);
    if (next.protocol !== "https:" || next.username || next.password) {
      throw new Error("Unsafe content redirect");
    }
    const sameOrigin = next.origin === new URL(url).origin;
    return request("GET", next.toString(), sameOrigin ? token : "", undefined, undefined,
      redirects + 1, maxResponseBytes, true);
  }
  return response;
}

async function graphJson<T>(
  method: string,
  path: string,
  token: string,
  body?: unknown,
): Promise<T> {
  const serialized = body === undefined ? undefined : JSON.stringify(body);
  const response = await request(method, `${GRAPH_BASE}${path}`, token, serialized);
  if (response.status < 200 || response.status >= 300) throw graphError(response.status, response.body);
  if (response.body.length === 0) return {} as T;
  try {
    return JSON.parse(response.body.toString("utf8")) as T;
  } catch {
    throw new Error(`Microsoft Graph returned invalid JSON (HTTP ${response.status})`);
  }
}

function normalizeDrivePath(value: string): string {
  const normalized = value.trim().replace(/\\/g, "/").replace(/^\/+|\/+$/g, "");
  if (!normalized) return "";
  const parts = normalized.split("/");
  if (parts.some((part) => !part || part === "." || part === ".." || part.includes("\0"))) {
    throw new Error("OneDrive paths must contain safe, non-empty path segments");
  }
  return parts.join("/");
}

function encodeDrivePath(value: string): string {
  return normalizeDrivePath(value).split("/").map(encodeURIComponent).join("/");
}

function normalizeItemName(value: string): string {
  const name = normalizeDrivePath(value);
  if (!name || name.includes("/")) {
    throw new Error("name must be a single safe file or folder name");
  }
  return name;
}

function validateAddress(address: DriveAddress, allowRoot = true): void {
  if (address.item_id?.trim() && address.path?.trim()) {
    throw new Error("Specify either item_id or path, not both");
  }
  if (address.path?.trim()) normalizeDrivePath(address.path);
  if (!allowRoot && !address.item_id?.trim() && !address.path?.trim()) {
    throw new Error("item_id or path is required");
  }
}

function validateParent(parent: ParentAddress): void {
  if (parent.parent_id?.trim() && parent.parent_path?.trim()) {
    throw new Error("Specify either parent_id or parent_path, not both");
  }
  if (parent.parent_path?.trim()) normalizeDrivePath(parent.parent_path);
}

function itemPath(address: DriveAddress): string {
  validateAddress(address);
  if (address.item_id?.trim()) {
    return `/me/drive/items/${graphId(address.item_id.trim())}`;
  }
  const path = normalizeDrivePath(address.path ?? "");
  return path ? `/me/drive/root:/${encodeDrivePath(path)}` : "/me/drive/root";
}

function childrenPath(address: DriveAddress): string {
  validateAddress(address);
  if (address.item_id?.trim()) {
    return `/me/drive/items/${graphId(address.item_id.trim())}/children`;
  }
  const path = normalizeDrivePath(address.path ?? "");
  return path ? `/me/drive/root:/${encodeDrivePath(path)}:/children` : "/me/drive/root/children";
}

function childItemPath(parent: ParentAddress, name: string): string {
  validateParent(parent);
  const safeName = normalizeItemName(name);
  const encodedName = encodeURIComponent(safeName);
  if (parent.parent_id?.trim()) {
    return `/me/drive/items/${graphId(parent.parent_id.trim())}:/${encodedName}`;
  }
  const parentPath = normalizeDrivePath(parent.parent_path ?? "");
  const fullPath = parentPath ? `${encodeDrivePath(parentPath)}/${encodedName}` : encodedName;
  return `/me/drive/root:/${fullPath}`;
}

function formatItem(item: DriveItem): Record<string, unknown> {
  return {
    id: item.id ?? "",
    name: item.name ?? "",
    type: item.folder ? "folder" : "file",
    size: item.size ?? 0,
    mime_type: item.file?.mimeType ?? null,
    child_count: item.folder?.childCount ?? null,
    created: item.createdDateTime ?? "",
    last_modified: item.lastModifiedDateTime ?? "",
    web_url: item.webUrl ?? "",
    parent_id: item.parentReference?.id ?? "",
    parent_path: item.parentReference?.path ?? "",
  };
}

async function resolveItem(token: string, address: DriveAddress): Promise<DriveItem> {
  validateAddress(address, false);
  return graphJson<DriveItem>("GET", itemPath(address), token);
}

// Policy paths are deliberately conservative: decode repeatedly, normalize Unicode,
// separators and case, and reject ambiguous traversal rather than resolving it.
function policyPath(value: string): string {
  let decoded = value;
  for (let i = 0; i < 8 && /%[0-9a-f]{2}/i.test(decoded); i++) {
    decoded = decodeURIComponent(decoded);
  }
  if (/%[0-9a-f]{2}/i.test(decoded)) throw new Error("Ambiguous OneDrive path");
  return normalizeDrivePath(decoded.normalize("NFC")).toLowerCase();
}

export function deniedPaths(config: Pick<OutlookConfig, "oneDriveDeniedPaths">): string[] {
  let paths: unknown = config.oneDriveDeniedPaths;
  if (paths === undefined) return [];
  // Standalone CLI configuration arrives as strings. Only accept a JSON array.
  if (typeof paths === "string") {
    try { paths = JSON.parse(paths); }
    catch { throw new Error("Invalid oneDriveDeniedPaths JSON array"); }
  }
  if (!Array.isArray(paths) || paths.some(p => typeof p !== "string")) {
    throw new Error("oneDriveDeniedPaths must be an array of paths");
  }
  return paths.map(policyPath);
}

function assertPathAllowed(path: string, denied: string[]): void {
  const normalized = policyPath(path);
  if (denied.some(d => !d || normalized === d || normalized.startsWith(`${d}/`))) {
    throw new Error("OneDrive access denied by path policy");
  }
}

// Reject known exclusions (including a root deny) before authentication.
// Item IDs still require a Graph ancestry check before releasing data.
function preflightPath(config: OutlookConfig, path?: string): string[] {
  const denied = deniedPaths(config);
  if (denied.length) assertPathAllowed(path ?? "", denied);
  return denied;
}

const SELECT = "id,name,size,webUrl,createdDateTime,lastModifiedDateTime,file,folder,parentReference,remoteItem,root,deleted";

async function checkedItem(config: OutlookConfig, token: string, address: DriveAddress): Promise<DriveItem> {
  validateAddress(address);
  const denied = preflightPath(config, address.path);
  const item = await graphJson<DriveItem>("GET", `${itemPath(address)}?$select=${SELECT}`, token);
  if (typeof item?.id !== "string" || !item.id || item.id !== item.id.trim() ||
      (address.item_id && item.id !== address.item_id.trim())) {
    throw new Error("Cannot establish OneDrive item identity");
  }
  if (!denied.length) return item;
  // Never trust a supplied path or search parentReference.path as proof of ancestry.
  const root = await graphJson<DriveItem>("GET", "/me/drive/root?$select=id,root", token);
  if (typeof root?.id !== "string" || !root.id || !root.root) throw new Error("Cannot establish OneDrive root");
  let current = item;
  const segments: string[] = [];
  const seen = new Set<string>();
  for (let depth = 0; depth < 128; depth++) {
    if (!current.id || seen.has(current.id) || current.remoteItem || current.deleted) break;
    seen.add(current.id);
    if (current.id === root.id) {
      assertPathAllowed(segments.join("/"), denied);
      return item;
    }
    const parentId: string | undefined = current.parentReference?.id;
    if (typeof current.name !== "string" || typeof parentId !== "string" || !parentId || parentId !== parentId.trim()) break;
    // A Graph name must be one segment, including after policy decoding.
    const name = policyPath(current.name);
    if (!name || name.includes("/")) break;
    segments.unshift(name);
    current = await graphJson<DriveItem>("GET", `${itemPath({ item_id: parentId })}?$select=${SELECT}`, token);
    if (current?.id !== parentId) break;
  }
  throw new Error("Cannot establish allowed OneDrive ancestry");
}

const historyParams = Type.Object({
  item_id: Type.Optional(id),
  path: Type.Optional(Type.String({ pattern: "\\S", maxLength: 4096 })),
  limit: Type.Optional(Type.Integer({ minimum: 1, maximum: 200 })),
});

function versionSummary(row: Record<string, unknown>) {
  if (typeof row.id !== "string" || !/^[\w.-]{1,128}$/.test(row.id)) throw new Error("Invalid OneDrive version");
  return {
    version_id: row.id,
    size: typeof row.size === "number" && Number.isSafeInteger(row.size) && row.size >= 0 ? row.size : null,
    last_modified: typeof row.lastModifiedDateTime === "string" && /^\d{4}-\d\d-\d\dT[\d:.+-]+Z?$/.test(row.lastModifiedDateTime)
      ? row.lastModifiedDateTime : null,
  };
}

// Only emit known enum values. Even permission IDs, nested identities, link
// attributes and inherited paths can disclose private or reusable data.
function permissionSummary(row: Record<string, unknown>) {
  if (!Array.isArray(row.roles) || !row.roles.length) throw new Error("Invalid OneDrive permission");
  const link = row.link as Record<string, unknown> | undefined;
  const known = (value: unknown, allowed: string[]) => typeof value === "string" && allowed.includes(value) ? value : "unknown";
  return {
    roles: [...new Set(row.roles.map(role => known(role, ["read", "write", "owner"])))],
    inherited: !!row.inheritedFrom,
    link_type: link ? known(link.type, ["view", "edit", "embed", "blocksDownload"]) : null,
    link_scope: link ? known(link.scope, ["anonymous", "organization", "users", "existingAccess"]) : null,
  };
}

async function history(config: OutlookConfig, token: () => Promise<string>, params: Static<typeof historyParams>,
  resource: "versions" | "permissions") {
  validateAddress(params, false);
  const denied = preflightPath(config, params.path);
  const access = await token();
  const item = await checkedItem(config, access, params);
  if (item.remoteItem || item.deleted || (!item.file && !item.folder) || (resource === "versions" && (!item.file || item.folder))) {
    throw new Error("Expected a local OneDrive file for versions or a local file or folder for sharing");
  }
  const address = { item_id: item.id };
  const path = itemPath(address) + "/" + resource + (resource === "permissions" ? "?$select=roles,link,inheritedFrom" : "");
  const { rows, truncated } = await readCollection(access, path, "OneDrive " + resource, {
    limit: params.limit ?? 20, maxResponseBytes: 1024 * 1024,
    verifyPage: denied.length ? async () => { await checkedItem(config, access, address); } : undefined,
  });
  const result = { count: rows.length, truncated };
  return resource === "versions" ? { ...result, versions: rows.map(versionSummary) }
    : { ...result, visibility: "caller_only", permissions: rows.map(permissionSummary) };
}

export const driveHistoryTools = [
  optionalTool("m365_files_versions", "List OneDrive file versions",
    "List version metadata for one file by item_id or path. No previous content is downloaded.",
    FILES_READ, historyParams, (params, token, config) => history(config, token, params, "versions")),
  optionalTool("m365_files_sharing", "Inspect OneDrive sharing",
    "Summarize only permissions visible to the caller by item_id or path. Results may omit grants to others.",
    FILES_READ, historyParams, (params, token, config) => history(config, token, params, "permissions")),
];

function assertWritesAllowed(config: OutlookConfig): void {
  if (deniedPaths(config).length) {
    throw new Error("OneDrive writes are disabled while oneDriveDeniedPaths is configured");
  }
}

// Store continuations in process so opaque Graph query bytes never reach callers.
const digest = (value: string) => createHash("sha256").update(value).digest("hex");
type DriveCursor = { scope: string; next: string; seen: string[]; expires: number };
const cursors = new Map<string, DriveCursor>();

function remember(cursor: DriveCursor) {
  const key = randomBytes(32).toString("base64url");
  for (const [id, record] of cursors) if (record.expires <= Date.now()) cursors.delete(id);
  if (cursors.size >= 1024) cursors.delete(cursors.keys().next().value!);
  cursors.set(key, cursor);
  return key;
}

interface DrivePage { limit?: number; cursor?: string; pages?: number }

async function drivePages(config: OutlookConfig, params: DrivePage, resource: string, limit: number, folder?: DriveAddress) {
  const pages = params.pages ?? 1;
  if (!Number.isInteger(limit) || limit < 1 || limit > 200) return { error: "limit must be an integer between 1 and 200" };
  if (!Number.isInteger(pages) || pages < 1 || pages > 50) return { error: "pages must be an integer between 1 and 50" };
  const scope = digest(JSON.stringify([config, resource, limit]));
  const cursor = params.cursor && cursors.get(params.cursor);
  if (params.cursor !== undefined && (!cursor || cursor.scope !== scope || cursor.expires <= Date.now())) {
    throw new Error("Invalid or expired OneDrive cursor. Restart enumeration.");
  }
  const protectedMode = preflightPath(config, folder?.path).length > 0;
  const token = await getGraphAccessToken(config, filesReadScopes(config));
  if (folder && protectedMode) {
    const item = await checkedItem(config, token, folder);
    if (!item.folder) throw new Error("Expected a OneDrive folder");
    resource = childrenPath({ item_id: item.id });
  }
  const initial = `${resource}?$top=${limit}&$select=${SELECT}`;
  const validate = (next: string) => continuationPath(next, initial, "Unsafe OneDrive continuation URL");
  const seen = new Set(cursor ? cursor.seen : []);
  let path = cursor ? validate(cursor.next) : initial;
  const items: Record<string, unknown>[] = [];
  for (let i = 1; ; i++) {
    seen.add(digest(path));
    const data = await graphJson<{ value?: DriveItem[]; "@odata.nextLink"?: string }>("GET", path, token);
    if (!Array.isArray(data?.value) || data.value.length > limit) throw new Error("Invalid OneDrive page or page size");
    const next = data["@odata.nextLink"];
    if (next !== undefined) {
      path = validate(next);
      if (seen.has(digest(path))) throw new Error("Repeated OneDrive continuation");
    }
    for (const candidate of data.value) {
      if (!protectedMode) { items.push(formatItem(candidate)); continue; }
      try {
        if (!candidate.id || candidate.remoteItem) continue;
        const item = await checkedItem(config, token, { item_id: candidate.id });
        items.push(formatItem(item));
      } catch { /* Excluded or unverifiable entries never escape in results. */ }
    }
    if (!next || i === pages || seen.size >= 50) {
      const next_cursor = next && seen.size < 50
        ? remember({ scope, next, seen: [...seen], expires: Date.now() + 3600_000 }) : null;
      return { count: items.length, items, truncated: !!next, next_cursor };
    }
  }
}

export async function listOneDrive(config: OutlookConfig, params: DriveAddress & DrivePage): Promise<unknown> {
  return drivePages(config, params, childrenPath(params), params.limit ?? 50, params);
}

export async function searchOneDrive(config: OutlookConfig, params: { query: string } & DrivePage): Promise<unknown> {
  const query = params.query?.trim();
  if (!query) return { error: "query is required" };
  const escaped = encodeURIComponent(query.replace(/'/g, "''"));
  return drivePages(config, params, `/me/drive/root/search(q='${escaped}')`, params.limit ?? 25);
}

export async function getOneDriveMetadata(config: OutlookConfig, params: DriveAddress): Promise<unknown> {
  validateAddress(params);
  preflightPath(config, params.path);
  const token = await getGraphAccessToken(config, filesReadScopes(config));
  return formatItem(await checkedItem(config, token, params));
}

async function fileContent(config: OutlookConfig, params: DriveAddress, maxBytes: number, textOnly = false): Promise<{ item: DriveItem; body: Buffer }> {
  validateAddress(params, false);
  preflightPath(config, params.path);
  const token = await getGraphAccessToken(config, filesReadScopes(config));
  const item = await checkedItem(config, token, params);
  if (!item.file || item.folder || item.remoteItem) throw new Error("Expected a local OneDrive file");
  if (textOnly && !/\.(txt|md|markdown|csv|tsv|json|jsonl|xml|yaml|yml|log|html|css|js|ts|py|sh|sql|ini|toml)$/i.test(item.name ?? "")) {
    throw new Error("Unsupported text format; use m365_files_download for binary documents");
  }
  if (typeof item.size !== "number" || item.size < 0 || item.size > maxBytes) throw new Error(`File size must be known and at most ${maxBytes} bytes`);
  // Use the verified ID: avoids both path substitution and the missing :/content bug.
  const response = await request("GET", `${GRAPH_BASE}${itemPath({ item_id: item.id })}/content`, token, undefined, undefined, 0, maxBytes, true);
  if (response.status < 200 || response.status >= 300) throw graphError(response.status, response.body);
  // Recheck after transfer to catch moves during the read before releasing bytes.
  if (deniedPaths(config).length) await checkedItem(config, token, { item_id: item.id });
  return { item, body: response.body };
}

export async function readOneDriveFile(config: OutlookConfig, params: DriveAddress & { offset?: number; max_chars?: number }): Promise<unknown> {
  const offset = params.offset ?? 0;
  const maxChars = params.max_chars ?? 16000;
  if (!Number.isSafeInteger(offset) || offset < 0 || !Number.isInteger(maxChars) || maxChars < 1 || maxChars > 100000) {
    throw new Error("offset must be a nonnegative integer; max_chars must be 1-100000");
  }
  const { item, body } = await fileContent(config, params, 1024 * 1024, true);
  const text = new TextDecoder("utf-8", { fatal: true }).decode(body);
  if (/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/.test(text)) throw new Error("File contains binary control characters");
  const content = text.slice(offset, offset + maxChars);
  const next = offset + content.length;
  return { id: item.id, name: item.name, content, offset, total_chars: text.length, next_offset: next < text.length ? next : null };
}

export async function downloadOneDriveFile(
  config: OutlookConfig,
  params: DriveAddress & { output_path: string; overwrite?: boolean },
): Promise<unknown> {
  validateAddress(params, false);
  const outputPath = params.output_path;
  if (!outputPath) return { error: "output_path is required" };
  if (params.overwrite !== undefined && params.overwrite !== false) throw new Error("Local overwrite is disabled");
  const write = await prepareLocalDownload(outputPath, config.transferContext);
  const { item, body } = await fileContent(config, params, ONEDRIVE_DOWNLOAD_LIMIT);
  if (body.length !== item.size) throw new Error("OneDrive download size changed during transfer");
  await write(body);
  return { ok: true, path: outputPath, size: body.length };
}

export async function uploadOneDriveFile(
  config: OutlookConfig,
  params: ParentAddress & {
    file_ref: string;
    name?: string;
    overwrite?: boolean;
  },
): Promise<unknown> {
  assertWritesAllowed(config);
  // Snapshot the approved target once, before any asynchronous work.
  const { file_ref, overwrite = false } = params;
  if (typeof overwrite !== "boolean") throw new Error("Invalid overwrite flag");
  const parent = { parent_id: params.parent_id?.trim() ?? "", parent_path: params.parent_path?.trim() ?? "" };
  validateParent(parent);
  const requestedName = params.name?.trim();
  const destination = (filename: string) => ({ ...parent, name: requestedName || filename, overwrite });
  const [source] = await readApprovedFiles(config.transferContext, "upload", [file_ref], destination);
  const body = source.data;
  const { name } = destination(source.name);
  const destinationPath = childItemPath(parent, name);
  const token = await getGraphAccessToken(config, FILES_WRITE);
  if (!overwrite) {
    const existing = await request("GET", `${GRAPH_BASE}${destinationPath}`, token);
    if (existing.status >= 200 && existing.status < 300) {
      return { error: `A OneDrive item named '${name}' already exists. Replacing it requires fresh host approval with overwrite=true.` };
    }
    if (existing.status !== 404) throw graphError(existing.status, existing.body);
  }
  // The GET is advisory. Graph defaults to replacement, so the PUT itself
  // must carry the approved conflict policy. Never retry without the guard.
  const conflict = overwrite ? "replace" : "fail";
  const response = await request(
    "PUT",
    `${GRAPH_BASE}${destinationPath}:/content?@microsoft.graph.conflictBehavior=${conflict}`,
    token,
    body,
    "application/octet-stream",
  );
  if (response.status < 200 || response.status >= 300) throw graphError(response.status, response.body);
  if (!overwrite && response.status !== 201) {
    throw new Error("OneDrive did not confirm file creation. Check the destination before retrying.");
  }
  let item: DriveItem;
  try {
    item = JSON.parse(response.body.toString("utf8"));
  } catch {
    throw new Error("Invalid upload response. Check the destination before retrying.");
  }
  return { ok: true, item: formatItem(item) };
}

export async function createOneDriveFolder(
  config: OutlookConfig,
  params: ParentAddress & { name: string },
): Promise<unknown> {
  assertWritesAllowed(config);
  validateParent(params);
  const name = params.name?.trim();
  if (!name) return { error: "name is required" };
  normalizeItemName(name);
  const token = await getGraphAccessToken(config, FILES_WRITE);
  const parent: DriveAddress = {
    item_id: params.parent_id,
    path: params.parent_path,
  };
  const item = await graphJson<DriveItem>("POST", childrenPath(parent), token, {
    name,
    folder: {},
    "@microsoft.graph.conflictBehavior": "fail",
  });
  return { ok: true, item: formatItem(item) };
}

export async function moveOneDriveItem(
  config: OutlookConfig,
  params: DriveAddress & ParentAddress & {
    new_name?: string;
  },
): Promise<unknown> {
  assertWritesAllowed(config);
  validateAddress(params, false);
  validateParent(params);
  const newName = params.new_name?.trim();
  if (!newName && !params.parent_id?.trim() && !params.parent_path?.trim()) {
    return { error: "new_name, parent_id, or parent_path is required" };
  }
  if (newName) normalizeItemName(newName);
  const token = await getGraphAccessToken(config, FILES_WRITE);
  const item = await resolveItem(token, params);
  if (!item.id) throw new Error("Microsoft Graph metadata response did not include an item ID");
  const patch: Record<string, unknown> = {};
  if (newName) patch.name = newName;
  if (params.parent_id?.trim()) {
    patch.parentReference = { id: params.parent_id.trim() };
  } else if (params.parent_path?.trim()) {
    const parent = await resolveItem(token, { path: params.parent_path });
    if (!parent.id) throw new Error("Destination folder metadata did not include an item ID");
    if (!parent.folder) return { error: "parent_path must identify a folder" };
    patch.parentReference = { id: parent.id };
  }
  const updated = await graphJson<DriveItem>(
    "PATCH",
    `/me/drive/items/${graphId(item.id)}`,
    token,
    patch,
  );
  return { ok: true, item: formatItem(updated) };
}

export async function deleteOneDriveItem(
  config: OutlookConfig,
  params: DriveAddress,
): Promise<unknown> {
  assertWritesAllowed(config);
  validateAddress(params, false);
  const token = await getGraphAccessToken(config, FILES_WRITE);
  let id = params.item_id?.trim();
  if (!id) {
    const item = await resolveItem(token, params);
    id = item.id;
  }
  if (!id) throw new Error("Microsoft Graph metadata response did not include an item ID");
  await graphJson<Record<string, never>>(
    "DELETE",
    `/me/drive/items/${graphId(id)}`,
    token,
  );
  return { ok: true, item_id: id };
}
