import { spawn } from "node:child_process";
import { createHash, randomBytes } from "node:crypto";
import { constants, type BigIntStats } from "node:fs";
import { lstat, open, realpath, rename, unlink, writeFile } from "node:fs/promises";
import { homedir } from "node:os";
import { basename, dirname, isAbsolute, join, relative, resolve, sep } from "node:path";
import { isDeepStrictEqual } from "node:util";

export interface TransferRoots {
  draftRoot?: string;
  sendRoot?: string;
  uploadRoot?: string;
  downloadRoot?: string;
  approvalDirectory?: string;
}
interface Account {
  reportDirectories?: string[];
  localTransfers?: TransferRoots;
  attachmentSaveDirectory?: string;
  directTokenStatePath?: string;
  mailStorePath?: string;
  signatureFile?: string;
}
export interface TransferContext {
  account: string;
  agent?: string;
  workspace?: string;
  roots?: TransferRoots;
  reportDirectories?: string[];
  accounts: Account[];
}

const MiB = 1024 * 1024;
export const MAIL_FILE_LIMIT = 2 * MiB;
export const MAIL_TOTAL_LIMIT = 3 * MiB;
export const MAIL_REQUEST_LIMIT = 4 * MiB;
export const MAIL_COUNT_LIMIT = 10;
export const ONEDRIVE_SIMPLE_UPLOAD_LIMIT = 4 * MiB;
const lifetime = 5 * 60_000;
const denied = () => new Error("Local file must be a visible file within an allowed directory");
const invalid = () => new Error("Invalid, expired or already used host file reference");

function sameFile(left: BigIntStats, right: BigIntStats): boolean {
  return left.dev === right.dev && left.ino === right.ino;
}

function contains(root: string, path: string): boolean {
  const fold = (value: string) => value.normalize("NFC").toLowerCase();
  const rel = relative(fold(root), fold(path));
  return rel !== ".." && !rel.startsWith(`..${sep}`) && !isAbsolute(rel);
}

function overlaps(a: string, b: string): boolean {
  return contains(a, b) || contains(b, a);
}

function relativeFile(root: string, input: string): string {
  if (typeof input !== "string" || input.split("/").some(part =>
    !part || part.startsWith(".") || /[\\<>:"|?*\x00-\x1f]|[. ]$/.test(part) ||
    /^(?:con|prn|aux|nul|com[1-9¹²³]|lpt[1-9¹²³])(?:\.|$)/i.test(part))) throw denied();
  const path = join(root, input);
  if (!contains(root, path)) throw denied();
  return path;
}

async function privateDirectory(path: string): Promise<BigIntStats> {
  const info = await lstat(path, { bigint: true });
  if (!info.isDirectory() || (process.platform !== "win32" &&
      (info.uid !== BigInt(process.getuid!()) || (info.mode & 0o077n) !== 0n))) {
    throw new Error("Local transfers require private, owner-controlled directories (0700)");
  }
  return info;
}

function stateDirectory() {
  return resolve(process.env.OPENCLAW_STATE_DIR?.trim() || join(homedir(), ".openclaw"));
}

// Only a named publication collection can be granted inside host state.
// This exception is never used for transfer roots or approval records.
export function isPublicationDirectory(path: string) {
  return dirname(path) === join(stateDirectory(), "published-reports") &&
    /^[a-zA-Z0-9][a-zA-Z0-9_-]*$/.test(basename(path));
}

async function checkRoot(path: string, published = false) {
  if (typeof path !== "string" || !isAbsolute(path) || resolve(path) !== path ||
      (!published && path.split(sep).some(part => part.startsWith("."))) || contains(path, homedir()) ||
      await realpath(path) !== path) throw denied();
  if (published) await privateDirectory(dirname(path));
  return privateDirectory(path);
}

async function canonicalIfPresent(path: string): Promise<string> {
  try {
    return await realpath(path);
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code !== "ENOENT") throw error;
    const parent = dirname(resolve(path));
    if (parent === resolve(path)) throw error;
    return join(await canonicalIfPresent(parent), basename(path));
  }
}

// Check every configured account together. A local writer must never be able to
// populate an approval directory or the source of another operation.
export async function checkIsolation(accounts: Account[], workspace?: string, workspaceDownload?: string) {
  const roots: string[] = [];
  const identities: BigIntStats[] = [];
  const publications = new Set<string>();
  async function add(root: string, published: boolean) {
    const info = await checkRoot(root, published);
    if (roots.some(other => overlaps(other, root)) || identities.some(other => sameFile(other, info))) {
      throw new Error("Local transfer directories must be disjoint");
    }
    identities.push(info);
    roots.push(root);
    if (published) publications.add(root);
  }
  for (const account of accounts) {
    for (const [key, root] of Object.entries(account.localTransfers ?? {})) {
      // A sibling's workspace directory need not exist in the caller's workspace.
      if (key === "downloadRoot" && !isAbsolute(root)) continue;
      await add(root, false);
    }
    for (const dir of account.reportDirectories ?? []) await add(dir, isPublicationDirectory(dir));
  }
  if (!roots.length && !workspaceDownload) return;
  const protectedPaths = [
    process.env.OPENCLAW_CONFIG_PATH, process.env.M365_MAIL_STORE_PATH, process.env.M365_CLI_PROFILE,
    ...accounts.flatMap(a => [a.attachmentSaveDirectory, a.directTokenStatePath, a.mailStorePath]),
  ];
  async function protect(path: string, state = false) {
    const canonical = await canonicalIfPresent(path);
    for (const root of roots) {
      if (state && publications.has(root) && canonical === stateDirectory()) continue;
      if (overlaps(root, canonical) || overlaps(root, resolve(path))) {
        throw new Error("Local transfer directories overlap protected storage");
      }
    }
  }
  if (workspace) await protect(workspace);
  // Only the selected relative download root may be inside the workspace.
  // It still participates in every other isolation and private-directory check.
  let destination;
  if (workspaceDownload && workspace) {
    const base = await realpath(workspace);
    destination = relativeFile(base, workspaceDownload);
    await add(destination, false);
    let matches = 0;
    for (const account of accounts) {
      // The agent downloading a file may have a different workspace from
      // the agent that will later use this canonical signature path.
      if (account.signatureFile && contains(destination, account.signatureFile)) throw denied();
      const other = account.localTransfers?.downloadRoot;
      if (other && !isAbsolute(other) && overlaps(destination, relativeFile(base, other))) matches++;
    }
    if (matches > 1) throw new Error("Local transfer directories must be disjoint");
  }
  for (const path of new Set([join(homedir(), ".openclaw"), stateDirectory()])) await protect(path, true);
  for (const path of protectedPaths) if (path) await protect(path);
  return destination;
}

type Action = "send" | "draft" | "upload";
async function requireContext(context: TransferContext, workspaceDownload?: string) {
  if (!context.agent || !context.workspace || !isAbsolute(context.workspace) ||
      !(await lstat(await realpath(context.workspace))).isDirectory()) {
    throw new Error("An authenticated agent and existing agent workspace are required");
  }
  return checkIsolation(context.accounts, context.workspace, workspaceDownload);
}

async function checkParent(root: string, path: string) {
  const parent = dirname(path);
  for (let dir = parent; dir !== root; dir = dirname(dir)) {
    if (!contains(root, dir) || dirname(dir) === dir) throw denied();
    await privateDirectory(dir);
  }
  if (await realpath(parent) !== parent) throw denied();
  return privateDirectory(parent);
}

// Pin each descriptor during preflight. No file content is buffered until the
// whole batch, including JSON overhead and base64 expansion, fits the budgets.
async function openSource(root: string, input: string, maxBytes: number, privateFile = false) {
  const path = relativeFile(root, input);
  const parent = await checkParent(root, path);
  const checked = await lstat(path, { bigint: true });
  if (!checked.isFile() || checked.nlink !== 1n || await realpath(path) !== path) throw denied();
  const file = await open(path, constants.O_RDONLY | constants.O_NOFOLLOW | constants.O_NONBLOCK);
  try {
    const info = await file.stat({ bigint: true });
    if (!info.isFile() || !sameFile(checked, info) || info.nlink !== 1n ||
        await realpath(path) !== path || !sameFile(parent, await checkParent(root, path))) throw denied();
    if (privateFile && process.platform !== "win32" &&
        (info.uid !== BigInt(process.getuid!()) || (info.mode & 0o077n) !== 0n)) throw denied();
    if (info.size > BigInt(maxBytes)) throw new Error(`File exceeds the limit of ${maxBytes} bytes`);
    const size = Number(info.size);
    return {
      name: basename(path), size, info,
      close: () => file.close(),
      async read() {
        const buffer = Buffer.alloc(size + 1);
        let length = 0;
        while (length < buffer.length) {
          const { bytesRead } = await file.read(buffer, length, buffer.length - length);
          if (!bytesRead) break;
          length += bytesRead;
        }
        const after = await file.stat({ bigint: true });
        if (length !== size || after.size !== info.size || after.nlink !== 1n ||
            after.ctimeNs !== info.ctimeNs) throw new Error("Local file changed while reading");
        return buffer.subarray(0, size);
      },
    };
  } catch (error) {
    await file.close();
    throw error;
  }
}

// Only the selected account's owner configuration can supply this path.
// Check all accounts' storage, even when the current agent has no file tools.
export async function readMailSignature(path: string, context?: TransferContext): Promise<string> {
  try {
    if (!context || !isAbsolute(path) || resolve(path) !== path) throw denied();
    const parent = dirname(path);
    await checkRoot(parent);
    const excluded = [
      context.workspace, stateDirectory(), process.env.OPENCLAW_CONFIG_PATH, process.env.M365_MAIL_STORE_PATH, process.env.M365_CLI_PROFILE,
      ...context.accounts.flatMap(account => [
        account.attachmentSaveDirectory, account.directTokenStatePath, account.mailStorePath, ...(account.reportDirectories ?? []),
        ...Object.values(account.localTransfers ?? {}).filter(isAbsolute),
      ]),
    ];
    for (const root of new Set(excluded)) {
      if (root && (contains(resolve(root), path) || contains(await canonicalIfPresent(root), path))) throw denied();
    }
    const source = await openSource(parent, basename(path), 64 * 1024, true);
    try {
      const text = new TextDecoder("utf-8", { fatal: true }).decode(await source.read());
      if (!text.trim() || text.includes("\0")) throw denied();
      return text;
    } finally {
      await source.close();
    }
  } catch {
    throw new Error("Cannot read the configured mail signature. Check its location, permissions, size and UTF-8 content.");
  }
}

interface Grant {
  account: string;
  agent: string;
  action: Action;
  root: string;
  file: string;
  destination: { to: string[]; cc: string[] } |
    { parent_id: string; parent_path: string; name: string; overwrite: boolean };
}
const digest = (data: Buffer) => createHash("sha256").update(data).digest("hex");

// Used only by the trusted host helper. Never register this as a plugin tool.
export async function issueReference({ approvalDirectory, ...grant }: Grant & { approvalDirectory: string }) {
  if (!["send", "draft", "upload"].includes(grant.action) || !grant.agent || !grant.account ||
      !grant.destination || overlaps(grant.root, approvalDirectory)) throw invalid();
  await checkRoot(approvalDirectory);
  await checkRoot(grant.root);
  const source = await openSource(grant.root, grant.file, grant.action === "upload" ? ONEDRIVE_SIMPLE_UPLOAD_LIMIT : MAIL_FILE_LIMIT);
  try {
    const sha256 = digest(await source.read());
    const ref = randomBytes(32).toString("hex");
    const record = JSON.stringify({ ...grant, sha256, expires: Date.now() + lifetime });
    if (Buffer.byteLength(record) > 16384) throw invalid();
    await writeFile(join(approvalDirectory, ref), record, { flag: "wx", mode: 0o600 });
    return ref;
  } finally {
    await source.close();
  }
}

async function loadReference(directory: string, ref: string) {
  if (typeof ref !== "string" || !/^[a-f0-9]{64}$/.test(ref)) throw invalid();
  try {
    const record = await openSource(directory, ref, 16384, true);
    try {
      const grant = JSON.parse((await record.read()).toString()) as Grant & { expires: number; sha256: string };
      return { grant, info: record.info };
    } finally {
      await record.close();
    }
  } catch {
    throw invalid();
  }
}

export async function readApprovedFiles(
  context: TransferContext | undefined, action: Action, refs: string[],
  destination: (name: string) => Grant["destination"],
  envelopeBytes?: (names: string[]) => number,
) {
  const upload = action === "upload";
  const approvedRoot = context?.roots?.[`${action}Root`];
  const directory = context?.roots?.approvalDirectory;
  const reports = upload ? [] : context?.reportDirectories ?? [];
  if (!context || (!reports.length && (!approvedRoot || !directory))) {
    throw new Error(`Local ${action} transfers are disabled for this account`);
  }
  if (!Array.isArray(refs) || !refs.length || refs.length > (upload ? 1 : MAIL_COUNT_LIMIT) ||
      new Set(refs).size !== refs.length) throw invalid();
  await requireContext(context);
  const sources: Awaited<ReturnType<typeof openSource>>[] = [];
  try {
    const records = new Map<number, Awaited<ReturnType<typeof loadReference>>>();
    let total = 0;
    let encoded = 0;
    for (const [i, ref] of refs.entries()) {
      if (typeof ref !== "string") throw invalid();
      let source;
      if (!upload && isAbsolute(ref)) {
        const root = reports.find(dir => ref.startsWith(dir + sep));
        if (!root) throw invalid();
        const file = ref.slice(root.length + 1).split(sep).join("/");
        const published = isPublicationDirectory(root);
        if (published && !/^(\d{4}-\d{2}-\d{2})\/\1\.(?:md|pdf)$/.test(file)) throw denied();
        source = await openSource(root, file, MAIL_FILE_LIMIT, published);
      } else {
        if (!approvedRoot || !directory) throw invalid();
        const record = await loadReference(directory, ref);
        const { grant } = record;
        if (!grant || grant.account !== context.account || grant.agent !== context.agent ||
            grant.action !== action || grant.root !== approvedRoot || !Number.isSafeInteger(grant.expires) ||
            grant.expires <= Date.now() || grant.expires > Date.now() + lifetime ||
            typeof grant.file !== "string" || !isDeepStrictEqual(grant.destination, destination(basename(grant.file)))) throw invalid();
        records.set(i, record);
        source = await openSource(approvedRoot, grant.file, upload ? ONEDRIVE_SIMPLE_UPLOAD_LIMIT : MAIL_FILE_LIMIT);
      }
      sources.push(source);
      if (sources.some(other => other !== source && sameFile(other.info, source.info))) {
        throw new Error("Duplicate attachment file");
      }
      total += source.size;
      encoded += Math.ceil(source.size / 3) * 4;
    }
    if (!upload) {
      if (total > MAIL_TOTAL_LIMIT) throw new Error("Total attachment size limit exceeded");
      if (!envelopeBytes || envelopeBytes(sources.map(s => s.name)) + encoded > MAIL_REQUEST_LIMIT) {
        throw new Error("Encoded mail request size limit exceeded");
      }
    }
    const files = [];
    for (const [i, source] of sources.entries()) {
      const data = await source.read();
      const record = records.get(i);
      if (record && digest(data) !== record.grant.sha256) throw invalid();
      files.push({ name: source.name, data });
    }
    // Only the consumer that moved the inspected record to its own unique
    // path may use it. Concurrent unlink calls can both succeed on macOS.
    // Never send after a partial claim or restore a claim on network failure.
    for (const [i, record] of records) {
      if (!directory) throw invalid();
      const claimed = join(directory, ".claimed-" + randomBytes(32).toString("hex"));
      try {
        await rename(join(directory, refs[i]), claimed);
        if (!sameFile(record.info, await lstat(claimed, { bigint: true }))) throw invalid();
        await unlink(claimed);
      } catch {
        throw invalid();
      }
    }
    if ([...records.values()].some(({ grant }) => grant.expires <= Date.now())) throw invalid();
    return files;
  } finally {
    await Promise.all(sources.map(source => source.close()));
  }
}

export async function prepareLocalDownload(input: string, context?: TransferContext) {
  const configured = context?.roots?.downloadRoot;
  if (!configured) throw new Error("Local download transfers are disabled for this account");
  const destination = await requireContext(context, isAbsolute(configured) ? undefined : configured);
  const root = destination ?? configured;
  // Host guards may expand workspace paths. Keep the raw suffix for traversal checks.
  if (destination && input.startsWith(root + sep)) input = input.slice(root.length + 1).split(sep).join("/");
  const path = relativeFile(root, input);
  const parent = dirname(path);
  const info = await checkParent(root, path);
  const existing = await lstat(path).catch((error: NodeJS.ErrnoException) => {
    if (error.code !== "ENOENT") throw error;
  });
  if (existing) throw new Error("Local file already exists");
  return async (body: Buffer): Promise<void> => {
    // A pinned child cwd prevents a parent rename from redirecting publication.
    // Pass the exact length so a broken pipe cannot publish a truncated file.
    const child = spawn(process.execPath, ["--input-type=commonjs", "-e", writeDownload, "--",
      basename(path), String(info.dev), String(info.ino), String(body.length), parent,
    ], { cwd: parent, stdio: ["pipe", "ignore", "ignore"], env: {} });
    await new Promise<void>((resolve, reject) => {
      child.once("error", reject);
      child.once("close", code => code === 0 ? resolve() : reject(new Error("Could not write a safe local download destination")));
      child.stdin.on("error", reject);
      child.stdin.end(body);
    });
  };
}

const writeDownload = `
  const fs = require("node:fs");
  const [name, dev, ino, length, parent] = process.argv.slice(1);
  const dir = fs.statSync(".", { bigint: true });
  if (process.cwd() !== parent || dir.dev !== BigInt(dev) || dir.ino !== BigInt(ino) ||
      (process.platform !== "win32" && (dir.uid !== BigInt(process.getuid()) || (dir.mode & 0o077n)))) process.exit(1);
  const staging = fs.mkdtempSync(".m365-download-");
  const file = staging + "/content";
  try {
    const fd = fs.openSync(file, "wx", 0o600);
    try {
      const chunk = Buffer.alloc(65536);
      let total = 0;
      for (;;) {
        const n = fs.readSync(0, chunk);
        if (!n) break;
        total += n;
        if (total > Number(length)) throw new Error("Unexpected input");
        fs.writeFileSync(fd, chunk.subarray(0, n));
      }
      if (total !== Number(length)) throw new Error("Incomplete input");
    } finally {
      fs.closeSync(fd);
    }
    fs.linkSync(file, name);
  } finally {
    fs.rmSync(file, { force: true });
    fs.rmdirSync(staging);
  }
`;
