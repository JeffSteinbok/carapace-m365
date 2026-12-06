import { spawn } from "node:child_process";
import { constants, type BigIntStats } from "node:fs";
import { lstat, open, realpath, stat } from "node:fs/promises";
import { homedir } from "node:os";
import { basename, dirname, isAbsolute, join, relative, resolve, sep } from "node:path";

const separators = process.platform === "win32" ? /[\\/]/ : /\//;

function sameFile(left: BigIntStats, right: BigIntStats): boolean {
  return left.dev === right.dev && left.ino === right.ino;
}

function within(relativePath: string): boolean {
  return relativePath !== ".." && !relativePath.startsWith(`..${sep}`) && !isAbsolute(relativePath);
}

function hasHiddenComponent(path: string): boolean {
  return path.split(separators).some((part) => part.startsWith("."));
}

async function ifPresent<T>(operation: Promise<T>): Promise<T | undefined> {
  try {
    return await operation;
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code === "ENOENT") return undefined;
    throw error;
  }
}

async function contains(root: string, path: string): Promise<boolean> {
  const folded = relative(root.toLowerCase(), path.toLowerCase());
  if (!within(folded)) return false;
  let ancestor = path;
  for (const _component of folded.split(sep).filter(Boolean)) ancestor = dirname(ancestor);
  // Compare identities so case variants work on case-insensitive volumes without
  // trusting a differently-cased sibling on a case-sensitive volume.
  const found = await ifPresent(stat(ancestor, { bigint: true }));
  const expected = await ifPresent(stat(root, { bigint: true }));
  return Boolean(expected && found && sameFile(expected, found));
}

async function localFilePolicy(
  input: string,
  workspaceDir: string | undefined,
  extraRoots: readonly string[],
) {
  if (!workspaceDir || !isAbsolute(workspaceDir)) {
    throw new Error("An agent workspace is required to access local files");
  }
  const denied = new Error("Local file must be a visible file within an allowed directory");
  if (!input || input.split(separators).includes("..")) throw denied;

  const workspace = await ifPresent(realpath(workspaceDir));
  if (!workspace || !(await stat(workspace)).isDirectory()) {
    throw new Error("The agent workspace must be an existing directory");
  }

  const stateDir = join(homedir(), ".openclaw");
  const realStateDir = await ifPresent(realpath(stateDir));
  const mediaDir = join(stateDir, "media");
  const realMediaDir = realStateDir && join(realStateDir, "media");
  const hasMedia = realMediaDir !== undefined && await ifPresent(realpath(mediaDir)) === realMediaDir;

  async function visible(path: string): Promise<boolean> {
    for (const [state, media] of [[stateDir, mediaDir], [realStateDir, realMediaDir]]) {
      if (state && within(relative(state.toLowerCase(), path.toLowerCase()))) {
        return Boolean(hasMedia && media && await contains(media, path)
          && !hasHiddenComponent(relative(media.toLowerCase(), path.toLowerCase())));
      }
    }
    return !hasHiddenComponent(path);
  }

  const path = resolve(workspaceDir, input);
  if (!(await visible(path))) throw denied;
  const roots = [[resolve(workspaceDir), workspace]];
  if (hasMedia && realMediaDir) roots.push([mediaDir, realMediaDir]);
  for (const dir of extraRoots) {
    if (!isAbsolute(dir)) throw new Error("localFileRoots must contain absolute directory paths");
    const root = await ifPresent(realpath(dir));
    if (root && (await stat(root)).isDirectory()) roots.push([resolve(dir), root]);
  }

  async function check(original: string, canonical: string): Promise<void> {
    if (await visible(canonical)) {
      for (const [root, realRoot] of roots) {
        if ((await contains(root, original) || await contains(realRoot, original))
            && await contains(realRoot, canonical)) return;
      }
    }
    throw denied;
  }

  return { path, check, denied };
}

export async function readLocalFile(
  input: string,
  workspaceDir: string | undefined,
  extraRoots: readonly string[] = [],
  maxBytes?: number,
): Promise<Buffer> {
  const { path, check, denied } = await localFilePolicy(input, workspaceDir, extraRoots);
  // Check the lexical path before resolving it and bind the open descriptor to
  // the regular file examined before the open.
  await check(path, path);
  const canonical = await ifPresent(realpath(path));
  if (!canonical) throw denied;
  const checked = await lstat(canonical, { bigint: true });
  await check(path, canonical);

  const file = await open(canonical, constants.O_RDONLY | constants.O_NOFOLLOW | constants.O_NONBLOCK);
  try {
    const info = await file.stat({ bigint: true });
    if (!checked.isFile() || !info.isFile() || !sameFile(checked, info) || info.nlink !== 1n) throw denied;
    if (await realpath(canonical) !== canonical) throw denied;
    if (maxBytes === undefined) return await file.readFile();
    if (info.size > BigInt(maxBytes)) throw new Error(`File exceeds the upload limit of ${maxBytes} bytes`);
    const size = Number(info.size);
    const buffer = Buffer.alloc(size + 1);
    let length = 0;
    while (length < buffer.length) {
      const { bytesRead } = await file.read(buffer, length, buffer.length - length);
      if (!bytesRead) break;
      length += bytesRead;
    }
    if (length > size) throw new Error("Local file changed while reading");
    return buffer.subarray(0, length);
  } finally {
    await file.close();
  }
}

export async function prepareLocalDownload(
  input: string,
  workspaceDir: string | undefined,
  overwrite: boolean,
) {
  const { path, check, denied } = await localFilePolicy(input, workspaceDir, []);
  const parent = dirname(path);
  const canonicalParent = await ifPresent(realpath(parent));
  if (!canonicalParent) throw new Error("Local download requires an existing destination directory");
  const parentInfo = await lstat(canonicalParent, { bigint: true });
  if (!parentInfo.isDirectory()) throw denied;
  await check(path, join(canonicalParent, basename(path)));

  // Walk the supplied parent path to refuse symlinks, including those whose
  // destinations happen to stay inside the allowed root.
  for (let directory = parent; dirname(directory) !== directory; directory = dirname(directory)) {
    if ((await lstat(directory)).isSymbolicLink()) throw denied;
  }
  const destination = join(canonicalParent, basename(path));
  const existing = await ifPresent(lstat(destination, { bigint: true }));
  if (existing && (!existing.isFile() || existing.nlink !== 1n)) throw denied;
  if (existing && !overwrite) throw new Error("Local file already exists. Set overwrite=true to replace it.");
  if (await realpath(parent) !== canonicalParent
      || !sameFile(parentInfo, await lstat(canonicalParent, { bigint: true }))) throw denied;

  return {
    destination,
    async write(body: Buffer): Promise<void> {
      // The child uses a pinned working directory so a rename or symlink swap
      // cannot redirect creation to another directory after it checks identity.
      const child = spawn(process.execPath, ["--input-type=commonjs", "-e", writeDownload, "--",
        basename(destination), String(parentInfo.dev), String(parentInfo.ino),
        existing ? String(existing.dev) : "", existing ? String(existing.ino) : "",
      ], { cwd: canonicalParent, stdio: ["pipe", "ignore", "ignore"], env: {} });
      await new Promise<void>((resolve, reject) => {
        child.once("error", reject);
        child.once("close", (code) => {
          if (code === 0) resolve();
          else reject(new Error("Could not write a safe local download destination"));
        });
        child.stdin.on("error", reject);
        child.stdin.end(body);
      });
    },
  };
}

// Only the filename and previously checked identities are passed as arguments.
// Use descriptor operations so overwrites never truncate an unchecked file.
const writeDownload = `
  const { constants, closeSync, fstatSync, ftruncateSync, openSync, readFileSync, statSync, writeFileSync } = require("node:fs");
  const [name, parentDev, parentIno, fileDev, fileIno] = process.argv.slice(1);
  const matches = (info, dev, ino) => info.dev === BigInt(dev) && info.ino === BigInt(ino);
  const body = readFileSync(0);
  if (!matches(statSync(".", { bigint: true }), parentDev, parentIno)) process.exit(1);
  const flags = constants.O_WRONLY | constants.O_NOFOLLOW | constants.O_NONBLOCK
    | (fileIno ? 0 : constants.O_CREAT | constants.O_EXCL);
  const fd = openSync(name, flags, 0o600);
  try {
    const info = fstatSync(fd, { bigint: true });
    if (!info.isFile() || info.nlink !== 1n || (fileIno && !matches(info, fileDev, fileIno))) {
      process.exitCode = 1;
    } else {
      writeFileSync(fd, body);
      if (fileIno) ftruncateSync(fd, body.length);
    }
  } finally {
    closeSync(fd);
  }
`;
