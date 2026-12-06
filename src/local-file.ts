import { constants } from "node:fs";
import { open, realpath, stat } from "node:fs/promises";
import { homedir } from "node:os";
import { isAbsolute, join, relative, resolve, sep } from "node:path";

function contains(root: string, path: string): boolean {
  const rel = relative(root, path);
  return rel !== ".." && !rel.startsWith(`..${sep}`) && !isAbsolute(rel);
}

const separators = process.platform === "win32" ? /[\\/]/ : /\//;

function hasHiddenComponent(path: string): boolean {
  return path.split(separators).some((part) => part.startsWith("."));
}

async function existingPath(path: string): Promise<string | undefined> {
  try {
    return await realpath(path);
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code === "ENOENT") return undefined;
    throw error;
  }
}

export async function readLocalFile(
  input: string,
  workspaceDir: string | undefined,
  extraRoots: readonly string[] | undefined,
  maxBytes?: number,
): Promise<Buffer> {
  if (!workspaceDir || !isAbsolute(workspaceDir)) {
    throw new Error("An agent workspace is required to read local files");
  }
  const denied = new Error("Local file must be a visible file within an allowed directory");
  if (!input || input.split(separators).includes("..")) throw denied;

  const workspace = await existingPath(workspaceDir);
  if (!workspace || !(await stat(workspace)).isDirectory()) {
    throw new Error("The agent workspace must be an existing directory");
  }

  const stateDir = join(homedir(), ".openclaw");
  const realStateDir = await existingPath(stateDir);
  const mediaDir = join(stateDir, "media");
  const realMediaDir = realStateDir && join(realStateDir, "media");
  // Exempt the media directory only when it resolves to its expected location.
  const hasMedia = realMediaDir !== undefined && await existingPath(mediaDir) === realMediaDir;
  const source = resolve(workspaceDir, input);

  function visible(path: string): boolean {
    for (const [state, media] of [[stateDir, mediaDir], [realStateDir, realMediaDir]]) {
      if (state && contains(state, path)) {
        return Boolean(hasMedia && media && contains(media, path) && !hasHiddenComponent(relative(media, path)));
      }
    }
    return !hasHiddenComponent(path);
  }

  if (!visible(source)) throw denied;
  const roots = [[resolve(workspaceDir), workspace]];
  if (hasMedia && realMediaDir) roots.push([mediaDir, realMediaDir]);
  for (const dir of extraRoots ?? []) {
    if (!isAbsolute(dir)) throw new Error("localFileRoots must contain absolute directory paths");
    const root = await existingPath(dir);
    if (root && (await stat(root)).isDirectory()) roots.push([resolve(dir), root]);
  }

  const candidateRoots = roots.filter(([path, canonical]) => contains(path, source) || contains(canonical, source));
  if (candidateRoots.length === 0) throw denied;
  const canonical = await existingPath(source);
  if (!canonical || !visible(canonical) || !candidateRoots.some(([, root]) => contains(root, canonical))) throw denied;

  const file = await open(canonical, constants.O_RDONLY | constants.O_NOFOLLOW | constants.O_NONBLOCK);
  try {
    const info = await file.stat();
    if (!info.isFile()) throw denied;
    if (maxBytes === undefined) return await file.readFile();
    if (info.size > maxBytes) throw new Error(`File exceeds the upload limit of ${maxBytes} bytes`);
    const buffer = Buffer.alloc(info.size + 1);
    let length = 0;
    while (length < buffer.length) {
      const { bytesRead } = await file.read(buffer, length, buffer.length - length);
      if (!bytesRead) break;
      length += bytesRead;
    }
    if (length > info.size) throw new Error("Local file changed while reading");
    return buffer.subarray(0, length);
  } finally {
    await file.close();
  }
}
