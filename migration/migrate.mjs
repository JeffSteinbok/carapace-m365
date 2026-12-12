#!/usr/bin/env node
// Dependency-free POSIX checkout tool. The caller supplies the same ordered
// file list for preview, apply and recovery. No paths come from backup data.
import { createHash, randomUUID } from "node:crypto";
import {
  chmodSync, closeSync, constants, fstatSync, lstatSync, mkdirSync, openSync,
  readFileSync, realpathSync, renameSync, unlinkSync, writeFileSync,
} from "node:fs";
import { dirname, isAbsolute, join } from "node:path";
import { describe, inventory, requireSafe, Review, rewrite } from "./rewrite.mjs";

const usage = "node migration/migrate.mjs --root DIR [--other-tools names.json] " +
  "[--config FILE] [--env FILE] [--text FILE] [--script FILE] ... [--check | --apply ID | --rollback ID]";
const digest = bytes => createHash("sha256").update(bytes).digest("hex");

function options(argv) {
  const args = { mode: "preview", files: [] };
  for (let i = 0; i < argv.length; i++) {
    const key = argv[i];
    const value = key === "--check" ? "" : argv[++i];
    requireSafe(value !== undefined && !value.startsWith("--"), usage);
    if (key === "--root" && !args.root && isAbsolute(value)) args.root = value;
    else if (key === "--other-tools" && !args.inventory && value) args.inventory = value;
    else if (["--config", "--env", "--text", "--script"].includes(key)) {
      args.files.push({ kind: key.slice(2), name: value });
    } else {
      requireSafe(args.mode === "preview" && (key === "--check" ||
        (["--apply", "--rollback"].includes(key) && /^[a-f0-9]{64}$/.test(value))), usage);
      args.mode = key.slice(2);
      args.id = value;
    }
  }
  requireSafe(args.root && args.files.length && process.getuid, usage);
  return args;
}

function directory(path, backup = false) {
  const stat = lstatSync(path);
  requireSafe(stat.isDirectory() && stat.uid === process.getuid() &&
    !(stat.mode & 0o022) && (!backup || (stat.mode & 0o777) === 0o700) &&
    realpathSync(path) === path, "use canonical paths and trusted, owner-controlled directories");
}

function target(root, name) {
  const parts = name.split("/");
  requireSafe(parts.every(part => part && part !== "." && part !== ".." &&
    !/^\.(?:git$|m365-v2-)/i.test(part)) && !/[\\\x00-\x1f]/.test(name),
    "expected a relative target inside the approved root");
  let path = root;
  for (const part of parts) {
    directory(path);
    path = join(path, part);
  }
  return path;
}

function read(path, backup = false) {
  requireSafe(lstatSync(path).isFile() && realpathSync(path) === path, "expected a regular file");
  const fd = openSync(path, constants.O_RDONLY | constants.O_NOFOLLOW | constants.O_NONBLOCK);
  try {
    const stat = fstatSync(fd);
    const mode = stat.mode & 0o777;
    requireSafe(stat.isFile() && stat.nlink === 1 && stat.uid === process.getuid() &&
      !(stat.mode & 0o7022) && (!backup || mode === 0o600), "unsafe permissions, ownership or links");
    const bytes = readFileSync(fd);
    const text = bytes.toString("utf8");
    requireSafe(bytes.equals(Buffer.from(text)) && !text.includes("\0"), "expected UTF-8 text");
    return { text, mode, inode: stat.dev + "/" + stat.ino };
  } finally {
    closeSync(fd);
  }
}

function privateFile(path, text) {
  writeFileSync(path, text, { mode: 0o600, flag: "wx", flush: true });
}

function verify(file, expected) {
  const path = target(file.root, file.name);
  const current = read(path);
  requireSafe(current.mode === file.mode && current.text === expected, "target changed, review again");
}

function replace(file, before, after) {
  const path = target(file.root, file.name);
  const tmp = join(dirname(path), ".m365-v2-" + randomUUID());
  privateFile(tmp, after);
  try {
    chmodSync(tmp, file.mode);
    verify(file, before);
    renameSync(tmp, path);
  } finally {
    try { unlinkSync(tmp); } catch (e) { if (e.code !== "ENOENT") throw e; }
  }
}

function commit(files) {
  const done = [];
  try {
    for (const file of files) verify(file, file.before);
    for (const file of files) {
      if (file.before === file.after) continue;
      replace(file, file.before, file.after);
      done.push(file);
    }
    for (const file of files) verify(file, file.after);
  } catch (error) {
    for (const file of done.reverse()) {
      try { replace(file, file.after, file.before); }
      catch { console.error("Recovery incomplete. Keep writers stopped and inspect the private backup."); }
    }
    throw error;
  }
}

function main({ root, files, mode, id, inventory: list }) {
  const rollback = mode === "rollback";
  const backup = join(root, ".m365-v2-" + id);
  directory(root);
  if (rollback) directory(backup, true);
  const seen = new Set();
  const other = list && read(target(root, list));
  const names = other && inventory(other.text);
  if (other) seen.add(other.inode);
  let newPolicy = false;
  const plan = files.map(({ kind, name }, index) => {
    try {
      const input = read(target(root, name));
      requireSafe(!seen.has(input.inode), "duplicate file");
      seen.add(input.inode);
      const before = rollback ? read(join(backup, String(index)), true).text : input.text;
      const { after, log } = rewrite(kind, before, names);
      if (log.audit) {
        console.log("File " + (index + 1), log.audit);
        requireSafe(mode === "preview" || mode === "check", "job_json exports are read-only");
        requireSafe(files.length === 1, "audit each job_json export separately from writable files");
      }
      if (after !== before) {
        requireSafe(rewrite(kind, after, names).after === after, "conversion is not stable");
        console.log("File " + (index + 1), describe(log),
          log.expansions ? "expanded " + log.expansions + " patterns, retained " + log.retained + " other matches" : "");
      }
      newPolicy ||= log.newPolicy;
      requireSafe(!rollback || input.text === before || input.text === after, "target changed since apply");
      return { root, kind, name, mode: input.mode, before, after, current: input.text };
    } catch (error) {
      throw new Review("File " + (index + 1) + " needs review. " +
        (error instanceof Review ? error.message : "Check syntax, path and permissions."));
    }
  });
  const count = plan.filter(f => f.before !== f.after).length;
  requireSafe(!(count && newPolicy), "mixed 1.7 and 2.0 policies need review");
  const fingerprint = digest(JSON.stringify([root, list, other && digest(other.text),
    plan.map(f => [f.kind, f.name, f.mode, digest(f.before), digest(f.after)])]));
  if (!count && !rollback) return console.log("Clean. No changes.");
  if (mode === "preview" || mode === "check") {
    console.log("Preview only.", count, "files would change. Plan ID", fingerprint);
    if (mode === "check") process.exitCode = 1;
    return;
  }
  requireSafe(id === fingerprint, "plan or backup changed, refusing writes");
  if (list) verify({ root, name: list, mode: other.mode }, other.text);
  if (rollback) {
    commit(plan.map(f => ({ ...f, before: f.current, after: f.before })));
    console.log("Originals verified. Backup retained.");
  } else {
    mkdirSync(backup, { mode: 0o700 });
    directory(backup, true);
    privateFile(join(backup, ".gitignore"), "*\n");
    plan.forEach((file, i) => privateFile(join(backup, String(i)), file.before));
    console.log("Private backup .m365-v2-" + id);
    commit(plan);
    console.log("Applied and verified. Keep the plan ID for rollback.");
  }
}

try {
  main(options(process.argv.slice(2)));
} catch (error) {
  console.error(error instanceof Review ? error.message : "Stopped. Check paths, permissions, inventory and existing backup.");
  process.exitCode = 2;
}
