import { createHash, randomUUID } from "node:crypto";
import {
  chmodSync, closeSync, constants, fstatSync, mkdirSync, openSync, readFileSync,
  readdirSync, realpathSync, renameSync, rmdirSync, unlinkSync, writeFileSync,
} from "node:fs";
import { resolve } from "node:path";

function requireValid(condition) {
  if (!condition) throw new Error("Invalid rotation input or concurrent change");
}

function read(path) {
  requireValid(realpathSync(path) === path);
  const fd = openSync(path, constants.O_RDONLY | constants.O_NOFOLLOW);
  try {
    const stat = fstatSync(fd);
    requireValid(stat.isFile() && stat.nlink === 1 && stat.uid === process.getuid()
      && (stat.mode & 0o777) === 0o600);
    const bytes = readFileSync(fd);
    const text = bytes.toString();
    requireValid(bytes.equals(Buffer.from(text)));
    return text;
  } finally {
    closeSync(fd);
  }
}

function privateFile(path, text) {
  writeFileSync(path, text, { flag: "wx", mode: 0o600, flush: true });
  chmodSync(path, 0o600);
}

function replace({ path, before, after }) {
  const tmp = path + "." + randomUUID();
  try {
    privateFile(tmp, after);
    requireValid(read(path) === before);
    renameSync(tmp, path);
  } finally {
    try { unlinkSync(tmp); } catch (error) { if (error.code !== "ENOENT") throw error; }
  }
}

const digest = text => createHash("sha256").update(text).digest("hex");

// Publish a nonempty directory atomically. A unique marker lets competing
// recoveries remove only the dead owner's lock, never a replacement lock.
function acquire(path) {
  const lock = path + ".rotation-lock";
  const marker = process.pid + "-" + randomUUID();
  const staged = lock + "." + marker;
  mkdirSync(staged, { mode: 0o700 });
  privateFile(resolve(staged, marker), "");
  try {
    try {
      renameSync(staged, lock);
    } catch (error) {
      if (!["EEXIST", "ENOTEMPTY"].includes(error.code)) throw error;
      requireValid(realpathSync(lock) === lock);
      const names = readdirSync(lock);
      requireValid(names.length === 1 && /^[1-9]\d*-[a-f0-9-]+$/.test(names[0]));
      try {
        process.kill(Number(names[0].split("-")[0]), 0);
        throw new Error("Rotation in progress");
      } catch (probe) {
        if (probe.code !== "ESRCH") throw probe;
      }
      unlinkSync(resolve(lock, names[0]));
      // POSIX rename replaces an empty directory, never a new owner's marker.
      renameSync(staged, lock);
    }
  } catch (error) {
    unlinkSync(resolve(staged, marker));
    rmdirSync(staged);
    throw error;
  }
  return () => {
    unlinkSync(resolve(lock, marker));
    try { rmdirSync(lock); }
    catch (error) { if (error.code !== "ENOTEMPTY") throw error; }
  };
}

// Serialize cooperating logins. Stop external writers before rotation.
// A filesystem rename is atomic for one path only.
function commit(changes, backup) {
  const locks = [];
  const done = [];
  try {
    for (const { path } of changes) {
      locks.push(acquire(path));
    }
    for (const { path, before } of changes) requireValid(read(path) === before);
    if (backup) {
      mkdirSync(backup, { mode: 0o700 });
      const manifest = changes.map(({ path, before, after }, i) => {
        privateFile(resolve(backup, String(i)), before);
        return { path, original: digest(before), installed: digest(after) };
      });
      privateFile(resolve(backup, "manifest.json"), JSON.stringify(manifest));
    }
    for (const change of changes) {
      if (change.before === change.after) continue;
      replace(change);
      done.push(change);
    }
    for (const { path, after } of changes) requireValid(read(path) === after);
  } catch (error) {
    for (const { path, before, after } of done.reverse()) {
      try { replace({ path, before: after, after: before }); }
      catch { console.error("Rollback incomplete. Inspect targets and private backups."); }
    }
    throw error;
  } finally {
    for (const release of locks) release();
  }
}

export function rollback(backup) {
  const manifest = JSON.parse(read(resolve(backup, "manifest.json")));
  const changes = manifest.map(({ path, original, installed }, i) => {
    const before = read(path);
    const after = read(resolve(backup, String(i)));
    requireValid(digest(after) === original && (before === after || digest(before) === installed));
    return { path, before, after };
  });
  commit(changes);
}

function envToken(text, token) {
  const lines = text.split(/(?<=\n)/);
  const candidates = lines.filter(line => /^\s*(?:export\s+)?M365_REFRESH_TOKEN\s*=/.test(line));
  requireValid(candidates.length === 1);
  const line = candidates[0];
  const match = /^((?:export )?M365_REFRESH_TOKEN=)(['"]?)([\w.~+/=!$*-]+)\2(\r?\n)?$/.exec(line);
  requireValid(match && (!match[1].startsWith("export") || match[2] === "'"));
  if (!token) return match[3];
  lines[lines.indexOf(line)] = match[1] + match[2] + token + match[2] + (match[4] ?? "");
  return lines.join("");
}

export function prepareRotation(envFiles, stateFile, mailbox) {
  requireValid(envFiles.length && stateFile && /^[^\s@]+@[^\s@]+$/.test(mailbox));
  const expected = mailbox.toLowerCase();
  const files = [...envFiles, stateFile].map(name => {
    const path = resolve(name);
    return { path, before: read(path) };
  });
  requireValid(new Set(files.map(f => f.path)).size === files.length);
  const state = JSON.parse(files.at(-1).before);
  const envs = files.slice(0, -1);
  const old = envToken(envs[0].before);
  requireValid(envs.every(f => envToken(f.before) === old));
  // The broker can rotate its own token independently of the initial env seed.
  requireValid(typeof state.refreshToken === "string" && state.refreshToken.length > 0);

  return async (tokens, scopes) => {
    const token = tokens.refresh_token;
    requireValid(typeof token === "string" && /^[\w.~+/=!$*-]+$/.test(token)
      && token !== old && token !== state.refreshToken && tokens.access_token);
    const granted = tokens.scope.toLowerCase().split(/\s+/);
    requireValid(scopes.every(scope => granted.includes(scope.toLowerCase())));
    const claims = JSON.parse(Buffer.from(tokens.id_token.split(".")[1], "base64url").toString());
    const identity = claims.preferred_username || claims.email;
    requireValid(!identity || identity.toLowerCase() === expected);
    const response = await fetch("https://graph.microsoft.com/v1.0/me/mailFolders/inbox/messages?$top=25&$select=toRecipients", {
      headers: { Authorization: "Bearer " + tokens.access_token },
      signal: AbortSignal.timeout(30_000),
      redirect: "error",
    });
    requireValid(response.ok);
    const messages = (await response.json()).value;
    requireValid(messages.some(m => m.toRecipients?.some(r =>
      r.emailAddress?.address?.toLowerCase() === expected)));
    const changes = envs.map(f => ({ ...f, after: envToken(f.before, token) }));
    // The old subscription may have disappeared when consent was revoked.
    // Expire its cache so startup removes any survivor (404 is safe) and recreates it.
    if (state.subscriptionId) state.expirationDateTime = new Date(0).toISOString();
    changes.push({ ...files.at(-1), after: JSON.stringify({ ...state, refreshToken: token }, null, 2) + "\n" });
    const backup = files.at(-1).path + ".backup-" + randomUUID();
    console.log("Private backup location:", backup);
    commit(changes, backup);
  };
}
