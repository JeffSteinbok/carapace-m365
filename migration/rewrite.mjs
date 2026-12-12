// Pure, offline transformations. Never return consumer text in diagnostics.
import mapping from "./v2.json" with { type: "json" };
import { auditExport, isManaged, jsonToken, managedKey, parseDocument } from "./cron-export.mjs";

const tools = new Map(Object.entries(mapping.tools));
const targets = new Set(tools.values());
const features = new Map(Object.entries(mapping.features));
const canonical = new Set([...features.values()].map(value => value.toLowerCase()));
const commands = new Map([...tools].map(([from, to]) =>
  [from.replaceAll("_", "-"), to.replaceAll("_", "-")]));

export class Review extends Error {}
export function requireSafe(ok, reason) {
  if (!ok) throw new Review(reason);
}

export function inventory(source) {
  const names = JSON.parse(source);
  requireSafe(Array.isArray(names) && names.every(name =>
    typeof name === "string" && /^[a-z0-9_.:-]+$/.test(name) &&
    !tools.has(name.replaceAll("-", "_")) && !targets.has(name.replaceAll("-", "_")) &&
    !features.has(name) && !name.endsWith("_")) && new Set(names).size === names.length,
    "invalid or colliding tool inventory");
  return new Set(names);
}

// Only literal names and the host's '*' glob. Avoid interpreting regex syntax.
function matches(pattern, name) {
  const parts = pattern.split("*");
  if (parts.length === 1) return pattern === name;
  if (!name.startsWith(parts[0])) return false;
  let offset = parts[0].length;
  for (const piece of parts.slice(1, -1)) {
    const found = name.indexOf(piece, offset);
    if (found < 0) return false;
    offset = found + piece.length;
  }
  return name.slice(offset).endsWith(parts.at(-1));
}

function policy(value, others, log) {
  const pattern = value.trim().toLowerCase();
  requireSafe(/^[a-z0-9_.:*-]+$/.test(pattern), "unsupported tool policy syntax");
  if (pattern === "*" || others?.has(pattern)) return [value];
  if (targets.has(pattern)) {
    log.newPolicy = true;
    return [value];
  }
  const old = [...tools.keys()].filter(name => matches(pattern, name));
  const next = [...targets].filter(name => matches(pattern, name));
  requireSafe(!next.length, "pattern already matches 2.0 tools");
  if (!old.length) {
    requireSafe(!/^(outlook|onedrive|m365)[_-]/.test(pattern), "unknown tool or empty pattern");
    return [value];
  }
  if (pattern.includes("*")) {
    requireSafe(others, "wildcard needs a complete --other-tools inventory");
    log.expansions++;
  }
  // A glob can include tools from other plugins. Freeze that part of the
  // match set too. Never turn an allow or deny into an empty list.
  const keep = [...(others ?? [])].filter(name => matches(pattern, name)).sort();
  const result = [...old.map(name => tools.get(name)), ...keep];
  log.retained += keep.length;
  for (const name of old) record(log, name, tools.get(name));
  return result;
}

function featureList(value, log) {
  return value.split(",").map(item => {
    const key = item.trim().toLowerCase();
    if (canonical.has(key) || !key) return item;
    requireSafe(features.has(key), "unknown or dynamic feature");
    record(log, key, features.get(key));
    return item.replace(item.trim(), features.get(key));
  }).join(",");
}

function environment(source, log) {
  let count = 0;
  return source.split(/(?<=\n)/).map(line => {
    if (/^\s*(?:#|$)/.test(line)) return line;
    // Reject multiline values, even for other variables. An apparent
    // feature assignment could be part of somebody else's quoted value.
    requireSafe(/^[ \t]*(?:export[ \t]+)?\w+[ \t]*=[ \t]*(?:"(?:[^"\\\r\n]|\\.)*"|'[^'\r\n]*'|[^"'\r\n#]*)(?:[ \t]*#[^\r\n]*)?\r?\n?$/.test(line)
      && !/\\\r?\n?$/.test(line), "unsupported environment syntax");
    if (!/^\s*(?:export\s+)?M365_FEATURES\b/.test(line)) return line;
    const found = /^([ \t]*(?:export[ \t]+)?M365_FEATURES[ \t]*=[ \t]*)(["']?)([a-zA-Z.,\d \t-]*)\2([ \t]*(?:#[^\r\n]*)?\r?\n?)$/.exec(line);
    requireSafe(found && ++count === 1, "ambiguous M365_FEATURES assignment");
    return found[1] + found[2] + featureList(found[3], log) + found[2] + found[4];
  }).join("");
}

function commandsInLine(line, log) {
  return line.replace(/(\bcarapace-m365[ \t]+)([\w-]+)/g, (all, prefix, command) => {
    const replacement = commands.get(command) ?? tools.get(command);
    if (!replacement) {
      requireSafe(targets.has(command.replaceAll("-", "_")) || command === "--help",
        "unknown or abbreviated CLI command");
      return all;
    }
    record(log, command, replacement);
    return prefix + replacement;
  }).replace(/((?:\bM365_FEATURES=|--features[ \t]+)(["']?))([\w.,-]+)\2(?=$|[\s`])/g,
    (_, prefix, quote, list) => prefix + featureList(list, log) + quote);
}

const legacyFeature = /(?<![\w-])(?:mail-(?:read|write|send)|(?:inbox-rules|calendar|tasks|onedrive)-(?:read|write))(?![\w-])/gi;
function script(source, log) {
  return source.split(/(?<=\n)/).map(line => {
    if (/^\s*(?:#|$)/.test(line)) return line;
    if (/^\s*(?:export\s+)?M365_FEATURES=/.test(line)) return environment(line, log);
    const login = /^\s*(?:npm run login --|node scripts\/login\.mjs)\s+/.test(line);
    requireSafe((login || /^\s*carapace-m365[ \t]+[\w-]+(?:\s|$)/.test(line)) &&
      !/[;&|`<>$*?\\]/.test(line), "mixed or dynamic scripts need manual review");
    if (line.includes("--features")) {
      requireSafe(login && /--features\s+["']?[\w.,-]+/.test(line), "unsupported login feature list");
    }
    const result = commandsInLine(line, log);
    requireSafe(!/(?:outlook|onedrive)[_-]|m365_\*|\bM365_FEATURES=(?!["']?[A-Za-z]+\.)/i.test(result) &&
      !result.match(legacyFeature), "unresolved script reference or dynamic policy");
    return result;
  }).join("");
}

function prose(source, others, log) {
  // Free text is limited to explicitly selected, non-secret instructions.
  // Recognize entire tokens only. Policy expressions require JSON context.
  requireSafe(!ambiguousGlob(source), "ambiguous wildcard in text");
  const normalized = commandsInLine(source, log);
  function rename(token) {
    if (others?.has(token) || targets.has(token) || /^M365_[A-Z0-9_]+$/.test(token)) return token;
    requireSafe(token.toLowerCase() !== "onedrive-read", "ambiguous CLI command or feature");
    if (features.has(token.toLowerCase())) return token;
    const replacement = tools.get(token) ?? commands.get(token);
    if (replacement) {
      record(log, token, replacement);
      return replacement;
    }
    requireSafe(!/^(?:outlook|onedrive|m365)_/i.test(token),
      "ambiguous tool in text");
    return token;
  }
  const result = normalized.replace(/(?<![\w*-])(\**)((?:outlook|onedrive|m365)[_-][\w-]*)(\**)(?![\w*-])/gi,
    (_, left, token, right) => {
      requireSafe(left === right && (left.length === 0 || left.length === 2), "ambiguous wildcard in text");
      return left + rename(token) + right;
    });
  return result.replace(legacyFeature, token => featureList(token, log));
}

// Anchor structural keys. A provider, sender or account can itself be
// called "access", "plugins", or any other configuration field name.
function starts(path, ...keys) {
  return keys.every((key, i) => path[i] === key);
}

function localPath(path) {
  const config = starts(path, "plugins", "entries", "m365", "config") ? path.slice(4) : path;
  return config[0] === "accounts" && typeof config[1] === "string" ? config.slice(2) : config;
}

function opaque(path) {
  if (starts(path, "plugins", "entries") && path[2] !== "m365") return true;
  if (path[0] === "plugins" && ["allow", "deny"].includes(path[1])) return true;
  return starts(localPath(path), "access", "calendars");
}

// Only plain, explicit agentTurn caps can be translated as tool patterns.
// Host-stamped lists and authority-bound jobs need the scheduler's own
// authorization process. Never infer a default, or turn [] into ["*"].
function checkCronCap(document, parent) {
  const jobPath = parent.slice(0, -1);
  requireSafe(parent.at(-1) === "payload" && (!jobPath.length ||
    (jobPath.length === 1 && typeof jobPath[0] === "number") ||
    (jobPath.length === 2 && jobPath[0] === "jobs" && typeof jobPath[1] === "number")),
  "unrecognized cron tool cap location");
  const job = jobPath.reduce((current, key) => current[key], document);
  requireSafe(job.payload.kind === "agentTurn" && !isManaged(job) && !Object.hasOwn(job, "toolsAllow"),
  "managed or unsupported cron tool cap");
}

function role(path, document) {
  if (opaque(path)) return;
  const array = typeof path.at(-1) === "number";
  const keys = array ? path.slice(0, -1) : path;
  const key = keys.at(-1);
  const parent = keys.slice(0, -1);
  if (key === "features" && !localPath(parent).length) return "features";
  if (["allow", "alsoAllow", "deny"].includes(key) && (!parent.length ||
      parent.at(-1) === "tools" || ["byProvider", "toolsBySender"].includes(parent.at(-2)))) return "policy";
  if (["byProvider", "toolsBySender", "accounts"].includes(parent.at(-1))) return;
  if (key === "M365_FEATURES" && (!parent.length || parent[0] === "env")) return "features";
  if (typeof key === "string" && (managedKey.test(key) || key === "toolsAllowIsDefault")) {
    throw new Review("managed scheduler metadata requires review");
  }
  if (key === "payload") {
    const job = parent.reduce((current, part) => current[part], document);
    if (job.payload && typeof job.payload === "object") {
      requireSafe(!isManaged(job), "managed job requires scheduler review");
    }
  }
  if (key === "toolsAllow") {
    checkCronCap(document, parent);
    return "policy";
  }
  if (["allowedTools", "deniedTools"].includes(key) || (key === "tools" && array)) return "policy";
  if (parent[0] === "accounts" || parent[0] === "plugins") return;
  if (key === "command") return "command";
  if (["prompt", "systemPrompt", "instructions"].includes(key) ||
      (parent.at(-1) === "payload" && ["message", "text"].includes(key))) return "text";
  if (["tool", "toolName"].includes(key)) return "tool";
}

// Leading globs can match old or new names without spelling either prefix.
// Leave Markdown bold around a single exact name to the prose parser.
function ambiguousGlob(value) {
  return (value.match(/[\w*-]+/g) ?? []).some(token => {
    if (!token.includes("*") || !token.includes("_") || /^\*\*[\w-]+\*\*$/.test(token)) return false;
    const pattern = token.toLowerCase();
    return /(?:outlook|onedrive|m365)_/.test(pattern) ||
      [...tools.keys(), ...targets].some(name => matches(pattern, name));
  });
}

// Audit all string fields, including argv, scripts, prompts and nested
// authority metadata. Inventory exemptions are exact and never cover globs.
function embeddedReferences(value, others) {
  if (ambiguousGlob(value)) return 1;
  const tokens = value.match(/(?:outlook|onedrive|m365)[_-][\w-]*|(?:mail-(?:read|write|send)|(?:inbox-rules|calendar|tasks)-(?:read|write))\b/gi) ?? [];
  return tokens.filter(token => {
    if (/^M365_[A-Z0-9_]+$/.test(token)) return false;
    const name = token.toLowerCase();
    return !others?.has(name) && !targets.has(name.replaceAll("-", "_"));
  }).length;
}

function affectedCap(entry, others) {
  const pattern = entry.trim().toLowerCase();
  if (pattern === "*" || others?.has(pattern) || targets.has(pattern)) return false;
  if (!/^[a-z0-9_.:*-]+$/.test(pattern) || /^(outlook|onedrive|m365)[_-]/.test(pattern)) return true;
  return [...tools.keys(), ...targets].some(name => matches(pattern, name));
}

// Walk in source order and splice only selected string literals without
// reserializing numbers, secret references, whitespace or unrelated fields.
function config(source, others, log) {
  let parsed;
  try {
    parsed = parseDocument(source);
  } catch {
    throw new Review("malformed JSON, duplicate key or unsupported scheduler record");
  }
  const { document, tokens, records } = parsed;
  requireSafe(document && typeof document === "object", "expected a JSON object or array");
  if (records) {
    let audit;
    try {
      audit = auditExport(parsed, value => embeddedReferences(value, others), entry => affectedCap(entry, others));
    } catch {
      throw new Review("malformed or ambiguous job_json export");
    }
    requireSafe(!audit.issues.length, [audit.summary, ...audit.issues,
      "Use scheduler regeneration or reauthorization and re-export. No job records can be rewritten."].join("\n"));
    log.audit = audit.summary;
    return source;
  }
  let i = 0;
  function walk(path) {
    const at = i++;
    const token = tokens[at];
    const kind = role(path, document);
    if (token === "{") {
      requireSafe(!kind, "unsupported object in migration field");
      while (tokens[i] !== "}") {
        const key = JSON.parse(tokens[i++]);
        i++; // colon
        walk([...path, key]);
        if (tokens[i] === ",") i++;
      }
      i++;
    } else if (token === "[") {
      requireSafe(!kind || (typeof path.at(-1) !== "number" &&
        (kind === "policy" || kind === "features")), "unsupported array in migration field");
      let index = 0;
      while (tokens[i] !== "]") {
        walk([...path, index++]);
        if (tokens[i] === ",") i++;
      }
      i++;
    } else if (kind) {
      requireSafe(token.startsWith('"'), "expected a literal string");
      const value = JSON.parse(token);
      let replacements;
      if (kind === "features") {
        if (typeof path.at(-1) === "number") requireSafe(!value.includes(","), "compound feature in array");
        replacements = [featureList(value, log)];
      } else if (kind === "command") {
        replacements = [script(value, log)];
      } else if (kind === "text") {
        replacements = [prose(value, others, log)];
      } else {
        requireSafe(kind === "tool" ? !value.includes("*") : typeof path.at(-1) === "number",
          "expected an explicit tool or policy list");
        replacements = policy(value, others, log);
      }
      if (replacements.length !== 1 || replacements[0] !== value) {
        tokens[at] = replacements.map(name => JSON.stringify(name)).join(", ");
      }
    } else if (token.startsWith('"')) {
      const value = JSON.parse(token);
      // Unrecognized policy shapes must not silently retain a stale deny.
      if (path.includes("payload") && !opaque(path)) {
        requireSafe(!embeddedReferences(value, others), "unhandled scheduler reference");
      }
      const policyPath = path.some(key => typeof key === "string" &&
        /^(?:tools?|toolsBySender|byProvider|allow|deny|alsoAllow|allowedTools|deniedTools|toolsAllow|toolsDeny)$/i.test(key));
      if (policyPath && !opaque(path)) {
        requireSafe(!/(?:outlook|onedrive|m365)_/i.test(value) && !value.includes("*"),
          "unrecognized tool policy location");
      }
    }
  }
  walk([]);
  requireSafe(i === tokens.length, "unparsed JSON");
  i = 0;
  return source.replace(jsonToken, () => tokens[i++]);
}

export function rewrite(kind, source, others) {
  const log = { moves: new Set(), expansions: 0, retained: 0, newPolicy: false };
  requireSafe(kind === "config" || !/(?:job_json|toolsAllow(?:IsDefault|Provenance|ExecTarget)|scheduledToolPolicy|runtimeAuthority)|^\s*(?:\{|\[\s*\{)/i.test(source),
    "use --config for structured inputs and scheduler exports");
  const after = kind === "config" ? config(source, others, log) :
    kind === "env" ? environment(source, log) :
    kind === "script" ? script(source, log) : prose(source, others, log);
  return { after, log };
}

// The same source spelling can denote a feature and a CLI command. Store
// the chosen pair at the rewrite site using only known public names.
function record(log, from, to) {
  log.moves.add(from + " -> " + to);
}

export function describe(log) {
  return [...log.moves].sort().join(", ");
}
