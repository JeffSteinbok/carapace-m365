// Scheduler snapshots are evidence only. Never serialize an edited job or
// include job IDs, names, commands, arguments or arbitrary values in a report.
const object = value => value !== null && typeof value === "object" && !Array.isArray(value);
const text = value => typeof value === "string" && value.trim().length > 0;
export const managedKey = /^(?:runtimeAuthority|scheduledToolPolicy|toolsAllowProvenance|toolsAllowExecTarget|operatorSource|createdActor|trigger)/;

export function isManaged(job) {
  return Object.hasOwn(job.payload, "toolsAllowIsDefault") || Object.keys(job).some(key => managedKey.test(key));
}

// JSON.parse accepts repeated keys. Validate decoded keys at both layers,
// including escaped spellings, before selecting any export or policy fields.
export const jsonToken = /"(?:[^"\\]|\\.)*"|[{}[\],:]|[^\s{}[\],:"]+/g;
export function parseDocument(source) {
  const document = JSON.parse(source);
  const tokens = source.match(jsonToken);
  const stack = [];
  let records = 0;
  let databaseFields = false;
  for (let i = 0; i < tokens.length; i++) {
    const token = tokens[i];
    if (token === "{") stack.push(new Set());
    else if (token === "}") stack.pop();
    else if (tokens[i + 1] === ":") {
      const key = JSON.parse(token);
      if (stack.at(-1).has(key)) throw new Error("duplicate JSON key");
      stack.at(-1).add(key);
      if (key === "job_json") records++;
      else if (/^job[_-]?json$/i.test(key)) throw new Error("unsupported row encoding");
      if (["state_json", "grant_definition_revision", "payload_kind"].includes(key)) databaseFields = true;
    }
  }
  if (databaseFields && !records) throw new Error("missing job_json");
  return { document, tokens, records };
}

function validPayload(payload) {
  if (!object(payload)) return false;
  switch (payload.kind) {
    case "agentTurn": return text(payload.message);
    case "command": return Array.isArray(payload.argv) && text(payload.argv[0]) &&
      payload.argv.every(value => typeof value === "string");
    case "script": return text(payload.script);
    case "systemEvent": return text(payload.text);
    case "heartbeat": return true;
    default: return false;
  }
}

// Never let a clean row hide an editable policy or another job collection.
function onlyMetadata(record, field) {
  return Object.entries(record).every(([key, value]) => key === field ||
    (!/^(?:payload|prompt|message|command|tools|features|allow|deny|alsoAllow|M365_FEATURES)$/i.test(key) &&
      (value === null || typeof value !== "object")));
}

function auditRow(row, inspectText, inspectCap) {
  if (!object(row) || typeof row.job_json !== "string" || !onlyMetadata(row, "job_json")) {
    throw new Error("expected encoded row");
  }
  const { document: job, records } = parseDocument(row.job_json);
  if (records || !object(job) || !validPayload(job.payload)) throw new Error("invalid job");
  const { toolsAllow: cap, toolsAllowIsDefault: marker } = job.payload;
  if (cap !== undefined && (!Array.isArray(cap) || !cap.every(text) ||
      (cap.length > 1 && cap.some(name => name.trim() === "*"))) ||
      marker !== undefined && (typeof marker !== "boolean" || !cap)) throw new Error("invalid cap");
  if (row.payload_kind !== undefined && row.payload_kind !== job.payload.kind ||
      job.enabled !== undefined && typeof job.enabled !== "boolean" ||
      row.enabled !== undefined && ![true, false, 0, 1].includes(row.enabled) ||
      row.enabled !== undefined && job.enabled !== undefined && Boolean(row.enabled) !== job.enabled) {
    throw new Error("ambiguous enabled state");
  }

  let references = 0;
  function scan(value) {
    if (typeof value === "string") references += inspectText(value);
    else if (value && typeof value === "object") {
      for (const [key, child] of Object.entries(value)) {
        if (value === job.payload && key === "toolsAllow") continue;
        if (/^(toolsAllow|toolsDeny|allowedTools|deniedTools)$/i.test(key)) throw new Error("unexpected cap");
        references += inspectText(key);
        scan(child);
      }
    }
  }
  scan(job);
  const affected = cap?.filter(inspectCap).length ?? 0;
  const managed = isManaged(job);
  const type = !cap ? "missing" : cap.length === 1 && cap[0] === "*" ? "universal" : "explicit";
  const enabled = job.enabled ?? row.enabled;
  const state = enabled === undefined ? "state unknown" : enabled ? "enabled" : "disabled";
  return { managed, type, issue: references || affected
    ? [state, job.payload.kind, managed ? "managed" : "unmanaged", type + " cap",
      "embedded references " + references, "affected cap entries " + affected].join(", ")
    : undefined };
}

export function auditExport({ document, records }, inspectText, inspectCap) {
  const field = ["jobs", "rows", "cron_jobs"].find(key => Object.hasOwn(document, key));
  const rows = Array.isArray(document) ? document : Object.hasOwn(document, "job_json") ? [document] :
    field && onlyMetadata(document, field) && document[field];
  if (!Array.isArray(rows) || rows.length !== records) throw new Error("ambiguous export layout");
  const issues = [];
  const counts = { missing: 0, universal: 0, explicit: 0, managed: 0 };
  for (const [index, row] of rows.entries()) {
    const label = "Row " + (index + 1) + " ";
    try {
      const { managed, type, issue } = auditRow(row, inspectText, inspectCap);
      counts[type]++;
      if (managed) counts.managed++;
      if (issue) issues.push(label + issue);
    } catch {
      issues.push(label + "malformed or ambiguous encoded job");
    }
  }
  const summary = "Read-only job_json audit. Rows " + rows.length + ". Caps " +
    Object.entries(counts).map(([key, count]) => key + " " + count).join(", ") + ".";
  return { summary, issues };
}
