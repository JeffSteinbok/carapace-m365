import { isDeepStrictEqual } from "node:util";
import { deriveAllowedGraphScopes, parseM365Features } from "@carapace/m365-graph-auth";
import { assertAlias, validateAccounts, type Account, type Accounts } from "./accounts.js";
import { deniedPaths } from "./onedrive.js";
import { operationGrant, TOOL_REQUIRED_FEATURE } from "./policy.js";

type Legacy = Omit<Account, "agents" | "features"> & {
  agents?: string[];
  features?: string[];
  accountAlias?: string;
  localFileRoots?: string[];
};
type V2 = Legacy & { defaultAgents?: string[]; accounts?: Record<string, Legacy> };
type Inventory = {
  agents?: string[];
  jobs?: Record<string, string>;
  mailStorePath?: string;
  brokerFeatures?: Record<string, string[]>;
};
const sensitive = ["tokenBrokerSecret", "refreshToken", "clientSecret"] as const;
const meeting = "m365_calendars_create_meeting";
const names = Object.keys(TOOL_REQUIRED_FEATURE).sort();

function ids(values: unknown, path: string): string[] {
  if (!Array.isArray(values) || values.some(id => typeof id !== "string" || !/^[A-Za-z0-9_-]+$/.test(id))) {
    throw new Error(`Invalid agent list at ${path}`);
  }
  return [...new Set<string>(values)];
}

// Construct the policy projection without carrying any legacy credential
// values into the generated configuration. Operators reconnect secrets.
function convert(account: Legacy, agents: string[], alias: string, primary: boolean): Account {
  const {
    accountAlias, localFileRoots, agents: oldIds, features: raw, optionalTools = [],
    tokenBrokerSecret, refreshToken, clientSecret, ...settings
  } = account;
  if (account.toolAgents || account.mailStorePath || optionalTools.includes(meeting) ||
      (!primary && (!Array.isArray(raw) || !account.tokenBrokerUrl || !tokenBrokerSecret))) {
    throw new Error(`Unsupported v2 fields or incomplete broker at ${alias}`);
  }
  if (!Array.isArray(raw)) throw new Error("Unsupported v2 implicit features. Specify the effective v2 features.");
  const features = parseM365Features(raw);
  const result: Account = {
    ...settings, features, maskPrivateFamilyEvents: account.maskPrivateFamilyEvents ?? false,
    optionalTools: primary && features.includes("Calendars.ReadWrite") ? [...optionalTools, meeting] : optionalTools,
    agents: Object.fromEntries(agents.map(agent => [agent, [...features]])),
  };
  if (!result.access && features.includes("Calendars.ReadWrite") && agents.length) {
    const grants = agents.map(agent => ({ agent }));
    const calendar = { read: grants, write: grants };
    result.access = { calendars: { personal: calendar, family: calendar } };
  }
  for (const key of sensitive) {
    if (account[key] !== undefined) result[key] = `<restore-${alias}-${key}>`;
  }
  return result;
}

function available(account: Account | undefined, agent: string) {
  if (!account) return [];
  const exclusions = deniedPaths(account);
  const driveRootDenied = exclusions.includes("");
  return names.filter(name => {
    if (!operationGrant(account, agent, name, "plugin")) return false;
    if (name === "m365_mail_save_attachments") return !!account.attachmentSaveDirectory;
    if (driveRootDenied && name.startsWith("m365_files_")) return false;
    if (name === "m365_files_download") return !!account.localTransfers?.downloadRoot;
    if (name === "m365_files_upload" && (!account.localTransfers?.uploadRoot || !account.localTransfers.approvalDirectory)) return false;
    if (TOOL_REQUIRED_FEATURE[name as keyof typeof TOOL_REQUIRED_FEATURE] === "Files.ReadWrite" && exclusions.length) return false;
    if (["m365_calendars_delete_event", "m365_calendars_cancel"].includes(name) && !account.allowCalendarDeletion) return false;
    if (name.startsWith("m365_calendars_")) {
      const read = ["fetch", "query_events", "instances", "free_busy"].some(op => name === "m365_calendars_" + op);
      if (!account.access) return read;
      const calendars = account.access.calendars;
      const byEventId = ["m365_calendars_update_event", "m365_calendars_delete_event"].includes(name);
      const roles = name === meeting ? [calendars.personal] : byEventId
        ? Object.values(calendars) : [calendars.personal, calendars.family];
      // A sender condition may be satisfied at runtime. Show potentially
      // available operations, including those requiring owner approval.
      return roles.some(role => role?.[read ? "read" : "write"]?.some(grant => {
        if (grant === "*" || grant.agent === undefined) return true;
        const values = Array.isArray(grant.agent) ? grant.agent : [grant.agent];
        return values.includes(agent) || values.includes("*");
      }));
    }
    return true;
  });
}

const difference = (a: string[], b: string[]) => a.filter(value => !b.includes(value));

export function migrationReport(old: V2, primary: string, candidate?: unknown, inventory: Inventory = {}) {
  assertAlias(primary);
  if (!old || typeof old !== "object" || Array.isArray(old)) throw new Error("Expected v2 config");
  const { accounts, defaultAgents, ...root } = old;
  if (root.agents || (accounts !== undefined && (!accounts || Array.isArray(accounts) || typeof accounts !== "object"))) {
    throw new Error("Expected a v2 plugin configuration");
  }
  if (!inventory || Array.isArray(inventory) || typeof inventory !== "object" ||
      Object.keys(inventory).some(key => !["agents", "jobs", "mailStorePath", "brokerFeatures"].includes(key))) {
    throw new Error("Invalid agent list or inventory");
  }
  const roster = ids(inventory.agents ?? [], "inventory.agents");
  const jobs = Object.entries(inventory.jobs ?? {});
  const jobAgents = ids(jobs.map(([, agent]) => agent), "inventory.jobs");
  const unbounded = defaultAgents === undefined && accounts === undefined;
  if (unbounded && !roster.length) throw new Error("Unrestricted v2 primary requires a complete inventory.agents list");
  const assigned = ids(defaultAgents ?? (unbounded ? roster : []), "defaultAgents");
  const before: Accounts = {};
  if (assigned.length || Object.keys(root).length) {
    before[primary] = convert(root, assigned, primary, true);
    if (inventory.mailStorePath) before[primary].mailStorePath = inventory.mailStorePath;
  }
  const seen = new Set(assigned);
  const credentials = new Set<unknown>();
  const entries: [string, Legacy][] = [[primary, root], ...Object.entries(accounts ?? {})];
  for (const [alias, account] of entries) {
    assertAlias(alias);
    if (account.tokenBrokerSecret) {
      const key = typeof account.tokenBrokerSecret === "string" ? account.tokenBrokerSecret.trim() : JSON.stringify(account.tokenBrokerSecret);
      if (credentials.has(key)) throw new Error("Shared v2 broker secret. Resolve before migration.");
      credentials.add(key);
    }
    if (account === root) continue;
    if (Object.hasOwn(before, alias)) throw new Error("Primary alias conflicts with an additional account");
    const agents = ids(account.agents, "accounts." + alias + ".agents");
    for (const id of agents) {
      if (seen.has(id)) throw new Error("Ambiguous v2 agent assignment. Resolve before migration.");
      seen.add(id);
    }
    before[alias] = convert(account, agents, alias, false);
  }
  const template = { accounts: before };
  validateAccounts(template);
  const next = candidate === undefined ? template : candidate;
  validateAccounts(next);
  const after = next.accounts;
  const aliases = [...new Set([...Object.keys(before), ...Object.keys(after)])].sort();
  const agents = [...new Set([...seen, ...roster, ...jobAgents, ...Object.values(after).flatMap(a => Object.keys(a.agents ?? {}))])].sort();
  if (unbounded && agents.some(id => !seen.has(id))) throw new Error("Incomplete v2 agent inventory");
  const rows = agents.flatMap(agent => aliases.map(alias => {
    const from = available(before[alias], agent);
    const to = available(after[alias], agent);
    return { agent, alias, jobs: jobs.filter(([, id]) => id === agent).map(([job]) => job),
      before: from, after: to, added: difference(to, from), removed: difference(from, to) };
  }));
  if (inventory.brokerFeatures && Object.keys(inventory.brokerFeatures).some(
    alias => !Object.hasOwn(after, alias) || !after[alias].tokenBrokerUrl)) {
    throw new Error("Unknown broker alias in inventory");
  }
  const review = aliases.map(alias => {
    const a = before[alias], b = after[alias];
    const scopes = (account?: Account) => deriveAllowedGraphScopes(account?.features ?? []);
    const fields = new Set([...Object.keys(a ?? {}), ...Object.keys(b ?? {})]);
    const changed = [...fields].filter(key => !sensitive.some(field => field === key) &&
      !isDeepStrictEqual(a?.[key as keyof Account], b?.[key as keyof Account]));
    const broker = inventory.brokerFeatures?.[alias];
    const brokerScopes = broker ? deriveAllowedGraphScopes(broker) : [];
    const brokerDiff = inventory.brokerFeatures && b?.tokenBrokerUrl ? {
      missing: difference(scopes(b), brokerScopes), excess: difference(brokerScopes, scopes(b)),
    } : undefined;
    if (brokerDiff && (!broker || brokerDiff.missing.length || brokerDiff.excess.length)) changed.push("brokerFeatures");
    return { alias, changed, brokerDiff, wildcardAgents: Object.keys(b?.agents ?? {}).filter(id => b.agents![id].includes("*")),
      brokerFeatures: b?.tokenBrokerUrl ? b.features : undefined, allowedScopes: scopes(b),
      addedScopes: difference(scopes(b), scopes(a)), removedScopes: difference(scopes(a), scopes(b)) };
  });
  // The v2 primary could update arbitrary event parents in the absence
  // of ACLs. Named grants cannot enumerate unknown calendars automatically.
  const verifyCalendars = entries.filter(([, account]) =>
    !account.access && account.features && parseM365Features(account.features).includes("Calendars.ReadWrite")
  ).map(([alias]) => alias);
  return { template, rows, review, verifyCalendars,
    requiresReview: unbounded || !!verifyCalendars.length || review.some(item => item.changed.length > 0),
    limitations: "Potential plugin access only. Verify host filters, sender groups, approvals, jobs, broker routes, secrets, paths, consent and environment separately." };
}
