import { existsSync, realpathSync, statSync } from "node:fs";
import { basename, dirname, isAbsolute, join, resolve } from "node:path";
import { Type, type Static } from "@sinclair/typebox";
import { Value } from "@sinclair/typebox/value";
import { secretInputSchema, type ResolvedPluginConfig } from "carapace-plugin-sdk";
import { M365_FEATURES, validateBrokerUrl } from "@carapace/m365-graph-auth";
import { inboxRuleAccess } from "./inbox-rules.js";
import { mailSignatureSchema } from "./mail-signature.js";
import { optionalNames, TOOL_REQUIRED_FEATURE, type Mode } from "./policy.js";

const privateRoot = (description: string) => Type.Optional(Type.String({ minLength: 1, description }));
export const mailAttachmentAccess = Type.Object({
  agent: Type.String({ minLength: 1 }),
  actions: Type.Array(Type.Union([Type.Literal("draft"), Type.Literal("send")]), { minItems: 1, uniqueItems: true }),
  directories: Type.Array(Type.String({ minLength: 1 }), { minItems: 1, uniqueItems: true }),
  senderGroup: Type.Optional(Type.String({ minLength: 1 })),
  sessionKey: Type.Optional(Type.String({ minLength: 1 })),
}, {
  additionalProperties: false,
  description: "Allow one agent to attach reports by absolute path for the selected mail actions, without per-file approval.",
});

const fileSourceConfig = {
  mailSignature: Type.Optional(mailSignatureSchema),
  mailAttachmentAccess: Type.Optional(mailAttachmentAccess),
  localTransfers: Type.Optional(Type.Object({
    draftRoot: privateRoot("Private absolute directory enabling approved draft attachments."),
    sendRoot: privateRoot("Private absolute directory enabling approved sent attachments."),
    uploadRoot: privateRoot("Private absolute directory enabling approved OneDrive uploads."),
    downloadRoot: privateRoot("Private OneDrive download directory, absolute or relative to the calling agent's workspace."),
    approvalDirectory: privateRoot("Private host-only directory of single-use outbound file references."),
  }, { additionalProperties: false })),
};
export const accountAlias = Type.String({
  pattern: "^[A-Za-z][A-Za-z0-9_-]{0,31}$",
  description: "Public Microsoft 365 account name.",
});
const accountOptions = {
  maskPrivateFamilyEvents: Type.Optional(Type.Boolean()),
  optionalTools: Type.Optional(Type.Array(Type.String({ enum: optionalNames }), {
    uniqueItems: true,
    description: "Explicitly enable individual additional tools for this account. Their Graph features are also required. CLI accepts comma-separated names.",
  })),
  oneDriveDeniedPaths: Type.Optional(Type.Array(Type.String(), { description: "Denied OneDrive paths and descendants. Enables fail-closed reads and disables OneDrive writes." })),
  inboxRuleAccess: Type.Optional(inboxRuleAccess),
  allowCalendarDeletion: Type.Optional(Type.Boolean({
    description: "Allow this account to delete or cancel calendar events. Defaults to false.",
  })),
  attachmentSaveDirectory: Type.Optional(Type.String({
    description: "Existing private absolute directory where this account may save new Outlook attachment files.",
  })),
};

const nonblank = Type.String({ pattern: "\\S" });
const secret = Type.Optional(secretInputSchema(nonblank));
const agent = Type.String({ pattern: "^[a-zA-Z0-9_-]+$" });
const stringList = Type.Array(Type.String());
const subject = Type.Union([nonblank, Type.Array(nonblank)]);
const grants = Type.Optional(Type.Array(Type.Union([
  Type.Literal("*"),
  Type.Object({ agent: Type.Optional(subject), sender: Type.Optional(subject) },
    { additionalProperties: false, minProperties: 1 }),
])));
const calendar = Type.Object({ read: grants, write: grants }, { additionalProperties: false });
const features = Type.Array(Type.String({ enum: M365_FEATURES }), { uniqueItems: true });
const assignment = Type.Union([features, Type.Tuple([Type.Literal("*")])]);
export const accountSchema = Type.Object({
  ...accountOptions,
  ...fileSourceConfig,
  agents: Type.Optional(Type.Record(agent, assignment, { additionalProperties: false })),
  toolAgents: Type.Optional(Type.Record(Type.String(), Type.Array(agent, { uniqueItems: true }))),
  features,
  clientId: Type.Optional(nonblank),
  clientSecret: secret,
  refreshToken: secret,
  directTokenStatePath: Type.Optional(nonblank),
  tenant: Type.Optional(nonblank),
  tokenBrokerUrl: Type.Optional(nonblank),
  tokenBrokerSecret: secret,
  mailStorePath: Type.Optional(nonblank),
  personalCalendarNames: Type.Optional(stringList),
  familyCalendarNames: Type.Optional(stringList),
  familyCalendarIdHash: Type.Optional(nonblank),
  access: Type.Optional(Type.Object({
    calendars: Type.Record(Type.String({ pattern: "^(personal|family|other:.+)$" }), calendar, { additionalProperties: false }),
  }, { additionalProperties: false })),
}, { additionalProperties: false });

export const configSchema = Type.Object({
  accounts: Type.Record(accountAlias, accountSchema, { additionalProperties: false, minProperties: 1 }),
}, { additionalProperties: false });

export type Account = ResolvedPluginConfig<Static<typeof accountSchema>>;
export type Accounts = Record<string, Account>;

function invalid(path: string, reason = "invalid or legacy field"): never {
  throw new Error(`config.${path}: ${reason}. Use the v3 migration validator in docs/MIGRATION.md.`);
}

function canonical(path: string): string {
  if (existsSync(path)) return realpathSync(path);
  if (dirname(path) === path) throw new Error("Cannot resolve account path");
  return join(canonical(dirname(path)), basename(path));
}

export function assertAlias(alias: string) {
  if (!Value.Check(accountAlias, alias) || Object.hasOwn(Object.prototype, alias)) invalid("accounts", "invalid alias");
}

// Also called outside OpenClaw, where manifest validation is unavailable.
// Never interpolate field values into diagnostics.
export function validateAccounts(input: unknown, mode: Mode = "plugin"): asserts input is { accounts: Accounts } {
  if (!input || typeof input !== "object" || Array.isArray(input)) invalid("accounts");
  for (const key of Object.keys(input)) if (key !== "accounts") invalid(key);
  const accounts = (input as { accounts?: Accounts }).accounts;
  if (!accounts || typeof accounts !== "object" || Array.isArray(accounts) ||
      !Object.keys(accounts).length) invalid("accounts", "expected named accounts");
  const aliases = new Set<string>();
  const routes = new Set<string>();
  const credentials = new Set<string>();
  const paths = new Set<string>();
  const attachmentRoots = new Set<string>();
  for (const [alias, account] of Object.entries(accounts)) {
    const path = "accounts." + alias;
    assertAlias(alias);
    if (aliases.has(alias.toLowerCase())) invalid(path, "duplicate alias");
    aliases.add(alias.toLowerCase());
    if (!account || typeof account !== "object") invalid(path);
    for (const key of Object.keys(account)) if (!Object.hasOwn(accountSchema.properties, key)) invalid(path + "." + key);
    if (Array.isArray(account.agents)) invalid(path + ".agents", "replace the v2 list with an agent feature map");
    const error = Value.Errors(accountSchema, account).First();
    if (error) invalid(path + error.path.replaceAll("/", "."));
    if (account.familyCalendarIdHash !== undefined && !account.familyCalendarNames?.[0]?.trim()) {
      invalid(path + ".familyCalendarNames", "a pinned calendar requires a first family name");
    }
    const checkFeatures = (values: string[], key: string) => {
      for (const [i, value] of values.entries()) {
        if (!(M365_FEATURES as readonly string[]).includes(value)) invalid(path + "." + key + "." + i, "Unknown feature");
      }
    };
    checkFeatures(account.features, "features");
    for (const [id, values] of Object.entries(account.agents ?? {})) {
      if (mode !== "plugin" || Object.hasOwn(Object.prototype, id)) invalid(path + ".agents." + id);
      if (values.length !== 1 || values[0] !== "*") checkFeatures(values, "agents." + id);
    }
    for (const [tool, ids] of Object.entries(account.toolAgents ?? {})) {
      if (mode !== "plugin" || !Object.hasOwn(TOOL_REQUIRED_FEATURE, tool) ||
          ids.some(id => !Object.hasOwn(account.agents ?? {}, id))) invalid(path + ".toolAgents." + tool);
    }
    if (account.optionalTools?.some(name => !optionalNames.includes(name))) invalid(path + ".optionalTools");
    if (mode !== "plugin" && (account.agents || account.toolAgents || account.inboxRuleAccess || account.mailAttachmentAccess)) {
      invalid(path, "operator profiles cannot supply host identity or agent policies");
    }
    for (const field of ["directTokenStatePath", "mailStorePath", "attachmentSaveDirectory"] as const) {
      const file = account[field];
      if (!file) continue;
      if (!isAbsolute(file)) invalid(path + "." + field, "use a private absolute path");
      let keys: string[];
      try {
        const full = canonical(resolve(file));
        keys = [full.normalize().toLowerCase()];
        if (existsSync(full)) {
          const stat = statSync(full);
          keys.push(`${stat.dev}:${stat.ino}`);
        }
      } catch { invalid(path + "." + field, "unavailable path"); }
      if (keys.some(key => paths.has(key))) invalid(path + "." + field, "shared account storage");
      if (field === "attachmentSaveDirectory") attachmentRoots.add(keys[0]);
      keys.forEach(key => paths.add(key));
    }
    if (account.tokenBrokerUrl || account.tokenBrokerSecret) {
      if (!account.tokenBrokerUrl) invalid(path + ".tokenBrokerUrl");
      if (!account.tokenBrokerSecret) invalid(path + ".tokenBrokerSecret");
      if (account.directTokenStatePath || account.refreshToken || account.clientId || account.clientSecret || account.tenant) {
        invalid(path, "choose broker or direct authentication");
      }
      let route: string;
      try { route = validateBrokerUrl(account.tokenBrokerUrl).replace(/\/+$/, ""); }
      catch { invalid(path + ".tokenBrokerUrl"); }
      if (routes.has(route)) invalid(path + ".tokenBrokerUrl", "shared broker route");
      routes.add(route);
    } else if (!account.directTokenStatePath) invalid(path + ".directTokenStatePath", "direct mode requires isolated state");
    for (const field of ["refreshToken", "tokenBrokerSecret"] as const) {
      const value = account[field];
      if (!value) continue;
      const key = typeof value === "string" ? value.trim() : JSON.stringify(value);
      if (credentials.has(key)) invalid(path + "." + field, "shared credential");
      credentials.add(key);
    }
  }
  for (const root of attachmentRoots) {
    for (const file of paths) {
      if (file !== root && file.startsWith(join(root, "/"))) invalid("accounts", "attachment storage overlaps private account data");
    }
  }
}
