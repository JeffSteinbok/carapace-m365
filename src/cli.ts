import { Type, type TObject } from "@sinclair/typebox";
import { Value } from "@sinclair/typebox/value";
import type { PluginTool } from "carapace-plugin-sdk";
import { closeSync, constants, fstatSync, openSync, readFileSync } from "node:fs";
import { DEFAULT_TOKEN_BROKER_URL, parseM365Features } from "@carapace/m365-graph-auth";
import { DEFAULT_DIRECT_TOKEN_STATE_PATH } from "./direct-token-state.js";
import { assertAlias, validateAccounts, type Account, type Accounts } from "./accounts.js";

function cliParams(schema: TObject, input: Record<string, unknown>) {
  // The SDK silently discards unknown flags before invoking a tool.
  const seen = new Set<string>();
  for (const arg of process.argv.slice(2)) {
    if (!arg.startsWith("--")) continue;
    const key = arg.slice(2).split("=")[0].replaceAll("-", "_");
    if (key === "json") continue;
    if (!Object.hasOwn(schema.properties, key) || seen.has(key)) {
      throw new Error("Unknown or duplicate option. Use --help for the selected command.");
    }
    seen.add(key);
  }
  const params = { ...input };
  for (const [name, raw] of Object.entries(input)) {
    const field = schema.properties[name];
    if (field.type === "array" && Array.isArray(raw) && !raw.length && !seen.has(name)) {
      delete params[name]; // The SDK supplies [] for omitted positional arrays.
      continue;
    }
    if (field.type === "integer") {
      const value = typeof raw === "string" && /^\d+$/.test(raw) ? Number(raw) : raw;
      const min = field.minimum ?? 1;
      const max = field.maximum ?? Number.MAX_SAFE_INTEGER;
      if (typeof value !== "number" || !Number.isSafeInteger(value) || value < min || value > max) {
        throw new Error(`${name} must be an integer from ${min} to ${max}`);
      }
      params[name] = value;
    } else if (field.type === "boolean") {
      if (raw === "true" || raw === "false") params[name] = raw === "true";
      else if (typeof raw !== "boolean") throw new Error(`${name} must be true or false`);
    } else if (field.type === "array" && typeof raw === "string" && !raw.trimStart().startsWith("[")) {
      params[name] = [raw];
    } else if (typeof raw === "string" && (field.type === "object" || field.type === "array" ||
        (raw.trimStart().startsWith("[") && field.anyOf?.some((option: { type?: string }) => option.type === "array")))) {
      try {
        params[name] = JSON.parse(raw);
      } catch {
        throw new Error(`${name} must be a valid JSON ${field.type ?? "array"}`);
      }
    }
    if (!Value.Check(field, params[name])) throw new Error(`Invalid value for ${name}`);
  }
  if (!Value.Check(schema, params)) throw new Error("Missing or invalid tool arguments. Check --help.");
  return params;
}

// SDK 3.4 treats every schema property as positional, including optional
// fields. Account selection must be an explicit flag.
export function asCliTool(tool: PluginTool): PluginTool {
  return {
    ...tool,
    execute(id, input, ...rest) {
      const command = process.argv.slice(2).find(arg => !arg.startsWith("--json="));
      if (command?.replaceAll("-", "_") !== tool.name) {
        throw new Error("Unknown or disabled Microsoft 365 command. Put the full command first.");
      }
      const params = cliParams(tool.parameters as TObject, input as Record<string, unknown>);
      if (Object.hasOwn(params, "account") && !process.argv.slice(2).some(arg => /^--account(?:=|$)/.test(arg))) {
        throw new Error("Use --account to select an account.");
      }
      return tool.execute(id, params, ...rest);
    },
  };
}

export const cliSchema = Type.Object({
  cliProfile: Type.Optional(Type.String({ description: "Private operator JSON file. Select with --account." })),
  ...Object.fromEntries(["features", "optionalTools", "accountAlias", "clientId", "clientSecret", "tenant",
    "refreshToken", "directTokenStatePath", "tokenBrokerUrl", "tokenBrokerSecret", "mailStorePath",
    "personalCalendarNames", "familyCalendarNames", "familyCalendarIdHash", "oneDriveDeniedPaths", "maskPrivateFamilyEvents",
    "allowCalendarDeletion", "mailSignature", "attachmentSaveDirectory"].map(key => [key, Type.String()])),
});

function readProfile(path: string): Accounts {
  let data: unknown;
  try {
    const fd = openSync(path, constants.O_RDONLY | constants.O_NOFOLLOW | constants.O_NONBLOCK);
    try {
      const stat = fstatSync(fd);
      if (!stat.isFile() || stat.nlink !== 1 || stat.uid !== process.getuid?.() ||
          (stat.mode & 0o077) !== 0 || stat.size > 1024 * 1024) throw new Error();
      data = JSON.parse(readFileSync(fd, "utf8"));
    } finally { closeSync(fd); }
  } catch {
    throw new Error("Cannot read M365_CLI_PROFILE. Use valid JSON in an operator-owned private file (0600).");
  }
  validateAccounts(data, "profile");
  for (const account of Object.values(data.accounts)) {
    for (const value of [account.clientSecret, account.refreshToken, account.tokenBrokerSecret]) {
      if (value !== undefined && typeof value !== "string") throw new Error("CLI profiles cannot resolve OpenClaw secrets");
    }
  }
  return data.accounts;
}

export function operatorConfig(input: Record<string, unknown>) {
  const env = input as Record<string, string>;
  if (process.env.M365_CLI_PROFILE !== undefined && !env.cliProfile) {
    throw new Error("M365_CLI_PROFILE must name a private profile");
  }
  if (env.cliProfile) return { accounts: readProfile(env.cliProfile), mode: "profile" as const };
  if (["ACCOUNTS", "DEFAULT_AGENTS", "ACCESS", "AGENTS", "TOOL_AGENTS"].some(key => process.env["M365_" + key]?.trim())) {
    throw new Error("Host policy variables are unsupported. Use a private M365_CLI_PROFILE.");
  }
  // Preserve standalone single-user defaults only in the CLI entry point.
  const csv = (s?: string) => s?.split(",").map(value => value.trim()).filter(Boolean);
  const json = (s?: string) => {
    try { return s && JSON.parse(s); }
    catch { throw new Error("Invalid JSON in Microsoft 365 environment"); }
  };
  if (process.env.M365_FAMILY_CALENDAR_ID_HASH !== undefined && !env.familyCalendarIdHash) {
    throw new Error("Missing family calendar pin");
  }
  const alias = env.accountAlias ?? "primary";
  assertAlias(alias);
  const broker = env.tokenBrokerUrl || env.tokenBrokerSecret;
  const account: Account = {
    features: parseM365Features(env.features),
    optionalTools: csv(env.optionalTools),
    ...broker ? {
      tokenBrokerSecret: env.tokenBrokerSecret,
      tokenBrokerUrl: env.tokenBrokerUrl || DEFAULT_TOKEN_BROKER_URL,
    } : {
      tenant: env.tenant, clientId: env.clientId, clientSecret: env.clientSecret, refreshToken: env.refreshToken,
      directTokenStatePath: env.directTokenStatePath || DEFAULT_DIRECT_TOKEN_STATE_PATH,
    },
    personalCalendarNames: csv(env.personalCalendarNames),
    familyCalendarNames: env.familyCalendarIdHash ? env.familyCalendarNames?.split(",") : csv(env.familyCalendarNames),
    familyCalendarIdHash: env.familyCalendarIdHash,
    allowCalendarDeletion: env.allowCalendarDeletion === "true",
    maskPrivateFamilyEvents: env.maskPrivateFamilyEvents === "true",
    oneDriveDeniedPaths: json(env.oneDriveDeniedPaths),
    mailSignature: json(env.mailSignature),
    attachmentSaveDirectory: env.attachmentSaveDirectory,
    mailStorePath: env.mailStorePath,
  };
  const config = { accounts: { [alias]: account } };
  validateAccounts(config, "environment");
  return { ...config, mode: "environment" as const, showAlias: !!env.accountAlias };
}
