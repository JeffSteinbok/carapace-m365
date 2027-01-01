import type { TObject } from "@sinclair/typebox";
import { Value } from "@sinclair/typebox/value";
import type { PluginTool, HostToolContext } from "carapace-plugin-sdk";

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

// SDK 3.4 builds CLI tools with no host context and calls execute("cli", params).
// Bind host factories to the selected account, preserving static SDK metadata.
export function withCliParams(factory: unknown, describe: (agentId?: string) => string | null) {
  if (typeof factory !== "function") return factory;
  return new Proxy(factory, {
    apply(target, receiver, args) {
      const host = args[0] as HostToolContext | undefined;
      const agentId = typeof host?.agentId === "string" ? host.agentId.trim() : undefined;
      const suffix = describe(agentId);
      if (suffix === null) return null;
      // Pin identity while retaining the host's live access-group provider.
      const bound = host && { ...host, agentId, getRuntimeConfig: host.getRuntimeConfig?.bind(host) };
      const tool: PluginTool = Reflect.apply(target, receiver, [bound]);
      tool.description += suffix;
      if (host) return tool;
      return {
        ...tool,
        execute(id, input, ...rest) {
          // SDK suffix matching and its single-tool positional fallback can
          // dispatch a different command. Only an explicit --json=... can
          // precede the full command without consuming it as a flag value.
          if (id === "cli") {
            const command = process.argv.slice(2).find(arg => !arg.startsWith("--json="));
            if (command?.replaceAll("-", "_") !== tool.name) {
              throw new Error("Unknown or disabled Microsoft 365 command. Put the full command first.");
            }
          }
          const params = id === "cli"
            ? cliParams(tool.parameters as TObject, input as Record<string, unknown>)
            : input;
          return tool.execute(id, params, ...rest);
        },
      } satisfies PluginTool;
    },
  });
}
