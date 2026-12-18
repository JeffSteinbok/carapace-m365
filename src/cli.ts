import type { TObject } from "@sinclair/typebox";
import { Value } from "@sinclair/typebox/value";
import type { PluginTool } from "carapace-plugin-sdk";

function cliParams(schema: TObject, input: Record<string, unknown>) {
  const params = { ...input };
  for (const [name, raw] of Object.entries(input)) {
    const field = schema.properties[name];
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
    } else if ((field.type === "object" || field.type === "array") && typeof raw === "string") {
      try {
        params[name] = JSON.parse(raw);
      } catch {
        throw new Error(`${name} must be a valid JSON ${field.type}`);
      }
    }
    if (!Value.Check(field, params[name])) throw new Error(`Invalid value for ${name}`);
  }
  return params;
}

// SDK 3.4 builds CLI tools with no host context and calls execute("cli", params).
// Preserve the factory's static metadata and leave host invocations untouched.
export function withCliParams(factory: unknown) {
  if (typeof factory !== "function") return factory;
  return new Proxy(factory, {
    apply(target, receiver, args) {
      const tool: PluginTool = Reflect.apply(target, receiver, args);
      if (args[0] !== undefined) return tool;
      return {
        ...tool,
        execute(id, input, ...rest) {
          const params = id === "cli"
            ? cliParams(tool.parameters as TObject, input as Record<string, unknown>)
            : input;
          return tool.execute(id, params, ...rest);
        },
      } satisfies PluginTool;
    },
  });
}
