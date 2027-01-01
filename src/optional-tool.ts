import { Type, type Static, type TObject } from "@sinclair/typebox";
import { Value } from "@sinclair/typebox/value";
import { isM365FeatureEnabled, type M365Feature } from "@carapace/m365-graph-auth";
import { getGraphAccessToken, type OutlookCalendarConfig } from "./handlers.js";

export const id = Type.String({ pattern: "^(?!\\.{1,2}$)[^\\s\\x00-\\x1f\\x7f]+$", maxLength: 2048 });
export const text = Type.String({ pattern: "^(?=.*\\S)[^\\x00-\\x1f\\x7f]+$", maxLength: 512 });
export const limit = Type.Optional(Type.Integer({ minimum: 1, maximum: 1000, description: "Maximum results (default 20)." }));

export type ToolScopes = readonly M365Feature[] | { oneOf: readonly M365Feature[] };

// Discovery is available to both read-only and create-only OneNote accounts.
// Select once from local policy. Never try another grant on an auth failure.
export function toolScopes(required: ToolScopes, features: string[]) {
  const enabled = (scope: M365Feature) => isM365FeatureEnabled(features, scope);
  if ("oneOf" in required) {
    const scope = required.oneOf.find(enabled);
    return scope && [scope];
  }
  return required.every(enabled) ? required : undefined;
}

// Keep the local feature checks and actual token request together. No token
// lookup until the operation has validated its arguments, including on hosts
// that invoke execute directly without checking the published schema.
export function optionalTool<N extends string, T extends TObject>(
  name: N, label: string, description: string, scopes: ToolScopes, parameters: T,
  execute: (params: Static<T>, token: () => Promise<string>, config: OutlookCalendarConfig) => Promise<unknown>,
  policy: { calendar?: "read" | "write"; cancellation?: boolean } = {},
) {
  return {
    name, label, description, scopes, parameters, policy,
    run(params: unknown, config: OutlookCalendarConfig) {
      if (!Value.Check(parameters, params)) throw new Error("Missing or invalid tool arguments. Check the tool schema.");
      const selected = toolScopes(scopes, config.features);
      if (!selected) throw new Error("Tool unavailable for this Microsoft 365 account");
      return execute(params, () => getGraphAccessToken(config, selected), config);
    },
  };
}
