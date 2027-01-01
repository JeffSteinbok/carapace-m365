import { parseM365Features } from "@carapace/m365-graph-auth";
import { DEFAULT_DIRECT_TOKEN_STATE_PATH } from "../src/direct-token-state.js";
import type { PluginTool, HostToolContext } from "carapace-plugin-sdk";

// Explicit grants for the handler suites. Routing tests use the unmodified
// factories and their own named accounts.
export function fixture(config: Record<string, unknown>, callers = ["test"]) {
  const { accounts = {}, ...settings } = config;
  const env = process.env;
  const broker = settings.tokenBrokerUrl || env.M365_TOKEN_BROKER_URL;
  const auth = broker ? {
    tokenBrokerUrl: broker, tokenBrokerSecret: env.M365_TOKEN_BROKER_SECRET,
  } : {
    clientId: env.M365_CLIENT_ID, clientSecret: env.M365_CLIENT_SECRET,
    refreshToken: env.M365_REFRESH_TOKEN,
    directTokenStatePath: env.M365_DIRECT_TOKEN_STATE_PATH || DEFAULT_DIRECT_TOKEN_STATE_PATH,
  };
  const calendar = { read: ["*"], write: ["*"] };
  return { accounts: {
    primary: {
      ...auth, features: parseM365Features(env.M365_FEATURES || undefined),
      agents: Object.fromEntries(callers.map(id => [id, ["*"]])),
      access: { calendars: { personal: calendar, family: calendar } },
      maskPrivateFamilyEvents: false,
      ...settings,
      optionalTools: [...(settings.optionalTools as string[] ?? []), "m365_calendars_create_meeting"],
    },
    ...accounts as object,
  } };
}

export function bindTestCaller(factory: unknown) {
  const tool = factory as PluginTool & ((ctx: HostToolContext) => PluginTool | null);
  const bound = tool({ agentId: "test" });
  if (bound) tool.execute = bound.execute;
  return tool;
}
