import { defineConfig } from "tsup";
import { definePluginConfig } from "carapace-plugin-sdk/tsup";

const base = definePluginConfig();

export default defineConfig({
  ...base,
  entry: ["src/plugin.ts", "src/migration.ts", "src/approve-transfer.ts"],
  noExternal: [...(base.noExternal as RegExp[]), "@carapace/m365-graph-auth", "@carapace/m365-mail-store"],
});
