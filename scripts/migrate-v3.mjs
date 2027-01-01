import { readFileSync } from "node:fs";
import { migrationReport } from "../dist/migration.js";

function load(path) {
  const data = JSON.parse(readFileSync(path, "utf8"));
  if (data && typeof data === "object" && "plugins" in data) {
    const entry = data.plugins?.entries?.m365;
    if (!entry?.config || entry.enabled === false) throw new Error();
    return entry.config;
  }
  return data;
}

const [old, alias, proposed, inventory, ...extra] = process.argv.slice(2);
if (!old || !alias || extra.length) {
  console.error("Usage: npm run migrate:v3 -- OLD.json PRIMARY_ALIAS [PROPOSED.json|-] [INVENTORY.json]");
  process.exitCode = 1;
} else {
  try {
    const report = migrationReport(load(old), alias, proposed && proposed !== "-" ? load(proposed) : undefined,
      inventory ? load(inventory) : undefined);
    console.log(JSON.stringify(report, null, 2));
    if (report.requiresReview) process.exitCode = 2;
  } catch (error) {
    // JSON parse errors, URLs, filesystem and OAuth errors may contain data.
    const message = error instanceof Error ? error.message : "";
    console.error(/^(config\.[\w.-]+:|Unrestricted v2|Ambiguous v2|Incomplete v2|Shared v2|Primary alias|Invalid agent list|Unsupported v2)/.test(message)
      ? message : "Migration blocked. Check v2 inputs, auth, explicit features and paths. See docs/MIGRATION.md.");
    process.exitCode = 1;
  }
}
