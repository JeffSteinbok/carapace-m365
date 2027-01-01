// SDK 3.4 generates both consumers from the same export. Give only the
// standalone executable the operator entry. Fail closed on generator drift.
import { readFileSync, writeFileSync } from "node:fs";
const path = new URL("../dist/bin/m365.js", import.meta.url);
const script = readFileSync(path, "utf8");
const marker = 'import { createEntry } from "../plugin.js";';
if (!script.includes(marker)) throw new Error("Review generated CLI entry before building");
writeFileSync(path, script.replace(marker, 'import { createCliEntry as createEntry } from "../plugin.js";'));
