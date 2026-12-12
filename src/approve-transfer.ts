// Standalone operator utility. Input must come from a trusted reviewer.
import { readFileSync } from "node:fs";
import { issueReference } from "./local-file.js";

console.log(await issueReference(JSON.parse(readFileSync(0, "utf8"))));
