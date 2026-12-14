// node cli.mjs Module1.bas [--compat] > Module1-64.bas
// Converts every Declare in a VBA file and prints the result; a summary goes to stderr.
import { readFileSync } from "node:fs";
import { convert } from "./src/convert.js";

const file = process.argv.slice(2).find(a => !a.startsWith("--"));
if (!file) {
    console.error("Usage: node cli.mjs <file.bas|file.txt> [--compat]");
    process.exit(2);
}
const result = convert(readFileSync(file, "latin1"), { mode: process.argv.includes("--compat") ? "compat" : "vba7" });
process.stdout.write(result.output);
const counts = {};
for (const item of result.items) counts[item.status] = (counts[item.status] || 0) + 1;
console.error(`${result.items.length} Declare statements: ` + Object.entries(counts).map(([k, v]) => `${v} ${k}`).join(", "));
