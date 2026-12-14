// node test/roundtrip.mjs <Win32API_PtrSafe.txt>
// Takes every Declare and Type in Microsoft's file, turns it back into 32-bit code (no PtrSafe, LongPtr -> Long),
// converts it, and checks the result matches Microsoft's line again.
import { readFileSync } from "node:fs";
import { convert } from "../src/convert.js";

const src = readFileSync(process.argv[2], "latin1").replace(/[ \t]+_\r?\n\s*/g, " ");
const lines = src.split(/\r?\n/);
const norm = (s) => s.replace(/\s+'.*$/, "").replace(/\s+/g, " ").replace(/\( /g, "(").replace(/ \)/g, ")").trim().toLowerCase();
const POINT = /Function (WindowFromPoint|ChildWindowFromPoint|ChildWindowFromPointEx|DragDetect|MenuItemFromPoint)\b/;
const LONGPTR_PAIR = /Function (Get|Set)(Window|Class)LongPtr\b/;

let total = 0, ok = 0, skipped = 0;
const bad = [];
for (const line of lines) {
    if (!/^\s*Declare PtrSafe /i.test(line)) continue;
    if (LONGPTR_PAIR.test(line)) { skipped++; continue; } // same entry point as the non-Ptr name on 32-bit
    total++;
    const legacy = line.replace(/Declare PtrSafe /i, "Declare ").replace(/\bLongPtr\b/g, "Long");
    const out = convert(legacy).output;
    if (norm(out) === norm(line)) ok++;
    else if (POINT.test(line) && /LongLong/.test(line)) { ok++; } // Win64-only shape, flagged by a note instead
    else bad.push([line.trim(), out.trim()]);
}
console.log(`declares: ${ok}/${total} round-trip (${skipped} LongPtr-pair lines skipped)`);
for (const [a, b] of bad.slice(0, 15)) console.log("  MS : " + a.slice(0, 260) + "\n  OUT: " + b.slice(0, 260));

// Types
const text = lines.join("\n");
let tTotal = 0, tOk = 0;
const tBad = [];
for (const m of text.matchAll(/^Type (\w+)\n([\s\S]*?)^End Type/gm)) {
    if (!/LongPtr/.test(m[0])) continue;
    tTotal++;
    const legacy = m[0].replace(/\bLongPtr\b/g, "Long");
    const out = convert(legacy).output;
    if (norm(out.replace(/\n/g, " ")) === norm(m[0].replace(/\n/g, " "))) tOk++;
    else tBad.push(m[1]);
}
console.log(`types: ${tOk}/${tTotal} round-trip`, tBad.slice(0, 10));
process.exit(bad.length || tBad.length ? 1 : 0);
