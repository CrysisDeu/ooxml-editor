#!/usr/bin/env node
/**
 * Re-check the saves an e2e run kept: node e2e/recheck.mjs <OOXML_E2E_OUT> [--reopen]
 * Reads results.json, runs the round-trip harness on every saves/<n>.before.xlsx ->
 * .after.xlsx pair with the declaration the editor made, and prints one line per save.
 * Without --reopen only L1-L7, L11, L12 run (no LibreOffice, no browser).
 */
import fs from "node:fs";
import path from "node:path";
import { checkRoundtrip, parseEdit } from "@ooxml-editor/roundtrip-harness/dist/src/check.js";
import { openViewer } from "@ooxml-editor/roundtrip-harness/dist/src/viewer.js";
import { knownGap } from "../dist/test/gaps.js";

const dir = process.argv[2];
if (!dir) {
  console.error("usage: node e2e/recheck.mjs <dir> [--reopen]");
  process.exit(2);
}
const reopen = process.argv.includes("--reopen");
const results = JSON.parse(fs.readFileSync(path.join(dir, "results.json"), "utf-8"));
const viewer = reopen ? await openViewer() : undefined;
let bad = 0;
for (const s of results.saves) {
  const before = new Uint8Array(fs.readFileSync(path.join(dir, `${s.file}.before.xlsx`)));
  const after = new Uint8Array(fs.readFileSync(path.join(dir, `${s.file}.after.xlsx`)));
  const rows = await checkRoundtrip(before, after, { edits: s.editSet.map(parseEdit), added: s.added, removed: s.removed, reopen, viewer, soffice: process.env.OOXML_SOFFICE ?? "/usr/local/bin/soffice", scratch: process.env.OOXML_SCRATCH ?? "/tmp/ooxml-scratch" });
  const fails = rows.filter((r) => r.status === "FAIL");
  const gap = fails.length ? await knownGap(before, after, rows) : null;
  if (fails.length && !gap) bad++;
  console.log(`${fails.length ? (gap ? "GAP " : "FAIL") : "PASS"}  ${s.file}  ${rows.map((r) => `${r.id.split(" ")[0]}=${r.status}`).join(" ")}${gap ? `  (${gap})` : ""}`);
}
await viewer?.close();
console.log(`${results.saves.length - bad}/${results.saves.length} saves pass (known L11 gaps counted as pass)`);
process.exit(bad ? 1 : 0);
