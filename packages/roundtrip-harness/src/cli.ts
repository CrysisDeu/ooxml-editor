#!/usr/bin/env node
/**
 * usage: ooxml-roundtrip <original> <saved> [--edit part#element]... [--add part]... [--remove part]... [--pasted part]... [--copy added=source]... [--no-reopen] [--json]
 * Checks every rule of docs/lossless.md. Exit 0 when no rule FAILs.
 */
import fs from "node:fs";
import { checkRoundtrip, parseEdit, type RuleResult } from "./check.js";
import { openViewer } from "./viewer.js";

export function printTable(rows: RuleResult[]): void {
  for (const r of rows) console.log(`${r.status.padEnd(4)}  ${r.id.padEnd(22)}  ${r.detail}`);
}

async function main() {
  const args = process.argv.slice(2);
  const edits = [];
  const added: string[] = [], removed: string[] = [], pasted: string[] = [];
  const copies: [string, string][] = [];
  const pos: string[] = [];
  let reopen = true, json = false;
  for (let i = 0; i < args.length; i++) {
    const a = args[i]!;
    if (a === "--edit") edits.push(parseEdit(args[++i] ?? ""));
    else if (a === "--add") added.push(args[++i] ?? "");
    else if (a === "--pasted") pasted.push(args[++i] ?? "");
    else if (a === "--copy") {
      const [n = "", src = ""] = (args[++i] ?? "").split("=");
      copies.push([n, src]);
    } else if (a === "--remove") removed.push(args[++i] ?? "");
    else if (a === "--no-reopen") reopen = false;
    else if (a === "--json") json = true;
    else pos.push(a);
  }
  if (pos.length !== 2) {
    console.error("usage: ooxml-roundtrip <original> <saved> [--edit part#element]... [--add part]... [--remove part]... [--pasted part]... [--copy added=source]... [--no-reopen] [--json]");
    process.exit(2);
  }
  const viewer = reopen ? await openViewer() : undefined;
  try {
    const rows = await checkRoundtrip(new Uint8Array(fs.readFileSync(pos[0]!)), new Uint8Array(fs.readFileSync(pos[1]!)), {
      edits,
      added,
      pasted,
      copies,
      removed,
      reopen,
      viewer,
      scratch: process.env.OOXML_SCRATCH,
    });
    if (json) console.log(JSON.stringify(rows, null, 1));
    else printTable(rows);
    process.exitCode = rows.some((r) => r.status === "FAIL") ? 1 : 0;
  } finally {
    await viewer?.close();
  }
}

if (import.meta.url === `file://${process.argv[1]}`) {
  main().catch((e) => {
    console.error(e);
    process.exit(2);
  });
}
