#!/usr/bin/env node
/**
 * Prove the save layer on a whole corpus and write a results table.
 *
 * usage: ooxml-run-all --out <dir outside the repo> [--private <dir>] [--cvr <dir>]
 *                      [--upstream <dir>]... [--no-reopen-for docx,xlsx]
 *
 * For every sample: save with no edit; for PPTX also edit one <a:t>.
 * For --cvr: check each <name>.cvr-edited.pptx against <private>/<name>.pptx.
 * Private samples are reported by code (P1, P2, ...) in sorted file order,
 * so no private file name reaches the table.
 */
import fs from "node:fs";
import path from "node:path";
import { openPackage } from "@ooxml-editor/opc-patch";
import { checkRoundtrip, parseEdit, type RuleResult } from "./check.js";
import { openViewer } from "./viewer.js";
import { editFirstAt } from "./resave.js";

interface Row {
  sample: string;
  kind: string;
  mode: string;
  results: RuleResult[];
}

const OFFICE = /\.(pptx|docx|xlsx)$/i;

async function main() {
  const args = process.argv.slice(2);
  const opt = (k: string) => {
    const i = args.indexOf(k);
    return i >= 0 ? args[i + 1] : undefined;
  };
  const out = opt("--out");
  if (!out) throw new Error("--out is required");
  const repo = path.resolve(path.dirname(new URL(import.meta.url).pathname), "../../../..");
  if (path.resolve(out).startsWith(repo + path.sep)) throw new Error("--out must be outside the repository");
  fs.mkdirSync(out, { recursive: true });
  const scratch = path.join(out, "scratch");
  fs.mkdirSync(scratch, { recursive: true });
  const priv = opt("--private");
  const cvr = opt("--cvr");
  const upstream = args.flatMap((a, i) => (a === "--upstream" ? [args[i + 1]!] : []));
  const reopenSkip = new Set((opt("--no-reopen-for") ?? "").split(",").filter(Boolean));

  const samples: { label: string; file: string; kind: string }[] = [];
  if (priv) {
    const fsPriv = fs.readdirSync(priv).filter((f) => OFFICE.test(f)).sort();
    fsPriv.forEach((f, i) => samples.push({ label: `P${i + 1}`, file: path.join(priv, f), kind: "private" }));
  }
  for (const dir of upstream) for (const f of fs.readdirSync(dir).filter((f) => OFFICE.test(f)).sort()) samples.push({ label: f, file: path.join(dir, f), kind: "upstream" });

  const viewer = await openViewer();
  const rows: Row[] = [];
  const run = async (sample: string, kind: string, mode: string, orig: Uint8Array, saved: Uint8Array, edits: string[], ext: string) => {
    const reopen = !reopenSkip.has(ext);
    const results = await checkRoundtrip(orig, saved, { edits: edits.map(parseEdit), reopen, viewer, scratch });
    rows.push({ sample, kind, mode, results });
    const fails = results.filter((r) => r.status === "FAIL").map((r) => r.id.split(" ")[0]);
    process.stderr.write(`${sample} ${mode}: ${fails.length ? "FAIL " + fails.join(",") : "ok"}\n`);
  };
  try {
    for (const s of args.includes("--only-cvr") ? [] : samples) {
      const ext = path.extname(s.file).slice(1).toLowerCase();
      const orig = new Uint8Array(fs.readFileSync(s.file));
      const p0 = await openPackage(orig);
      const saved = await p0.save();
      await run(s.label, s.kind, "unedited", orig, saved, [], ext);
      if (ext === "pptx") {
        const p1 = await openPackage(orig);
        const decl = await editFirstAt(p1);
        const edited = await p1.save();
        if (s.kind === "upstream") fs.writeFileSync(path.join(out, s.label.replace(/\.pptx$/, ".edit-at.pptx")), edited);
        await run(s.label, s.kind, `edit ${decl.split("/").pop()}`, orig, edited, [decl], ext);
      }
    }
    if (cvr && priv) {
      const codes = new Map(samples.filter((s) => s.kind === "private").map((s) => [path.basename(s.file), s.label]));
      for (const f of fs.readdirSync(cvr).filter((f) => f.endsWith(".cvr-edited.pptx")).sort()) {
        const base = f.replace(".cvr-edited.pptx", ".pptx");
        const code = codes.get(base);
        if (!code) continue;
        // Declared as generously as possible: any change inside one shape of slide 1 is allowed.
        await run(code, "cvr", "CVR save (declared slide1.xml#p:sp)", new Uint8Array(fs.readFileSync(path.join(priv, base))), new Uint8Array(fs.readFileSync(path.join(cvr, f))), ["ppt/slides/slide1.xml#p:sp"], "pptx");
      }
    }
  } finally {
    await viewer.close();
    fs.rmSync(scratch, { recursive: true, force: true });
  }
  fs.writeFileSync(path.join(out, args.includes("--only-cvr") ? "results-cvr.json" : "results.json"), JSON.stringify(rows, null, 1));
  const ids = rows[0]?.results.map((r) => r.id.split(" ")[0]) ?? [];
  const md = [
    `| sample | mode | ${ids.join(" | ")} |`,
    `|---|---|${ids.map(() => "---").join("|")}|`,
    ...rows.map((r) => `| ${r.sample} | ${r.mode} | ${r.results.map((x) => (x.status === "N/A" ? "n/a" : x.status)).join(" | ")} |`),
  ].join("\n");
  fs.writeFileSync(path.join(out, args.includes("--only-cvr") ? "results-cvr.md" : "results.md"), md + "\n");
  const fails = rows.filter((r) => r.kind !== "cvr" && r.results.some((x) => x.status === "FAIL"));
  process.stderr.write(`${rows.length} runs, ${fails.length} non-CVR runs with a FAIL\n`);
}

main().catch((e) => {
  console.error(e);
  process.exit(1);
});
