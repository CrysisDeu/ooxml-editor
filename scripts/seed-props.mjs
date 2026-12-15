// Review 16, finding 10 (r17): the seeded editor bugs, found through the input path. Each seed is put into a scratch
// copy of this repository (never this tree), the copy is rebuilt, and the browser property test
// (apps/demo/e2e/properties.e2e.mjs: keys and selections into the app, the shell's input recorder, the editor classes,
// Save, the round-trip harness with the expected-result oracle L14) runs with OOXML_FC_RUNS (default 50) on that
// format. A seed is found when a property fails. One line per seed goes to stdout; the copy is removed at the end.
// usage: node scripts/seed-props.mjs [id-regex]     env: OOXML_CHROMIUM, TMPDIR, OOXML_FC_RUNS
import { execFileSync, spawnSync } from "node:child_process";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const only = process.argv[2] ? new RegExp(process.argv[2]) : null;
const RUNS = process.env.OOXML_FC_RUNS ?? "50";

/** [id, format, file, old, new]: the seed texts of evidence seed14.sh, seed15.sh, seed16.sh and seed16k.diff. */
const SEEDS = [
  ["T1-pptx-run-format-to-paragraph-end", "pptx", "packages/pptx-editor/src/format.ts", "to = whole || k < b.p ? len : b.o;", "to = len;"],
  ["T2-docx-format-one-char-too-far", "docx", "packages/docx-editor/src/para.ts", "return restyleRange(para, a, b, (run, rPrSrc, first) => {", "return restyleRange(para, a, Math.min(b + 1, para.text.length), (run, rPrSrc, first) => {"],
  ["T3-docx-enter-drops-style", "docx", "packages/docx-editor/src/para.ts", "const right = openP + pPr.full + opens.join(\"\")", "const right = openP + pPr.full.replace(/<w:pStyle [^>]*\\/>/, \"\") + opens.join(\"\")"],
  ["K1-pptx-bold-writes-italic", "pptx", "packages/pptx-editor/src/format.ts", 'if (f.kind === "b" || f.kind === "i") p.open = setAttr(p.open, f.kind, f.on ? "1" : "0");', 'if (f.kind === "b" || f.kind === "i") p.open = setAttr(p.open, f.kind === "b" ? "i" : f.kind, f.on ? "1" : "0");'],
  ["K2-pptx-format-range-widens-after-typing", "pptx", "packages/pptx-editor/src/fmt-ranges.ts", "if (ep === p && eo !== BIG) eo = eo >= end ? eo + delta : touches ? newEnd : eo;", "if (ep === p && eo !== BIG) eo = BIG;"],
  ["K3-docx-bold-writes-italic", "docx", "packages/docx-editor/src/para.ts", "return on ? `<${prop}/>` : `<${prop} w:val=\"0\"/>`;", "return on ? `<${prop === \"w:b\" ? \"w:i\" : prop}/>` : `<${prop} w:val=\"0\"/>`;"],
  ["K4-docx-format-range-moves-one-too-far", "docx", "packages/docx-editor/src/story.ts", "a = a > end ? a + delta : touches && a >= pre ? pre : a;", "a = a > end ? a + delta + 1 : touches && a >= pre ? pre : a;"],
  ["K8-docx-format-on-writes-nothing", "docx", "packages/docx-editor/src/para.ts", 'const want = on ? (explicit === null && inherited(Math.max(a, first)) ? "" : propElement(prop, true))', 'const want = on ? (explicit === null ? "" : propElement(prop, true))'],
  ["K9-docx-type-takes-next-run", "docx", "packages/docx-editor/src/para.ts", "const s = ed.find((x) => x.off < o && o < x.off + x.len) ?? ed.find((x) => x.off + x.len === o) ?? ed.find((x) => x.off === o);", "const s = ed.find((x) => x.off < o && o < x.off + x.len) ?? ed.find((x) => x.off === o) ?? ed.find((x) => x.off + x.len === o);"],
  ["K10-pptx-enter-drops-pPr", "pptx", "packages/pptx-editor/src/txbody.ts", "const np: Para = { open: p.open, pPr: p.pPr, items: tail,", 'const np: Para = { open: p.open, pPr: "", items: tail,'],
  ["K11-pptx-br-takes-next-run", "pptx", "packages/pptx-editor/src/txbody.ts", "for (let k = i - 1; k >= 0 && !rPr; k--) rPr = p.items[k]!.rPr;", ""],
  ["K14-pptx-selection-start-one-left", "pptx", "packages/pptx-editor/src/overlay.ts", "const r = sel.getRangeAt(0);\n    return { a: this.posFromDom(r.startContainer, r.startOffset), b: this.posFromDom(r.endContainer, r.endOffset) };", "const r = sel.getRangeAt(0);\n    const q = this.posFromDom(r.startContainer, r.startOffset);\n    return { a: { p: q.p, o: Math.max(0, q.o - 1) }, b: this.posFromDom(r.endContainer, r.endOffset) };"],
  // Review 17 (evidence/seed17.mjs): a person's keys the r17 property test did not send.
  ["S1-docx-home-lands-after-first-char", "docx", "packages/docx-editor/src/editor.ts", "const p = dir < 0 ? ps[0] : ps[ps.length - 1];", "const p = dir < 0 ? (ps[1] ?? ps[0]) : ps[ps.length - 1];"],
  ["S2-docx-word-right-one-too-far", "docx", "packages/docx-editor/src/editor.ts", "return { i, o: dir > 0 ? (sorted.find((b) => b > o) ?? text.length)", "return { i, o: dir > 0 ? Math.min(text.length, (sorted.find((b) => b > o) ?? text.length) + 1)"],
  ["S3-pptx-undo-merge-2500ms", "pptx", "packages/pptx-editor/src/history.ts", "const MERGE_MS = 1000;", "const MERGE_MS = 2500;"],
  ["S4-docx-undo-merge-2500ms", "docx", "packages/docx-editor/src/editor.ts", "const MERGE_MS = 1000;", "const MERGE_MS = 2500;"],
  ["S5-pptx-typed-x-eaten", "pptx", "packages/pptx-editor/src/txbody.ts", "pos = insertInline(body, pos, line);", "pos = insertInline(body, pos, line === \"x\" ? \"\" : line);"],
  ["S6-docx-right-skips-space", "docx", "packages/docx-editor/src/para.ts", "if (dir > 0) return b.find((x) => x > o) ?? text.length;", "if (dir > 0) return b.find((x) => x > o + (text[o] === \" \" ? 1 : 0)) ?? text.length;"],
  ["S7-docx-ctrl-backspace-one-more", "docx", "packages/docx-editor/src/editor.ts", "const to = word ? this.horizontal(back ? -1 : 1, true).o : nextBoundary(text, o, back ? -1 : 1);", "const to = word ? Math.max(0, this.horizontal(back ? -1 : 1, true).o - (back ? 1 : 0)) : nextBoundary(text, o, back ? -1 : 1);"],
  ["S8-pptx-format-one-char-short", "pptx", "packages/pptx-editor/src/format.ts", "const from = whole || k > a.p ? 0 : a.o, to = whole || k < b.p ? len : b.o;", "const from = whole || k > a.p ? 0 : a.o, to = whole || k < b.p ? len : Math.max(from, b.o - 1);"],
];

const wt = fs.mkdtempSync(path.join(process.env.TMPDIR ?? os.tmpdir(), "seed-props-"));
const sh = (cmd, args, cwd = wt) => execFileSync(cmd, args, { cwd, stdio: ["ignore", "pipe", "pipe"], encoding: "utf8", maxBuffer: 1 << 28 });
const build = (pkg) => {
  sh("npx", ["tsc", "-b", `packages/${pkg}`]);
  sh("npx", ["tsc", "-p", "apps/demo"]);
  sh("npm", ["run", "build", "-w", "apps/demo"]);
};
try {
  // The copy keeps node_modules (workspace links are relative) and leaves .git behind.
  for (const e of fs.readdirSync(root)) if (e !== ".git") fs.cpSync(path.join(root, e), path.join(wt, e), { recursive: true, verbatimSymlinks: true });
  for (const [id, fmt, file, old, neu] of SEEDS) {
    if (only && !only.test(id)) continue;
    const f = path.join(wt, file);
    const src = fs.readFileSync(f, "utf8");
    if (src.split(old).length !== 2) {
      console.log(`${id}: SEED TEXT NOT FOUND ONCE in ${file}`);
      continue;
    }
    const pkg = file.split("/")[1];
    const start = Date.now();
    try {
      fs.writeFileSync(f, src.replace(old, neu));
      build(pkg);
      const r = spawnSync("node", ["--test", "--test-concurrency=1", "e2e/properties.e2e.mjs"], { cwd: path.join(wt, "apps/demo"), env: { ...process.env, OOXML_FC_RUNS: RUNS, OOXML_PROPS_ONLY: fmt }, encoding: "utf8", maxBuffer: 1 << 28, timeout: 3_600_000 });
      const out = `${r.stdout}\n${r.stderr}`;
      const why = (out.match(/L\d+ [a-z-]+: [^\n]{0,160}/) ?? out.match(/AssertionError[^\n]{0,160}/) ?? [""])[0];
      console.log(`${id} runs=${RUNS} ${r.status === 0 ? "NOT FOUND" : "FOUND"} ${Math.round((Date.now() - start) / 1000)}s pass=${(out.match(/^✔/gm) ?? []).length} fail=${(out.match(/^✖/gm) ?? []).length} ${why}`);
    } catch (e) {
      console.log(`${id}: BUILD FAILED ${String(e.stderr ?? e.message).slice(0, 300)}`);
    } finally {
      fs.writeFileSync(f, src);
    }
    build(pkg);
  }
} finally {
  fs.rmSync(wt, { recursive: true, force: true });
}
