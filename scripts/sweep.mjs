#!/usr/bin/env node
// The wide false-alarm sweep (review 5, check 3, made permanent): ordinary edits through the real editors on
// PUBLIC files outside this repo, every save checked with the harness (L1-L12, reopen on). A harness FAIL on an
// ordinary edit is a false alarm or an editor bug, so the sweep must find 0.
//
//   node scripts/sweep.mjs docx|pptx|xlsx [shard] [nshards]          the review 5 corpus
//   node scripts/sweep.mjs docx|pptx|xlsx [shard] [nshards] --r6     the review 6 corpus
//   node scripts/sweep.mjs docx|pptx|xlsx [shard] [nshards] --r7     the review 7 corpus
//   node scripts/sweep.mjs docx|pptx|xlsx [shard] [nshards] --r8     the review 8 corpus
//   node scripts/sweep.mjs docx|pptx|xlsx [shard] [nshards] --r9     the review 9 corpus
//   node scripts/sweep.mjs docx|pptx|xlsx [shard] [nshards] --r10    the review 10 corpus
//   node scripts/sweep.mjs docx|pptx|xlsx [shard] [nshards] --r11    the review 11 corpus
//   node scripts/sweep.mjs docx|pptx|xlsx [shard] [nshards] --r12    the review 12 corpus
//   node scripts/sweep.mjs xlsx [shard] [nshards] --poi              every POI .xlsx/.xlsm (OOXML_POI), with the f2 operations
//
// Needs `npm run build` first, LibreOffice (soffice) and, for docx/pptx, OOXML_CHROMIUM.
// Corpora are read in place and never copied into the repo (their licences are not vetted here).
// Nothing is assumed about where they are: a corpus whose env var is unset is skipped with a message.
//   OOXML_DOCX_CORPUS  upstream OOXML Viewer packages/docx/public/corpus
//   OOXML_PPTX_CORPUS  upstream OOXML Viewer packages/pptx/public/corpus
//   OOXML_POI          Apache POI test-data/spreadsheet (files under 60 KB, every OOXML_SWEEP_STRIDE-th, default 7;
//                      with --poi every .xlsx and .xlsm, any size, and the f2 operations after the others)
//   OOXML_R6_CORPUS    review 6's corpus (docs/reviews/r6.md "复现": POI document/slideshow/spreadsheet,
//                      python-docx, python-pptx, mammoth.js, exceljs), one folder per format: <dir>/docx, /pptx,
//                      /xlsx; files over OOXML_R6_MAX bytes (default 400 000) are left out.
//   OOXML_R7_CORPUS    review 7's corpus (docs/reviews/r7.md "复现": ClosedXML, Open XML SDK, calamine, docx4j,
//                      Apache Tika), laid out and capped as OOXML_R6_CORPUS.
//   OOXML_R8_CORPUS    review 8's corpus (docs/reviews/r8.md "复现": LibreOffice core qa files, Open-Xml-PowerTools,
//                      pandoc's tests), laid out and capped as OOXML_R6_CORPUS.
//   OOXML_R9_CORPUS    review 9's corpus (docs/reviews/r9.md: XlsxWriter, PhpSpreadsheet, PHPWord, PHPPresentation,
//                      ShapeCrawler, umya-spreadsheet, NPOI, ONLYOFFICE core, more LibreOffice qa files), the same layout.
//   OOXML_R10_CORPUS   review 10's corpus (docs/reviews/r10.md: excelize, roo, rust_xlsxwriter, IronCalc, tealeg/xlsx,
//                      docx-rs, docx2python, docxjs, dolanmiu/docx, docxtemplater, pptx-automizer), the same layout.
//   OOXML_R11_CORPUS   review 11's corpus (docs/reviews/r11.md: docling, markitdown, unstructured, officeParser, OfficeIMO,
//                      ExcelDataReader, MiniExcel, xlsx-populate, textract), the same layout.
//   OOXML_R12_CORPUS   review 12's corpus (docs/reviews/r12.md: ONLYOFFICE document-templates, Apache OpenOffice,
//                      python-docx-template, xdocreport, ruby-docx, nguyenthenguyen/docx, Aspose.Slides .NET and Java
//                      examples, libxlsxwriter, xlnt, pyexcel-xlsx), the same layout.
//   OOXML_POI_CORPUS   with --poi: every Apache POI test-data file of the format (p-docx: test-data/document,
//                      integration, openxml4j, poifs, xmldsign as <dir>/docx/<folder>__<name>; .docm included), no cap.
//   OOXML_SWEEP_ACTIONS  DOCX: only these edit kinds, comma-separated (a file too slow for all of them).
//   OOXML_SOFFICE      the LibreOffice to run (default /usr/local/bin/soffice), e.g. a wrapper with a memory cap.
//   OOXML_SWEEP_OPEN_MS  DOCX: how long a file may take to open (default 120 000).
//   OOXML_SWEEP_SKIP   file names to leave out, comma-separated. XLSX sessions run IronCalc in a worker with the
//                      browser's deadlines (review 8, finding 16), so a slow file goes on without recalculation.
// Upstream files that are also repo fixtures are left out of docx/pptx; the review 5 xlsx sweep adds the repo fixtures.
// Scratch and failing saves go to OOXML_SWEEP_OUT (default $TMPDIR/ooxml-sweep).
// OOXML_SWEEP_REOPEN=0 leaves out L8-L10 (no LibreOffice, no viewer): a quick pass, not the gate.
// Exit code 1 on any harness FAIL, editor error after open, or undo that does not return to the original bytes.
import fs from "node:fs";
import os from "node:os";
import path from "node:path";

const R = path.resolve(path.dirname(new URL(import.meta.url).pathname), "..");
const argv = process.argv.slice(2);
// A review's own corpus (one folder per format); the review 6 and 7 corpora share the layout and the edit kinds.
const [only, shard = "0", nsh = "1"] = argv.filter((a) => !/^--(r([6-9]|1[0-2])|poi)$/.test(a));
const REVIEW = ["r12", "r11", "r10", "r9", "r8", "r7", "r6", "poi"].filter((r) => r !== "poi" || only !== "xlsx").find((r) => argv.includes(`--${r}`)) ?? null;
const R6 = REVIEW !== null;
// p-xlsx: every POI file, not a sample, and the f2 operations (fonts, borders, layout, sort, filter, notes).
// For docx and pptx, --poi is a review-style corpus (OOXML_POI_CORPUS/<fmt>, p-docx); for xlsx it is OOXML_POI itself.
const POI_ALL = only === "xlsx" && argv.includes("--poi");
if (!["docx", "pptx", "xlsx"].includes(only)) {
  console.error("usage: node scripts/sweep.mjs docx|pptx|xlsx [shard] [nshards] [--r6|--r7|--r8|--r9|--r10|--r11|--r12|--poi]");
  process.exit(2);
}
const envName = R6 ? `OOXML_${REVIEW.toUpperCase()}_CORPUS` : only === "xlsx" ? "OOXML_POI" : `OOXML_${only.toUpperCase()}_CORPUS`;
if (!process.env[envName]) {
  console.log(`SWEEP ${only}${R6 ? ` ${REVIEW}` : ""}: skipped, ${envName} is not set (see the top of scripts/sweep.mjs)`);
  process.exit(0);
}
const CORPUS = R6 ? path.join(process.env[envName], only) : process.env[envName];
if (!fs.existsSync(CORPUS)) {
  console.error(`corpus not found: ${CORPUS} (${envName})`);
  process.exit(2);
}
const SKIP = new Set((process.env.OOXML_SWEEP_SKIP ?? "").split(",").filter(Boolean));
// --poi is the whole Apache POI test data: no size cap, and .docm with .docx.
const R6_MAX = Number(process.env.OOXML_R6_MAX ?? (REVIEW === "poi" ? Infinity : 400_000));
const EXT = REVIEW === "poi" && only === "docx" ? /\.doc[xm]$/i : new RegExp(`\\.${only}$`);
const FX = path.join(R, "packages/opc-patch/test/fixtures");
const OUT = path.join(process.env.OOXML_SWEEP_OUT ?? path.join(os.tmpdir(), "ooxml-sweep"), `${only}${R6 ? `-${REVIEW}` : POI_ALL ? "-poi" : ""}-${shard}`);
fs.mkdirSync(OUT + "/lo", { recursive: true });
const pick = (_, i) => i % Number(nsh) === Number(shard);
/** The format's files: a PPTX sweep also takes macro-enabled decks (.pptm, Apache POI has three). */
const ofFormat = (x) => (only === "pptx" ? /\.(pptx|pptm)$/i.test(x) : x.endsWith("." + only));
/** The review 6 corpus: every file of the format under the size cap, minus OOXML_SWEEP_SKIP. */
const r6Files = () => fs.readdirSync(CORPUS).filter((x) => (EXT.test(x) || ofFormat(x)) && !SKIP.has(x) && !SKIP.has(x.replace(/^[^_]+__/, "")))
  .map((x) => path.join(CORPUS, x)).filter((p) => fs.statSync(p).size < R6_MAX).sort((a, b) => a.localeCompare(b)).filter(pick);

const { checkRoundtrip, parseEdit, formatEdit } = await import(R + "/packages/roundtrip-harness/dist/src/check.js");
const { openViewer } = await import(R + "/packages/roundtrip-harness/dist/src/viewer.js");
const viewer = await openViewer();
const results = [];
const say = (o) => { results.push(o); console.log(JSON.stringify(o).slice(0, 800)); };
async function check(orig, saved, edits, extra = {}) {
  const rows = await checkRoundtrip(orig, saved, { edits: edits.map(parseEdit), reopen: process.env.OOXML_SWEEP_REOPEN !== "0", viewer, scratch: OUT + "/lo", ...(process.env.OOXML_SOFFICE ? { soffice: process.env.OOXML_SOFFICE } : {}), ...extra });
  return rows.filter((r) => r.status === "FAIL").map((r) => `${r.id}: ${r.detail.slice(0, 300)}`);
}

/**
 * Wait until the editor is up, or until the page says why it is not (review 9, finding 14:
 * the status bar shows the reason within seconds; the sweep used to wait the full timeout).
 */
async function opened(page, ready, ms) {
  const h = await page.waitForFunction((src) => {
    if (new Function(`return (${src})()`)()) return "ok";
    const st = document.getElementById("status");
    return st && /\b(error|warn)\b/.test(st.className) ? st.textContent : null;
  }, ready.toString(), { timeout: ms });
  const v = await h.jsonValue();
  if (v !== "ok") throw new Error(`not opened: ${v}`);
}

if (only === "xlsx") {
  const { XlsxEditSession } = await import(R + "/packages/xlsx-editor/dist/src/session.js");
  const { WorkerEngine } = await import(R + "/packages/xlsx-editor/dist/src/engine.js");
  const { Worker } = await import("node:worker_threads");
  // The browser's engine: a worker with deadlines, so a file IronCalc takes minutes on goes on
  // without recalculation instead of stalling the shard (review 8, finding 16).
  const engine = () => new WorkerEngine({
    wasmUrl: "",
    createWorker: () => {
      const w = new Worker(new URL("./sweep-engine-worker.mjs", import.meta.url));
      const web = { postMessage: (m) => w.postMessage(m), terminate: () => void w.terminate(), onmessage: null, onerror: null };
      w.on("message", (data) => web.onmessage?.({ data }));
      w.on("error", (e) => web.onerror?.({ message: e.message }));
      return web;
    },
  });
  const stride = Number(process.env.OOXML_SWEEP_STRIDE ?? 7);
  const poi = fs.readdirSync(CORPUS).filter((x) => x.endsWith(".xlsx")).map((x) => path.join(CORPUS, x))
    .filter((p) => fs.statSync(p).size < 60_000).sort((a, b) => a.localeCompare(b)).filter((_, i) => i % stride === 0);
  const poiAll = () => fs.readdirSync(CORPUS).filter((x) => /\.xls[xm]$/i.test(x) && !SKIP.has(x)).sort((a, b) => a.localeCompare(b)).map((x) => path.join(CORPUS, x)).filter(pick);
  const files = POI_ALL ? poiAll() : R6 ? r6Files() : [...poi, ...fs.readdirSync(FX).filter((x) => x.endsWith(".xlsx")).map((x) => path.join(FX, x))].filter((p) => !SKIP.has(path.basename(p))).filter(pick);
  const steps = [
    ["insert-2-rows-at-1", (s, sh) => s.structural({ axis: "row", sheet: sh, at: 1, count: 2, delete: false })],
    ["delete-col-1", (s, sh) => s.structural({ axis: "col", sheet: sh, at: 1, count: 1, delete: true })],
    ["insert-col-4", (s, sh) => s.structural({ axis: "col", sheet: sh, at: 4, count: 1, delete: false })],
    ["delete-2-rows-at-5", (s, sh) => s.structural({ axis: "row", sheet: sh, at: 5, count: 2, delete: true })],
    ["edit-a1", (s, sh) => s.edit(sh, "A1", "Head")],
    ["edit-formula-ref", (s, sh) => s.edit(sh, "D2", '=A1&"x"')],
    ["paste-formulas", (s, sh) => s.paste(sh, "F3", "=1+1\t=F3*2\n7\t8")],
    ["format-percent", (s, sh) => s.setStyle(sh, { top: 2, left: 2, bottom: 3, right: 3 }, { format: "percent" })],
    ["bold-off-on", (s, sh) => s.setStyle(sh, { top: 1, left: 1, bottom: 1, right: 4 }, { bold: true })],
    ["fill-right", (s, sh) => s.fill(sh, { top: 2, left: 1, bottom: 2, right: 4 }, "right")],
    ["sheet-add", (s) => s.sheetAction({ kind: "add" })],
    ["sheet-rename", (s, sh) => s.sheetAction({ kind: "rename", sheet: sh, to: sh + " r" })],
    ["sheet-move-last", async (s) => { const n = await s.sheetNames(); return s.sheetAction({ kind: "move", sheet: n[0], to: n.length - 1 }); }],
    ["sheet-delete-last", async (s) => { const n = await s.sheetNames(); return s.sheetAction({ kind: "delete", sheet: n[n.length - 1] }); }],
    // Review 6's edit kinds (evidence/sweep6.mjs, the r6- lines).
    ["r6-edit-existing-b2", (s, sh) => s.edit(sh, "B2", "42")],
    ["r6-clear-c3", (s, sh) => s.edit(sh, "C3", "")],
    ["r6-italic-range", (s, sh) => s.setStyle(sh, { top: 3, left: 1, bottom: 6, right: 3 }, { italic: true })],
    ["r6-format-date", (s, sh) => s.setStyle(sh, { top: 4, left: 2, bottom: 4, right: 2 }, { format: "date" })],
    ["r6-fill-down", (s, sh) => s.fill(sh, { top: 2, left: 2, bottom: 6, right: 2 }, "down")],
    ["r6-replace-all-e", (s, sh) => s.replaceAll(sh, "e", "E")],
    ["r6-insert-row-at-3", (s, sh) => s.structural({ axis: "row", sheet: sh, at: 3, count: 1, delete: false })],
    ["r6-delete-col-2", (s, sh) => s.structural({ axis: "col", sheet: sh, at: 2, count: 1, delete: true })],
    ["r6-insert-2-cols-at-1", (s, sh) => s.structural({ axis: "col", sheet: sh, at: 1, count: 2, delete: false })],
    ["r6-delete-row-1", (s, sh) => s.structural({ axis: "row", sheet: sh, at: 1, count: 1, delete: true })],
    ["r6-rename-second", async (s) => { const n = await s.sheetNames(); return s.sheetAction({ kind: "rename", sheet: n[n.length > 1 ? 1 : 0], to: "R6 Name" }); }],
    ["r6-move-last-to-first", async (s) => { const n = await s.sheetNames(); return s.sheetAction({ kind: "move", sheet: n[n.length - 1], to: 0 }); }],
  ];
  // f2's operations (docs/handover/f2.md, its sweep), with --poi: on a new session of the original, as f2's sweep
  // ran them, after the steps above are undone.
  const f2Steps = [];
  if (POI_ALL) f2Steps.push(
    ["f2-font", (s, sh) => s.setStyle(sh, { top: 1, left: 1, bottom: 3, right: 3 }, { font: { name: "Arial", size: 12, color: "#C00000", underline: true } })],
    ["f2-fill", (s, sh) => s.setStyle(sh, { top: 2, left: 2, bottom: 4, right: 3 }, { fill: "#FFFF00" })],
    ["f2-border-outer", (s, sh) => s.setStyle(sh, { top: 1, left: 1, bottom: 4, right: 4 }, { border: { preset: "outer", style: "medium", color: "#0000FF" } })],
    ["f2-align", (s, sh) => s.setStyle(sh, { top: 1, left: 1, bottom: 2, right: 2 }, { align: { horizontal: "center", vertical: "top", wrap: true, indent: 1 } })],
    ["f2-painter", (s, sh) => s.copyFormat(sh, { top: 1, left: 1, bottom: 1, right: 1 }, { top: 5, left: 5, bottom: 6, right: 6 })],
    ["f2-col-width", (s, sh) => s.setColumnWidth(sh, 2, 3, 17.5)],
    ["f2-col-fit", (s, sh) => s.autoFitColumns(sh, 1, 3)],
    ["f2-col-hide", (s, sh) => s.setColumnsHidden(sh, 4, 4, true)],
    ["f2-row-height", (s, sh) => s.setRowHeight(sh, 2, 3, 22)],
    ["f2-row-hide", (s, sh) => s.setRowsHidden(sh, 5, 5, true)],
    ["f2-row-fit", (s, sh) => s.autoFitRows(sh, 2, 2)],
    ["f2-merge", (s, sh) => s.merge(sh, { top: 200, left: 30, bottom: 201, right: 31 })],
    ["f2-unmerge", (s, sh) => s.unmerge(sh, { top: 200, left: 30, bottom: 200, right: 30 })],
    ["f2-freeze", (s, sh) => s.freeze(sh, 1, 1)],
    ["f2-unfreeze", (s, sh) => s.freeze(sh, 0, 0)],
    ["f2-sort", (s, sh) => s.sort(sh, { top: 1, left: 1, bottom: 1, right: 1 }, { col: 1, header: true })],
    ["f2-filter", (s, sh) => s.autoFilter(sh, { top: 300, left: 30, bottom: 303, right: 31 })],
    ["f2-dropdown", (s, sh) => s.addValidation(sh, { top: 210, left: 30, bottom: 212, right: 30 }, "a,b,c")],
    ["f2-note", (s, sh) => s.note(sh, { kind: "add", ref: "AD220", text: "sweep note", author: "Sweep" })],
    ["f2-note-edit", (s, sh) => s.note(sh, { kind: "edit", ref: "AD220", text: "edited" })],
  );
  for (const file of files) for (const group of f2Steps.length ? [steps, f2Steps] : [steps]) {
    const f = path.basename(file);
    const orig = new Uint8Array(fs.readFileSync(file));
    let prev = orig, s;
    try { s = await XlsxEditSession.open(prev, engine()); } catch (e) { if (group === steps) say({ file: f, open: String(e).slice(0, 200) }); continue; }
    for (const [name, fn] of group) {
      const row = { file: f, action: name };
      try {
        const sh = (await s.sheetNames())[0];
        const r = await fn(s, sh);
        const decl = r.editSet.map(formatEdit);
        row.declared = decl;
        if (!decl.length && !(r.addedParts?.length || r.removedParts?.length)) row.harness = "no change";
        else {
          const fails = await check(prev, r.bytes, decl, { added: r.addedParts ?? [], removed: r.removedParts ?? [] });
          row.harness = fails.length ? fails : "PASS";
          if (fails.length) { row.out = path.join(OUT, `${f}-${name}`); fs.writeFileSync(row.out + ".before.xlsx", prev); fs.writeFileSync(row.out + ".after.xlsx", r.bytes); }
        }
        prev = r.bytes;
      } catch (e) {
        if (e.name === "RefusedEdit" || e.name === "CannotMove") row.refused = e.message.slice(0, 160);
        else {
          row.error = String(e).slice(0, 200);
          row.out = path.join(OUT, `${f}-${name}`);
          fs.writeFileSync(row.out + ".before.xlsx", prev);
        }
      }
      say(row);
    }
    let k = 0, last = null;
    while (k++ < group.length + 5) { const b = await s.undo(); if (!b) break; last = b; }
    say({ file: f, action: group === steps ? "undo-all" : "f2-undo-all", backToOriginalBytes: last ? Buffer.compare(Buffer.from(last), Buffer.from(orig)) === 0 : null });
    s.dispose();
  }
} else {
  const { chromium } = await import(R + "/node_modules/playwright-core/index.mjs");
  const { startServer } = await import(R + "/apps/demo/server.mjs");
  const repoFx = new Set(fs.readdirSync(FX));
  const files = R6 ? r6Files().map((p) => path.basename(p)) : fs.readdirSync(CORPUS).filter((x) => ofFormat(x) && !repoFx.has(x) && !SKIP.has(x)).sort().filter(pick);
  const server = await startServer(0);
  const base = `http://127.0.0.1:${server.address().port}/`;
  const browser = await chromium.launch({ executablePath: process.env.OOXML_CHROMIUM });
  let n = 0;
  const g = only === "docx" ? "__docx" : "__demo";
  async function saveCheck(page, file) {
    const declared = await page.evaluate((g) => window[g].editor.declaredEdits(), g);
    // The shell's input log goes with every save (r18); no part edit is still "no edit declared".
    if (!declared.filter((d) => !d.startsWith("[input]#")).length) return { harness: "no edit declared" };
    const [dl] = await Promise.all([page.waitForEvent("download"), page.click("#save")]);
    const out = path.join(OUT, `${n++}-${path.basename(file)}`);
    await dl.saveAs(out);
    // DOCX: the parts the save adds (a new numbering, comments or media part) are declared too.
    const added = only === "docx" ? await page.evaluate(() => window.__docx.editor.addedParts()) : [];
    const fails = await check(new Uint8Array(fs.readFileSync(file)), new Uint8Array(fs.readFileSync(out)), declared, added.length ? { added } : {});
    if (!fails.length) fs.rmSync(out);
    return { declared, ...(added.length ? { added } : {}), harness: fails.length ? fails : "PASS", out: fails.length ? out : undefined };
  }

  if (only === "docx") {
    const ed = (page, fn, arg) => page.evaluate(([src, a]) => new Function("e", "a", `return (${src})(e, a)`)(window.__docx.editor, a), [fn.toString(), arg]);
    const idle = (page) => ed(page, (e) => e.idle());
    const caret = (p, i, o, ai, ao) => ed(p, (e, [i, o, ai, ao]) => (ai === null ? e.setCaret({ i, o }) : e.setCaret({ i, o }, { i: ai, o: ao })), [i, o, ai ?? null, ao ?? null]);
    const A = {
      "type-start": async (p, i) => { await caret(p, i, 0); await p.keyboard.type("Start "); },
      "select-word-retype": async (p, i, len) => { const o = Math.max(0, Math.floor(len / 2) - 2); await caret(p, i, Math.min(len, o + 4), i, o); await p.keyboard.type("XY"); },
      "underline-word": async (p, i, len) => { const o = Math.max(0, Math.floor(len / 2) - 2); await caret(p, i, Math.min(len, o + 4), i, o); await p.keyboard.press("Control+u"); },
      "delete-at-end-join": async (p, i, len) => { await caret(p, i, len); await p.keyboard.press("Delete"); },
      "cross-para-delete": async (p, i, len, next) => { await caret(p, i + 1, Math.floor(next / 2), i, Math.floor(len / 2)); await p.keyboard.press("Delete"); },
      "cross-para-retype": async (p, i, len, next) => { await caret(p, i + 1, Math.floor(next / 2), i, Math.floor(len / 2)); await p.keyboard.type("joined"); },
      "ctrl-backspace": async (p, i, len) => { await caret(p, i, len); await p.keyboard.press("Control+Backspace"); },
      "toggle-list": async (p, i) => { await caret(p, i, 1); await p.keyboard.press("Control+Shift+8"); },
      "shift-tab": async (p, i) => { await caret(p, i, 0); await p.keyboard.press("Tab"); await idle(p); await p.keyboard.press("Shift+Tab"); await p.keyboard.press("Shift+Tab"); },
      "undo-redo-then-type": async (p, i, len) => { await caret(p, i, Math.floor(len / 2)); await p.keyboard.type("abc"); await idle(p); await ed(p, (e) => e.undo()); await idle(p); await ed(p, (e) => e.redo()); await idle(p); await p.keyboard.type("d"); },
      // Review 6's edit kinds (evidence/sweep6.mjs, the r6- lines).
      "r6-bold-word": async (p, i, len) => { const o = Math.max(0, Math.floor(len / 2) - 2); await caret(p, i, Math.min(len, o + 4), i, o); await p.keyboard.press("Control+b"); },
      "r6-italic-cross-para": async (p, i, len, next) => { await caret(p, i + 1, Math.floor(next / 2), i, Math.floor(len / 2)); await p.keyboard.press("Control+i"); },
      "r6-type-end": async (p, i, len) => { await caret(p, i, len); await p.keyboard.type(" end."); },
      "r6-enter-mid-type": async (p, i, len) => { await caret(p, i, Math.floor(len / 2)); await p.keyboard.press("Enter"); await idle(p); await p.keyboard.type("new"); },
      "r6-backspace-start-join": async (p, i) => { await caret(p, i + 1, 0); await p.keyboard.press("Backspace"); },
      "r6-ime-commit": async (p, i, len) => { await caret(p, i, Math.floor(len / 2)); const c = await p.context().newCDPSession(p); await c.send("Input.imeSetComposition", { text: "zhong", selectionStart: 5, selectionEnd: 5 }); await c.send("Input.insertText", { text: "中文" }); await c.detach(); },
      "r6-paste-two-lines": async (p, i, len) => { await caret(p, i, Math.floor(len / 2)); await p.keyboard.insertText("one\ntwo"); },
      "r6-redo-cross-delete": async (p, i, len, next) => { await caret(p, i + 1, Math.floor(next / 2), i, Math.floor(len / 2)); await p.keyboard.press("Delete"); await idle(p); await p.keyboard.press("Control+z"); await idle(p); await p.keyboard.press("Control+Shift+z"); },
    };
    const ONLY = new Set((process.env.OOXML_SWEEP_ACTIONS ?? "").split(",").filter(Boolean));
    if (ONLY.size) for (const k of Object.keys(A)) if (!ONLY.has(k)) delete A[k];
    const NEEDS_NEXT = new Set(["delete-at-end-join", "cross-para-delete", "cross-para-retype", "r6-italic-cross-para", "r6-backspace-start-join", "r6-redo-cross-delete"]);
    for (const f of files) {
      const file = path.join(CORPUS, f);
      let page;
      try {
        page = await browser.newPage({ viewport: { width: 1100, height: 1000 } });
        page.on("dialog", (d) => d.dismiss());
        await page.goto(base);
        await page.setInputFiles("#pick", file);
        await opened(page, () => window.__docx.doc && window.__docx.editor, Number(process.env.OOXML_SWEEP_OPEN_MS ?? 120_000));
      } catch (e) { say({ file: f, open: String(e).slice(0, 200) }); await page?.close(); continue; }
      const info = await ed(page, (e) => Array.from({ length: e.paraCount }, (_, i) => ({ i, len: e.paraText(i).length, ok: e.editable(i) })));
      // Paragraphs with text the editor will not edit (their text did not match the layout): refusals too.
      say({ file: f, paras: info.length, notEditable: info.filter((x) => x.len && !x.ok).map((x) => x.i) });
      const cand = info.filter((x, k) => x.ok && x.len > 6 && info[k + 1]?.ok && info[k + 1].len > 4);
      let picks = [...new Set([Math.floor(cand.length / 3), cand.length - 1].map((k) => cand[k]).filter(Boolean))];
      // --poi: most POI files are a few short paragraphs; edit the first editable one with text
      // (else the first editable one) rather than nothing.
      if (REVIEW === "poi" && !picks.length) picks = [info.find((x) => x.ok && x.len) ?? info.find((x) => x.ok)].filter(Boolean);
      for (const pk of picks)
        for (const [name, act] of Object.entries(A)) {
          const row = { file: f, para: pk.i, action: name };
          if (NEEDS_NEXT.has(name) && !info[pk.i + 1]?.ok) {
            say({ ...row, harness: "skip (no next paragraph)" });
            continue;
          }
          try {
            await act(page, pk.i, pk.len, info[pk.i + 1]?.len ?? 0);
            await idle(page);
            Object.assign(row, await saveCheck(page, file));
            if (row.harness === "no edit declared") row.refused = (await ed(page, (e) => e.state.notice)) || "(no notice)";
            for (let k = 0; k < 30 && (await ed(page, (e) => e.state.canUndo)); k++) { await ed(page, (e) => e.undo()); await idle(page); }
            row.undoneDeclared = (await ed(page, (e) => e.declaredEdits())).filter((d) => !d.startsWith("[input]#")).length;
          } catch (e) { row.error = String(e).slice(0, 300); }
          say(row);
        }
      await page.close();
    }
  } else {
    const caretAt = (page, p, o, p2, o2) => page.evaluate(([p, o, p2, o2]) => {
      const box = document.querySelector(".ooxml-edit-box");
      const at = (p, o) => { const d = box.querySelector(`[data-p="${p}"]`) ?? box.querySelector("[data-p]"); const w = document.createTreeWalker(d, NodeFilter.SHOW_TEXT); let nn, left = o, r = [d, 0]; while ((nn = w.nextNode())) { if (left <= nn.length) { r = [nn, left]; break; } left -= nn.length; r = [nn, nn.length]; } return r; };
      const s = document.getSelection(); const a = at(p, o); const b = p2 === null ? a : at(p2, o2);
      s.setBaseAndExtent(a[0], a[1], b[0], b[1]);
    }, [p, o, p2 ?? null, o2 ?? null]);
    const paraCount = (page) => page.evaluate(() => document.querySelectorAll(".ooxml-edit-box [data-p]").length);
    const A = {
      "type-end": async (p) => { await caretAt(p, 0, 9999); await p.keyboard.type(" end"); },
      "delete-key": async (p) => { await caretAt(p, 0, 2); await p.keyboard.press("Delete"); await p.keyboard.press("Delete"); },
      "select-word-retype": async (p) => { await caretAt(p, 0, 1, 0, 4); await p.keyboard.type("XY"); },
      "cross-para-delete": async (p) => { if ((await paraCount(p)) < 2) return "skip"; await caretAt(p, 0, 2, 1, 2); await p.keyboard.press("Delete"); },
      "cross-para-retype": async (p) => { if ((await paraCount(p)) < 2) return "skip"; await caretAt(p, 0, 2, 1, 2); await p.keyboard.type("j"); },
      "insert-text-paste": async (p) => { await caretAt(p, 0, 2); await p.keyboard.insertText("pasted text"); },
      "undo-redo-then-type": async (p) => { await caretAt(p, 0, 2); await p.keyboard.type("abc"); await p.keyboard.press("Control+z"); await p.keyboard.press("Control+Shift+z"); await p.keyboard.type("d"); },
      "enter-end-type": async (p) => { await caretAt(p, 0, 9999); await p.keyboard.press("Enter"); await p.keyboard.type("new para"); },
      // Review 6's edit kinds (evidence/sweep6.mjs, the r6- lines).
      "r6-tab-start": async (p) => { await caretAt(p, 0, 0); await p.keyboard.press("Tab"); await p.keyboard.type("t"); },
      "r6-backspace-join": async (p) => { if ((await paraCount(p)) < 2) return "skip"; await caretAt(p, 1, 0); await p.keyboard.press("Backspace"); },
      "r6-select-all-retype": async (p) => { await p.keyboard.press("Control+a"); await p.keyboard.type("All new"); },
      "r6-enter-mid-type": async (p) => { await caretAt(p, 0, 3); await p.keyboard.press("Enter"); await p.keyboard.type("mid"); },
      "r6-ime-commit": async (p) => { await caretAt(p, 0, 2); const c = await p.context().newCDPSession(p); await c.send("Input.imeSetComposition", { text: "zhong", selectionStart: 5, selectionEnd: 5 }); await c.send("Input.insertText", { text: "中文" }); await c.detach(); },
      "r6-redo-cross-delete": async (p) => { if ((await paraCount(p)) < 2) return "skip"; await caretAt(p, 0, 2, 1, 2); await p.keyboard.press("Delete"); await p.keyboard.press("Control+z"); await p.keyboard.press("Control+Shift+z"); },
    };
    // Tab / Shift+Tab, then wait until the next cell's box is open (in the last or first cell nothing changes).
    const step = async (p, key) => {
      const before = await p.evaluate(() => JSON.stringify(window.__demo.editor.state.editing?.cell));
      await p.keyboard.press(key);
      await p.waitForFunction((b) => { const s = window.__demo.editor.state.editing; return s && JSON.stringify(s.cell) !== b && document.querySelector(".ooxml-edit-box") === document.activeElement; }, before, { timeout: 3000 }).catch(() => {});
    };
    // Table cells (a14) also move with Tab / Shift+Tab, which selects the next cell's text.
    const CELL = {
      ...A,
      "select-all-retype": async (p) => { await p.keyboard.press("Control+a"); await p.keyboard.type("cell"); },
      "tab-next-type": async (p) => { await caretAt(p, 0, 9999); await p.keyboard.type("a"); await step(p, "Tab"); await p.keyboard.type("b"); },
      "shift-tab-type": async (p) => { await step(p, "Shift+Tab"); await p.keyboard.type("c"); },
    };
    for (const f of files) {
      const file = path.join(CORPUS, f);
      // Tall enough for a 4:3 slide drawn 960 px wide (720 px) below the toolbar: a click below the viewport hits nothing.
      const page = await browser.newPage({ viewport: { width: 1100, height: 1000 } });
      // An alert (a refused save, say) would block the page: record it on the row and dismiss it.
      let dialog = null;
      page.on("dialog", (d) => { dialog = d.message().slice(0, 200); void d.dismiss(); });
      let shapes = [];
      try {
        await page.goto(base);
        await page.setInputFiles("#pick", file);
        await opened(page, () => window.__demo.pres && window.__demo.editor, 60_000);
        shapes = await page.evaluate(async () => {
          const runs = await window.__demo.pres.collectSlideRuns(0, 960);
          const at = (r) => ({ id: r.shapeId, x: r.shapeX + r.inShapeX, y: r.shapeY + r.inShapeY, w: r.w, h: r.h });
          // Only the slide's own shapes: text from the layout or master is not selectable on a slide, in
          // PowerPoint's Normal view as here (POI WithMaster.pptx, keyframes.pptx: p-pptx).
          const own = new Set((await window.__demo.pres.collectSlideElements(0)).filter((e) => e.origin === "slide" && e.shapeId).map((e) => e.shapeId));
          const seen = new Map();
          // ... whose text is drawn on the slide: the page shows only the slide, so text placed above or beside it
          // (POI with_japanese.pptx, a footnote at y < 0) cannot be clicked (p-pptx).
          const h = 960 * window.__demo.pres.slideHeight / window.__demo.pres.slideWidth;
          const onSlide = (p) => p.x >= 0 && p.y >= 0 && p.x + Math.min(8, p.w / 2) <= 960 && p.y + p.h / 2 <= h;
          for (const r of runs) if (!r.tableCell && own.has(r.shapeId) && r.text.trim().length > 3 && !seen.has(r.shapeId) && onSlide(at(r))) seen.set(r.shapeId, at(r));
          // Per table: the first and the last cell with text.
          const cells = new Map();
          for (const r of runs) if (r.tableCell && r.text.trim()) cells.set(r.shapeId, [...(cells.get(r.shapeId) ?? []), { ...at(r), cell: r.tableCell }]);
          const picks = [...cells.values()].slice(0, 2).flatMap((c) => [...new Set([c[0], c[c.length - 1]])]);
          return [...[...seen.values()].slice(0, 3), ...picks];
        });
      } catch (e) { say({ file: f, open: String(e).slice(0, 200) }); await page.close(); continue; }
      for (const sh of shapes)
        for (const [name, act] of Object.entries(sh.cell ? CELL : A)) {
          const row = { file: f, shape: sh.id, ...(sh.cell ? { cell: `${sh.cell.row}:${sh.cell.column}` } : {}), action: name };
          try {
            // The previous box must be gone (closing re-renders the deck), or keys go to it.
            // A reselect after the previous step's Escape, or an edit box that opened after the step gave
            // up on it, can land late (a loaded machine: a18 sweep); a click on that frame would open the
            // box instead of selecting. Clear both until they stay clear for a second.
            for (let k = 0, quiet = 0; k < 120 && quiet < 4; k++) {
              const busy = await page.evaluate(() => !!(window.__demo.editor.state.selected || window.__demo.editor.state.editing));
              if (busy) (quiet = 0), await page.keyboard.press("Escape");
              else quiet++;
              await page.waitForTimeout(250); // shortcut: no "reselect done" signal
            }
            await page.waitForFunction(() => !window.__demo.editor.state.editing && !document.querySelector(".ooxml-edit-box"), null, { timeout: 20000 });
            const box = await page.locator("#canvas").boundingBox();
            const x = box.x + sh.x + Math.min(8, sh.w / 2), y = box.y + sh.y + sh.h / 2;
            await page.mouse.click(x, y);
            // A table cell opens on the first click; a shape is selected first, then edited.
            if (!sh.cell) {
              // A click that lands while a large deck redraws after the previous step is lost (POI HowWeRefactor.pptx, 2 MB,
              // under load: p-pptx): one more click before calling the shape not selectable.
              let framed = await page.waitForSelector(".ooxml-selection", { timeout: 20000 }).catch(() => null);
              if (!framed) { await page.keyboard.press("Escape"); await page.mouse.click(x, y); framed = await page.waitForSelector(".ooxml-selection", { timeout: 20000 }).catch(() => null); }
              if (!framed) { row.harness = "skip (shape not selectable)"; say(row); continue; }
              await page.mouse.click(x, y);
            }
            // A shape that selects but opens no box (SmartArt, review 7 finding 12) is a miss, not an editor error.
            if (!(await page.waitForSelector(".ooxml-edit-box", { timeout: 20000 }).catch(() => null))) {
              row.harness = "skip (shape not selectable)";
              row.why = "selected, but no edit box opened";
              // A box that opens late (a loaded machine: a18 sweep) is closed too before the next step.
              for (let k = 0; k < 10; k++) {
                await page.keyboard.press("Escape");
                await page.waitForTimeout(500); // shortcut: no "box opened late" signal; 10 x 500 ms covers it here
                if (!(await page.evaluate(() => window.__demo.editor.state.editing || window.__demo.editor.state.selected || document.querySelector(".ooxml-edit-box")))) break;
              }
              say(row);
              continue;
            }
            if ((await act(page)) === "skip") {
              row.harness = "skip (one paragraph)";
              // As after an edit: the box is closed before the next click (a17 sweep, under load).
              await page.keyboard.press("Escape");
              await page.waitForFunction(() => !window.__demo.editor.state.editing, null, { timeout: 20000 });
              await page.keyboard.press("Escape");
              say(row);
              continue;
            }
            // An edit that changed nothing while the editor shows why (its notice) is a refusal (p-pptx).
            const notice = await page.evaluate(() => window.__demo.editor.state.notice);
            await page.keyboard.press("Escape"); await page.waitForFunction(() => !window.__demo.editor.state.editing, null, { timeout: 20000 });
            Object.assign(row, await saveCheck(page, file));
            if (row.harness === "no edit declared" && notice) row.refused = notice.slice(0, 160);
            for (let k = 0; k < 30 && (await page.evaluate(() => window.__demo.editor.state.canUndo)); k++) { await page.evaluate(() => window.__demo.editor.undo()); await page.waitForTimeout(80); }
            row.undoneDeclared = (await page.evaluate(() => window.__demo.editor.declaredEdits())).filter((d) => !d.startsWith("[input]#")).length;
            // An undo reselects the shape it changed once the slide is redrawn, which can come
            // after an Escape: clear the selection until none comes back.
            for (let k = 0; k < 5; k++) {
              await page.keyboard.press("Escape");
              await page.evaluate(() => window.__demo.editor.partText("ppt/slides/slide1.xml")).catch(() => {});
              await page.waitForTimeout(150); // shortcut: no "reselect done" signal; 150 ms covers the redraw here
              if (!(await page.evaluate(() => window.__demo.editor.state.selected || window.__demo.editor.state.editing))) break;
            }
          } catch (e) {
            row.error = String(e).slice(0, 300) + (dialog ? ` [dialog: ${dialog}]` : "");
            row.state = await page.evaluate(() => JSON.stringify(window.__demo.editor.state)).catch(() => "?");
            await page.keyboard.press("Escape").catch(() => {});
          }
          dialog = null;
          say(row);
        }
      await page.close();
    }
    await browser.close();
  }
  server.close();
}

fs.writeFileSync(path.join(OUT, "results.json"), JSON.stringify(results, null, 1));
const fails = results.filter((r) => Array.isArray(r.harness));
const errors = results.filter((r) => r.error);
const undo = results.filter((r) => r.backToOriginalBytes === false || r.undoneDeclared > 0);
const saves = results.filter((r) => r.harness === "PASS" || Array.isArray(r.harness)).length;
const cellSaves = results.filter((r) => r.cell && (r.harness === "PASS" || Array.isArray(r.harness))).length;
console.log(`SWEEP ${only} ${shard}/${nsh}: files ${new Set(results.map((r) => r.file)).size}, saves checked ${saves}${only === "pptx" ? ` (table cells ${cellSaves})` : ""}, false alarms ${fails.length}, editor errors ${errors.length}, not opened ${results.filter((r) => r.open).length}, not selectable ${results.filter((r) => r.harness === "skip (shape not selectable)").length}, refused ${results.filter((r) => r.refused).length}, undo not back ${undo.length}; ${OUT}/results.json`);
await viewer.close?.();
process.exit(fails.length || errors.length || undo.length ? 1 : 0);
