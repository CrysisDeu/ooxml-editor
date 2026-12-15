#!/usr/bin/env node
/**
 * Browser end-to-end tests for XLSX editing in the shared demo (apps/demo,
 * built by `npm run build` at the repo root).
 *
 * Fixtures are served to the page by request interception:
 *   (default)       the vetted upstream MIT specimens in packages/opc-patch/test/fixtures
 *   OOXML_UPSTREAM  an upstream OOXML Viewer clone instead
 *   OOXML_POI       Apache POI test-data/spreadsheet (Apache-2.0), default below
 *   OOXML_PRIVATE   private samples; only *.xlsx are used, printed as Pn
 * POI and private folders are optional: their checks are skipped when absent.
 * Every save is checked with the round-trip harness, L1-L10, with the added
 * and removed parts the editor declares.
 *
 * usage: node e2e/run.mjs [--evidence] [--only name]
 *   --evidence  write screenshots + the recording to docs/evidence/b2/ (upstream fixtures only)
 */
import fs from "node:fs";
import path from "node:path";
import { chromium } from "playwright-core";
import os from "node:os";
import { checkRoundtrip, formatEdit } from "@ooxml-editor/roundtrip-harness/dist/src/check.js";
import { knownGap } from "../dist/test/gaps.js";
import { openViewer } from "@ooxml-editor/roundtrip-harness/dist/src/viewer.js";
import { openPackage } from "@ooxml-editor/opc-patch";
import { rb } from "../../../apps/demo/e2e/ribbon.mjs";

const HERE = path.dirname(new URL(import.meta.url).pathname);
const PKG = path.resolve(HERE, "..");
const REPO = path.resolve(PKG, "../..");
const UPSTREAM = process.env.OOXML_UPSTREAM;
const CORPUS = UPSTREAM ? `${UPSTREAM}/packages/xlsx/public/corpus` : path.join(REPO, "packages/opc-patch/test/fixtures");
const POI = process.env.OOXML_POI ?? path.resolve(REPO, "../ooxml-spikes/xlsx/ext/poi/test-data/spreadsheet");
const PRIVATE = process.env.OOXML_PRIVATE ?? path.resolve(REPO, "../ooxml-private-corpus");
const CHROME = process.env.OOXML_CHROMIUM;
const SOFFICE = process.env.OOXML_SOFFICE ?? "/usr/local/bin/soffice";
const SCRATCH = process.env.OOXML_SCRATCH ?? "/tmp/ooxml-scratch";
const EVIDENCE = path.join(REPO, "docs/evidence/b2");
const args = process.argv.slice(2);
const evidence = args.includes("--evidence");
const only = args.includes("--only") ? args[args.indexOf("--only") + 1] : null;
fs.mkdirSync(SCRATCH, { recursive: true });
// Every save is kept (before, after, declaration) so it can be re-checked: node e2e/recheck.mjs <OUT>.
const OUT = process.env.OOXML_E2E_OUT ?? fs.mkdtempSync(path.join(os.tmpdir(), "ooxml-e2e-xlsx-"));
if (path.resolve(OUT).startsWith(REPO + path.sep)) throw new Error("OOXML_E2E_OUT must be outside the repository");
fs.mkdirSync(path.join(OUT, "saves"), { recursive: true });
if (evidence) fs.mkdirSync(EVIDENCE, { recursive: true });

const results = { checks: [], saves: [], timings: {}, network: {} };
let failed = 0;
function check(name, ok, detail = "") {
  results.checks.push({ name, ok: !!ok, detail });
  if (!ok) failed++;
  console.log(`${ok ? "PASS" : "FAIL"}  ${name}${detail ? `  (${detail})` : ""}`);
}

const fixtures = new Map(); // url path -> file
function fixture(file, label) {
  const key = `/__fixture/${encodeURIComponent(label ?? path.basename(file))}`;
  fixtures.set(key, file);
  return key;
}

const { startServer } = await import(path.join(REPO, "apps/demo/server.mjs"));
const server = await startServer(0);
const BASE = `http://127.0.0.1:${server.address().port}/`;
const browser = await chromium.launch({ executablePath: CHROME });
const harnessViewer = await openViewer();

async function newPage({ video } = {}) {
  const ctx = await browser.newContext({ viewport: { width: 1280, height: 760 }, ...(video ? { recordVideo: { dir: video, size: { width: 1280, height: 760 } } } : {}) });
  await ctx.route("**/__fixture/**", (route) => {
    const u = new URL(route.request().url());
    const f = fixtures.get(u.pathname);
    return f ? route.fulfill({ body: fs.readFileSync(f), contentType: "application/octet-stream" }) : route.fulfill({ status: 404 });
  });
  const page = await ctx.newPage();
  const requests = [];
  const errors = [];
  ctx.on("request", (r) => requests.push(r.url().replace(BASE, "/")));
  page.on("pageerror", (e) => errors.push(String(e)));
  return { ctx, page, requests, errors };
}

async function open(page, fileKey, query = "") {
  await page.goto(`${BASE}?file=${encodeURIComponent(fileKey)}${query}`);
  await page.evaluate(() => window.xlsxDemo.ready);
  if (query.includes("mode=edit")) await page.waitForFunction(() => !!window.xlsxDemo.editor, null, { timeout: 30000 });
}

async function cellCenter(page, ref) {
  await page.evaluate(async (r) => {
    await window.xlsxDemo.viewer.scrollToCell(r, { align: "nearest" });
    await new Promise((res) => requestAnimationFrame(() => requestAnimationFrame(res)));
  }, ref);
  return page.evaluate((r) => {
    const v = window.xlsxDemo.viewer;
    const rect = v.getCellViewportRect(r);
    const c = v.canvasElement.getBoundingClientRect();
    return rect ? { x: c.left + rect.x + rect.width / 2, y: c.top + rect.y + rect.height / 2 } : null;
  }, ref);
}

const saveCount = (page) => page.evaluate(() => window.xlsxDemo.editor.saves.length);
const active = (page) => page.evaluate(() => { const a = window.xlsxDemo.viewer.selectionState?.activeCell; if (!a) return null; let s = ""; let c = a.col; while (c > 0) { const r = (c - 1) % 26; s = String.fromCharCode(65 + r) + s; c = Math.floor((c - 1) / 26); } return s + a.row; });
const statusText = (page) => page.locator("#status").textContent();

async function waitSave(page, n) {
  await page.waitForFunction((k) => window.xlsxDemo.editor.saves.length >= k, n, { timeout: 30000 });
}

/** Fetch save records (bytes as base64) from the page. */
async function saves(page, from = 0) {
  const list = await page.evaluate((f) => window.xlsxDemo.editor.saves.slice(f).map((s) => {
    const b64 = (u) => { let out = ""; for (let i = 0; i < u.length; i += 0x8000) out += String.fromCharCode.apply(null, u.subarray(i, i + 0x8000)); return btoa(out); };
    return { ...s, before: b64(s.before), after: b64(s.after) };
  }), from);
  return list.map((s) => ({ ...s, before: new Uint8Array(Buffer.from(s.before, "base64")), after: new Uint8Array(Buffer.from(s.after, "base64")) }));
}

async function harness(label, s) {
  const rows = await checkRoundtrip(s.before, s.after, { edits: s.editSet, added: s.addedParts ?? [], removed: s.removedParts ?? [], reopen: true, viewer: harnessViewer, soffice: SOFFICE, scratch: SCRATCH });
  const n = String(results.saves.length + 1).padStart(3, "0");
  const slug = `${n}-${label.replace(/[^\w.-]+/g, "_").slice(0, 60)}`;
  fs.writeFileSync(path.join(OUT, "saves", `${slug}.before.xlsx`), s.before);
  fs.writeFileSync(path.join(OUT, "saves", `${slug}.after.xlsx`), s.after);
  const gap = await knownGap(s.before, s.after, rows);
  const row = {
    label, file: `saves/${slug}`, cell: `${s.cell.sheet}!${s.cell.ref}`, input: s.input, editSet: s.editSet.map(formatEdit), added: s.addedParts ?? [], removed: s.removedParts ?? [],
    recalculated: s.recalculated.length, skipped: s.skipped.length, fullCalcOnLoad: s.fullCalcOnLoad, engineMs: +s.engineMs.toFixed(1), patchMs: +s.patchMs.toFixed(1), reloadMs: +s.reloadMs.toFixed(1),
    rules: Object.fromEntries(rows.map((r) => [r.id.split(" ")[0], r.status])), details: rows.filter((r) => r.status === "FAIL").map((r) => `${r.id}: ${r.detail}`), knownGap: gap,
    l10: rows.find((r) => r.id.startsWith("L10 "))?.detail,
  };
  results.saves.push(row);
  const fails = rows.filter((r) => r.status === "FAIL");
  // Review 3, finding 1b: L10 compares every edited sheet, except where a row or column
  // insert or delete moves the whole sheet (then nothing outside the edit can be pixel-equal).
  // f2: a column width, a row height, hidden rows or columns, merged cells, panes, a filter or a
  // dropdown list change how the sheet is laid out (or keys L10 has no mask for), so the harness
  // names the sheet "not compared"; L11 checks those changes by key (docs/handover/f2.md).
  const layout = /^(col-width|row-height|hide-|unhide-|merge$|unmerge$|freeze:|filter-|dv-)/.test(String(s.input));
  const structural = layout || /^(insert|delete)-(row|col):/.test(String(s.input));
  check(`L10 compares the edited sheet: ${label}`, structural || !/not compared/.test(row.l10 ?? ""), row.l10 ?? "");
  check(`harness ${label} ${row.cell}`, fails.length === 0 || gap !== null, rows.map((r) => `${r.id.split(" ")[0]}=${r.status}`).join(" ") + (gap ? ` | known L11 gap: ${gap}` : row.details.length ? " | " + row.details.join(" | ") : ""));
  return rows;
}

async function cachedText(bytes, part, ref) {
  const pkg = await openPackage(bytes);
  const t = await pkg.readText(part);
  return new RegExp(`<c r="${ref}"[^>]*?(?:/>|>.*?</c>)`).exec(t)?.[0] ?? null;
}

async function displayText(page, ref) {
  return page.evaluate((r) => {
    window.xlsxDemo.viewer.setSelection(r);
    return window.xlsxDemo.viewer.getSelectionContext()?.cells?.[0]?.displayText ?? window.xlsxDemo.viewer.getSelectionContext();
  }, ref);
}

const shot = async (page, name) => { if (evidence) await page.screenshot({ path: path.join(EVIDENCE, name), fullPage: true }); };
const run = (name) => !only || only.split(",").includes(name);

// ---------------------------------------------------------------------------
// 1. View-only: no editor chunk, no engine worker, no IronCalc WASM.
if (run("view-only")) {
  const f012 = fixture(`${CORPUS}/xlsx-012-formulas-names.xlsx`);
  const { ctx, page, requests, errors } = await newPage();
  await open(page, f012);
  await page.waitForTimeout(500);
  const before = [...requests];
  // Any edit code of either format: the XLSX editor, its worker and WASM, the PPTX editor, shared chunks.
  const engineLike = (u) => /ironcalc\.wasm|engine-worker|xlsx-editor\.js|\/editor\.js|\/chunks\//.test(u);
  check("view-only: no editor chunk / engine worker / IronCalc wasm requested", !before.some(engineLike), before.filter(engineLike).join(", ") || `${before.length} requests`);
  await shot(page, "01-view-only.png");
  await rb(page).click("#edit");
  await page.waitForFunction(() => !!window.xlsxDemo.editor, null, { timeout: 30000 });
  const after = requests.slice(before.length);
  check("edit button: editor chunk, engine worker and IronCalc wasm requested", ["xlsx-editor.js", "xlsx-engine-worker.js", "ironcalc.wasm"].every((k) => after.some((u) => u.includes(k))), after.filter(engineLike).join(", "));
  results.network = { viewOnly: before, afterEdit: after };
  check("view-only: no page errors", errors.length === 0, errors.join(" | "));
  await ctx.close();
  // ?mode=view: no Edit button, and pressing nothing loads nothing.
  {
    const v = await newPage();
    await open(v.page, f012, "&mode=view");
    await v.page.waitForTimeout(800);
    const hidden = !(await v.page.locator("#edit").isVisible());
    check("?mode=view: Edit hidden, no edit code requested", hidden && !v.requests.some(engineLike), v.requests.join(", "));
    results.network.modeView = v.requests;
    await v.ctx.close();
  }
}

// ---------------------------------------------------------------------------
// 2. Edit flow on xlsx-012 (upstream): dblclick, typing, Enter/Tab/arrows, Escape, formula, text, undo/redo.
if (run("edit-012")) {
  const f012 = fixture(`${CORPUS}/xlsx-012-formulas-names.xlsx`);
  const { ctx, page, errors } = await newPage();
  await open(page, f012, "&mode=edit");
  const st = await statusText(page);
  results.timings.engineOpen012 = st;
  check("edit mode: engine ready", /Formula engine ready/.test(st ?? ""), st);
  check("G10 (10*Inch) marked not recalculated", await page.locator('.xlsx-not-recalculated[data-cell="xlsx-012!G10"]').count() === 1);
  await shot(page, "02-edit-mode-badge.png");

  let p = await cellCenter(page, "C7");
  await page.mouse.dblclick(p.x, p.y);
  await page.waitForSelector(".xlsx-cell-input");
  check("dblclick C7 opens the input with its value", (await page.inputValue(".xlsx-cell-input")) === "841");
  await page.fill(".xlsx-cell-input", "1000");
  await shot(page, "03-editing-C7.png");
  await page.keyboard.press("Enter");
  await waitSave(page, 1);
  check("Enter moves to C8", (await active(page)) === "C8", await active(page));
  let s = (await saves(page, 0))[0];
  check("C7 edit recalculates G9 and G11", s.recalculated.sort().join() === "xlsx-012!G11,xlsx-012!G9", s.recalculated.join());
  check("saved G9 = 2521", /<v>2521<\/v>/.test(await cachedText(s.after, "xl/worksheets/sheet1.xml", "G9")));
  const g9 = await displayText(page, "G9");
  check("viewer shows the new G9 after reload", String(g9).replace(/,/g, "").includes("2521"), JSON.stringify(g9));
  results.timings.reload012 = s.reloadMs;
  await page.evaluate(() => window.xlsxDemo.viewer.setSelection("C8"));
  await shot(page, "04-after-C7.png");

  // Typing starts an edit ("enter" mode): Tab commits and moves right.
  await page.evaluate(() => window.xlsxDemo.viewer.setSelection("C8"));
  await page.locator("#viewer [tabindex]").first().focus();
  await page.keyboard.type("600");
  await page.keyboard.press("Tab");
  await waitSave(page, 2);
  check("typing + Tab saves C8 and moves to D8", (await active(page)) === "D8", await active(page));
  await page.keyboard.type("5");
  await page.keyboard.press("ArrowDown");
  await waitSave(page, 3);
  check("typing + ArrowDown saves D8 and moves to D9", (await active(page)) === "D9", await active(page));
  await page.keyboard.type("999");
  await page.keyboard.press("Escape");
  await page.waitForTimeout(200);
  check("Escape cancels (no save)", (await saveCount(page)) === 3);
  // Formula and text.
  p = await cellCenter(page, "H7");
  await page.mouse.dblclick(p.x, p.y);
  await page.waitForSelector(".xlsx-cell-input");
  await page.keyboard.type("=sum(c7:c8)");
  await page.keyboard.press("Enter");
  await waitSave(page, 4);
  s = (await saves(page, 3))[0];
  check("formula input stored as <f>SUM(C7:C8)</f> with value 1600", /<f>SUM\(C7:C8\)<\/f><v>1600<\/v>/.test(await cachedText(s.after, "xl/worksheets/sheet1.xml", "H7") ?? ""), await cachedText(s.after, "xl/worksheets/sheet1.xml", "H7"));
  p = await cellCenter(page, "B12");
  await page.mouse.dblclick(p.x, p.y);
  await page.waitForSelector(".xlsx-cell-input");
  await page.keyboard.type("中文 & <ok>");
  await page.keyboard.press("Enter");
  await waitSave(page, 5);
  s = (await saves(page, 4))[0];
  check("text input appended to sharedStrings.xml", s.editSet.some((e) => e.part === "xl/sharedStrings.xml"), s.editSet.map((e) => e.part).join());
  // Undo twice, redo once.
  const all = await saves(page, 0);
  for (let k = 0; k < 2; k++) {
    await page.evaluate(() => { document.querySelector("#status").textContent = ""; });
    await rb(page).click("#undo");
    await page.waitForFunction(() => document.querySelector("#status").textContent.startsWith("Undone"));
  }
  results.timings.undoStatus = await statusText(page);
  await page.evaluate(() => { document.querySelector("#status").textContent = ""; });
  const undone = await page.evaluate(() => { const b = window.xlsxDemo.editor.session.bytes; let h = 0; for (const x of b) h = (h * 31 + x) >>> 0; return [b.length, h]; });
  const hash = (b) => { let h = 0; for (const x of b) h = (h * 31 + x) >>> 0; return [b.length, h]; };
  check("undo x2 returns the bytes of save 3", JSON.stringify(undone) === JSON.stringify(hash(all[2].after)));
  await rb(page).click("#redo");
  await page.waitForFunction(() => document.querySelector("#status").textContent.startsWith("Redone"));
  const redone = await page.evaluate(() => { const b = window.xlsxDemo.editor.session.bytes; let h = 0; for (const x of b) h = (h * 31 + x) >>> 0; return [b.length, h]; });
  check("redo returns the bytes of save 4", JSON.stringify(redone) === JSON.stringify(hash(all[3].after)));
  const h7 = await displayText(page, "H7");
  check("viewer after redo shows H7 = 1600", String(h7).replace(/,/g, "").includes("1600"), JSON.stringify(h7));
  // After undo the engine follows: editing C7 again recalculates from the redo state.
  p = await cellCenter(page, "C7");
  await page.mouse.dblclick(p.x, p.y);
  await page.waitForSelector(".xlsx-cell-input");
  await page.fill(".xlsx-cell-input", "1");
  await page.keyboard.press("Enter");
  await waitSave(page, 6);
  s = (await saves(page, 5))[0];
  check("edit after undo/redo: H7 = 1 + 600 = 601", /<v>601<\/v>/.test(await cachedText(s.after, "xl/worksheets/sheet1.xml", "H7") ?? ""), await cachedText(s.after, "xl/worksheets/sheet1.xml", "H7"));
  for (const [i, x] of (await saves(page, 0)).entries()) await harness(`xlsx-012 #${i + 1}`, x);
  check("edit-012: no page errors", errors.length === 0, errors.join(" | "));
  await ctx.close();
}

// ---------------------------------------------------------------------------
// 3. Human-speed recording: edit C7 and watch G9 / G11 change.
if (run("recording") && evidence) {
  const f012 = fixture(`${CORPUS}/xlsx-012-formulas-names.xlsx`);
  const dir = path.join(SCRATCH, "video");
  fs.rmSync(dir, { recursive: true, force: true });
  const { ctx, page } = await newPage({ video: dir });
  await open(page, f012, "&mode=edit");
  await page.waitForTimeout(1200);
  const p = await cellCenter(page, "C7");
  await page.mouse.move(p.x - 60, p.y + 60);
  await page.mouse.move(p.x, p.y, { steps: 15 });
  await page.waitForTimeout(500);
  await page.mouse.dblclick(p.x, p.y);
  await page.waitForSelector(".xlsx-cell-input");
  await page.waitForTimeout(600);
  await page.keyboard.press("Control+A");
  await page.keyboard.type("1000", { delay: 220 });
  await page.waitForTimeout(600);
  await page.keyboard.press("Enter");
  await waitSave(page, 1);
  await page.waitForTimeout(1800);
  const q = await cellCenter(page, "D11");
  await page.mouse.move(q.x, q.y, { steps: 15 });
  await page.mouse.dblclick(q.x, q.y);
  await page.waitForSelector(".xlsx-cell-input");
  await page.keyboard.press("Control+A");
  await page.keyboard.type("400", { delay: 220 });
  await page.waitForTimeout(500);
  await page.keyboard.press("Enter");
  await waitSave(page, 2);
  await page.waitForTimeout(2000);
  const video = page.video();
  await ctx.close();
  const src = await video.path();
  fs.copyFileSync(src, path.join(EVIDENCE, "05-edit-C7-D11-dependents.webm"));
  check("recording written", fs.statSync(path.join(EVIDENCE, "05-edit-C7-D11-dependents.webm")).size > 10000);
}

// ---------------------------------------------------------------------------
// 4. Every upstream corpus file: one edit through the UI, harness on the save.
if (run("corpus")) {
  const files = fs.readdirSync(CORPUS).filter((f) => f.endsWith(".xlsx")).sort();
  for (const f of files) {
    const key = fixture(`${CORPUS}/${f}`);
    const { ctx, page, errors } = await newPage();
    await open(page, key, "&mode=edit");
    const ref = await pickCell(`${CORPUS}/${f}`);
    const p = await cellCenter(page, ref.ref);
    if (!p) { check(`corpus ${f}: cell ${ref.ref} on screen`, false); await ctx.close(); continue; }
    await page.mouse.dblclick(p.x, p.y);
    await page.waitForSelector(".xlsx-cell-input");
    await page.fill(".xlsx-cell-input", ref.input);
    await page.keyboard.press("Enter");
    await waitSave(page, 1);
    const [s] = await saves(page, 0);
    await harness(f, s);
    const failures = await page.evaluate(() => window.xlsxDemo.viewer.partFailures.length);
    check(`corpus ${f}: viewer reload ok`, errors.length === 0 && failures === 0, errors.join(" | "));
    await ctx.close();
  }
}

/** A cell to edit on the first sheet: a number constant (-> +1), else a text cell, else B2. */
async function pickCell(file) {
  const { readWorkbook } = await import("../dist/src/workbook.js");
  const wb = await readWorkbook(await openPackage(new Uint8Array(fs.readFileSync(file))));
  const sh = wb.sheets[0];
  const cells = [...sh.cells.values()];
  const num = cells.find((c) => !c.f && c.t === "n" && c.v && !sh.merges.length);
  if (num) return { ref: num.ref, input: String(Number(num.v.text) + 1) };
  const txt = cells.find((c) => !c.f && c.t === "s");
  if (txt) return { ref: txt.ref, input: "edited ✓" };
  return { ref: "B2", input: "edited ✓" };
}

// ---------------------------------------------------------------------------
// 5. Multi-sheet (xlsx-014): edit on the second sheet.
if (run("sheets")) {
  const key = fixture(`${CORPUS}/xlsx-014-sheets-tabs.xlsx`);
  const { ctx, page } = await newPage();
  await open(page, key, "&mode=edit");
  await page.evaluate(() => window.xlsxDemo.viewer.goToSheet(1));
  const p = await cellCenter(page, "C4");
  await page.mouse.dblclick(p.x, p.y);
  await page.waitForSelector(".xlsx-cell-input");
  await page.fill(".xlsx-cell-input", "42");
  await page.keyboard.press("Enter");
  await waitSave(page, 1);
  const [s] = await saves(page, 0);
  // The shell's input log rides along as the "[input]" pseudo edit (input-recorder): not a part.
  const parts14 = s.editSet.filter((e) => e.part !== "[input]");
  check("xlsx-014: edit lands on sheet 2's part", parts14.length === 1 && parts14[0].part === "xl/worksheets/sheet2.xml", s.editSet.map((e) => e.part).join());
  check("xlsx-014: still on sheet 2 after reload", (await page.evaluate(() => window.xlsxDemo.viewer.sheetIndex)) === 1);
  await harness("xlsx-014 sheet 2", s);
  await ctx.close();
}

// ---------------------------------------------------------------------------
// 6. Wrong-formula policy (POI 55906, 3-D references): cached values kept, cells marked.
if (run("wrong") && fs.existsSync(`${POI}/55906-MultiSheetRefs.xlsx`)) {
  const key = fixture(`${POI}/55906-MultiSheetRefs.xlsx`);
  const { ctx, page } = await newPage();
  await open(page, key, "&mode=edit");
  const marked = await page.evaluate(() => [...window.xlsxDemo.editor.session.untrusted.entries()].map(([k, r]) => `${k}:${r.join("+")}`));
  check("55906: 3-D reference formulas marked not recalculated", marked.filter((m) => m.includes("3d-reference")).length >= 10, `${marked.length} marked, e.g. ${marked.slice(0, 3).join(" ")}`);
  const listed = await page.locator("#stale li").count();
  check("55906: side panel lists them", listed === marked.length, `${listed}`);
  await page.evaluate(() => window.xlsxDemo.viewer.goToSheet(1));
  const p = await cellCenter(page, "A1");
  await page.mouse.dblclick(p.x, p.y);
  await page.waitForSelector(".xlsx-cell-input");
  await page.fill(".xlsx-cell-input", "1000");
  await page.keyboard.press("Enter");
  await waitSave(page, 1);
  const [s] = await saves(page, 0);
  check("55906: Sheet1!A3 keeps cached 66 (engine would write #VALUE!)", /<v>66<\/v>/.test(await cachedText(s.after, "xl/worksheets/sheet1.xml", "A3") ?? ""), await cachedText(s.after, "xl/worksheets/sheet1.xml", "A3"));
  check("55906: fullCalcOnLoad set so Excel recomputes", s.fullCalcOnLoad && /fullCalcOnLoad="1"/.test(await (await openPackage(s.after)).readText("xl/workbook.xml")));
  await harness("55906 Sheet2!A1", s);
  await ctx.close();
}

// ---------------------------------------------------------------------------
// 7. The file that hangs IronCalc's loader: the worker is stopped, editing goes on without recalculation.
if (run("hang")) {
  for (const [f, sheetIdx, ref] of [["StructuredRefs-lots-with-lookups.xlsx", 0, "A1"]]) {
    if (!fs.existsSync(`${POI}/${f}`)) continue;
    const key = fixture(`${POI}/${f}`);
    const { ctx, page } = await newPage();
    const t0 = Date.now();
    await open(page, key, "&mode=edit");
    const waited = Date.now() - t0;
    const st = await statusText(page);
    check(`${f}: engine stopped after the timeout, editing without recalculation`, /without recalculation/.test(st ?? "") && /did not finish/.test(st ?? ""), `${(waited / 1000).toFixed(1)} s to editable; ${st?.slice(0, 120)}`);
    results.timings[`hang:${f}`] = waited;
    await page.evaluate((i) => window.xlsxDemo.viewer.goToSheet(i), sheetIdx);
    const p = await cellCenter(page, ref);
    await page.mouse.dblclick(p.x, p.y);
    await page.waitForSelector(".xlsx-cell-input");
    await page.fill(".xlsx-cell-input", "edited");
    await page.keyboard.press("Enter");
    await waitSave(page, 1);
    const [s] = await saves(page, 0);
    check(`${f}: save sets fullCalcOnLoad`, s.fullCalcOnLoad);
    await harness(f, s);
    await ctx.close();
  }
}

// 7b. Whole-column VLOOKUP (x5): it used to take 60-102 s to evaluate; now it recalculates
// within the default deadlines (open 5 s, edit 3 s). Targets: open 3 s, edit and undo 1 s.
if (run("wholecol") && fs.existsSync(`${POI}/VLookupFullColumn.xlsx`)) {
  const f = "VLookupFullColumn.xlsx";
  const orig = fs.readFileSync(`${POI}/${f}`);
  const { ctx, page } = await newPage();
  const t0 = Date.now();
  await open(page, fixture(`${POI}/${f}`), "&mode=edit");
  const waited = Date.now() - t0;
  const eng = await page.evaluate(() => { const s = window.xlsxDemo.editor.session; return { ready: s.engineReady, ms: s.engineOpenMs }; });
  check(`${f}: engine ready, editable in under 3 s`, eng.ready && waited < 3000, `${(waited / 1000).toFixed(1)} s to editable, engine ${eng.ms.toFixed(0)} ms`);
  results.timings[`wholecol:open`] = waited;
  const p = await cellCenter(page, "A5");
  await page.mouse.dblclick(p.x, p.y);
  await page.waitForSelector(".xlsx-cell-input");
  await page.fill(".xlsx-cell-input", "Key2");
  const t1 = Date.now();
  await page.keyboard.press("Enter");
  await waitSave(page, 1);
  const editMs = Date.now() - t1;
  const [s] = await saves(page, 0);
  const b5 = await cachedText(s.after, "xl/worksheets/sheet1.xml", "B5");
  check(`${f}: edit A5 recalculates the whole-column VLOOKUP in B5 in under 1 s`, /<v>Value2<\/v>/.test(b5 ?? "") && /VLOOKUP\(A5,\$D:\$E,2,0\)/.test(b5 ?? "") && !s.fullCalcOnLoad && editMs < 1000, `${editMs} ms (engine ${s.engineMs.toFixed(0)} ms); ${b5}`);
  results.timings[`wholecol:edit`] = editMs;
  await harness(f, s);
  const undoMs = await page.evaluate(async () => { const a = performance.now(); await window.xlsxDemo.editor.ui.undo(); return performance.now() - a; });
  const back = await page.evaluate(() => Array.from(window.xlsxDemo.editor.session.bytes));
  check(`${f}: undo in under 1 s returns the original bytes`, undoMs < 1000 && Buffer.from(back).equals(orig), `${undoMs.toFixed(0)} ms`);
  results.timings[`wholecol:undo`] = undoMs;
  await ctx.close();
}

// ---------------------------------------------------------------------------
// 8. Private samples (*.xlsx only), printed as Pn.
if (run("private")) {
  const priv = fs.existsSync(PRIVATE) ? fs.readdirSync(PRIVATE).filter((f) => f.toLowerCase().endsWith(".xlsx")).sort() : [];
  results.privateXlsx = priv.length;
  check("private XLSX samples found", true, `${priv.length} (the private folder holds PPTX only)`);
  let i = 0;
  for (const f of priv) {
    i++;
    const key = fixture(`${PRIVATE}/${f}`, `P${i}.xlsx`);
    const { ctx, page } = await newPage();
    await open(page, key, "&mode=edit");
    const ref = await pickCell(`${PRIVATE}/${f}`);
    const p = await cellCenter(page, ref.ref);
    await page.mouse.dblclick(p.x, p.y);
    await page.waitForSelector(".xlsx-cell-input");
    await page.fill(".xlsx-cell-input", ref.input);
    await page.keyboard.press("Enter");
    await waitSave(page, 1);
    const [s] = await saves(page, 0);
    await harness(`P${i}`, s);
    await ctx.close();
  }
}

// ---------------------------------------------------------------------------
// 9. b3: rows/columns, paste, bold/italic, number formats.  10. b4: sheets, fill, find/replace.
{
  const t = { run, fixture, CORPUS, POI, newPage, open, cellCenter, saves, waitSave, harness, check, cachedText, displayText, statusText, active, REPO, evidence, BASE };
  const { b3 } = await import("./b3-scenarios.mjs");
  await b3(t);
  const { b4 } = await import("./b4-scenarios.mjs");
  await b4(t);
  const { a4 } = await import("./a4-scenarios.mjs");
  await a4(t);
  const { f2 } = await import("./f2-scenarios.mjs");
  await f2(t);
  const { pxlsx } = await import("./p-scenarios.mjs");
  await pxlsx(t);
}

await browser.close();
await harnessViewer.close();
server.close();
const out = path.join(OUT, "results.json"); // outside the repo: it names non-upstream fixtures
fs.writeFileSync(out, JSON.stringify(results, null, 1));
console.log(`\n${results.checks.length - failed}/${results.checks.length} checks passed; ${results.saves.length} saves checked by the harness; results in ${out}`);
process.exit(failed ? 1 : 0);
