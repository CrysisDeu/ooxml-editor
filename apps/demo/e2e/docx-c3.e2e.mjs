// E2E for the c3 actions: bold/italic/underline, lists, table cells, paste,
// in headless Chromium. Same env as docx.e2e.mjs (OOXML_CHROMIUM,
// OOXML_DOCX_CORPUS, OOXML_E2E_OUT, OOXML_SCRATCH). Every save is checked with
// harness rules L1-L8.
import { test, before, after } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { chromium } from "playwright-core";
import { checkRoundtrip, parseEdit } from "../../../packages/roundtrip-harness/dist/src/check.js";
import { openViewer } from "../../../packages/roundtrip-harness/dist/src/viewer.js";
import { startServer } from "../server.mjs";
import { rb } from "./ribbon.mjs";
// The input log rides with the declaration (input-recorder; roundtrip-harness input-ops.ts): keys are compared without it.
const noOps = (d) => d.filter((x) => !/^\[(ops|input)\]#/.test(x));

const here = path.dirname(fileURLToPath(import.meta.url));
const repo = path.resolve(here, "../../..");
const FIX = path.join(repo, "packages/opc-patch/test/fixtures/docx-001-type-scale.docx");
const CORPUS = process.env.OOXML_DOCX_CORPUS ?? path.resolve(repo, "../ooxml-edit-estimate/src/packages/docx/public/corpus");
const OUT = process.env.OOXML_E2E_OUT ?? fs.mkdtempSync(path.join(os.tmpdir(), "ooxml-docx-c3-"));
if (path.resolve(OUT).startsWith(repo + path.sep)) throw new Error("OOXML_E2E_OUT must be outside the repository");
fs.mkdirSync(OUT, { recursive: true });
const corpus = (name) => path.join(CORPUS, name);
const hasCorpus = fs.existsSync(corpus("docx-008-numbering.docx"));

/** "part#el{a,b}" with the keys sorted, for comparing declarations. */
const normDecl = (ds) => noOps(ds).map((d) => d.replace(/\{(.*)\}$/, (_, k) => `{${k.split(",").sort().join(",")}}`)).sort();

let server, browser, base;
const results = [];
let harnessViewer;
before(async () => {
  server = await startServer(0);
  base = `http://127.0.0.1:${server.address().port}/`;
  browser = await chromium.launch({ executablePath: process.env.OOXML_CHROMIUM });
  harnessViewer = await openViewer(); // L9/L10 for DOCX (a5)
});
after(async () => {
  await harnessViewer?.close();
  fs.writeFileSync(path.join(OUT, "results-c3.json"), JSON.stringify(results, null, 1));
  await browser?.close();
  server?.close();
});

async function open(file) {
  const ctx = await browser.newContext({ viewport: { width: 1100, height: 1000 }, permissions: ["clipboard-read", "clipboard-write"] });
  const page = await ctx.newPage();
  await page.goto(base);
  await page.setInputFiles("#pick", file);
  await page.waitForFunction(() => window.__docx.editor, null, { timeout: 120_000 });
  return page;
}
const ed = (page, fn, arg) => page.evaluate(([src, a]) => new Function("e", "a", `return (${src})(e, a)`)(window.__docx.editor, a), [fn.toString(), arg]);
const idle = (page) => page.evaluate(() => window.__docx.editor.idle());
const xml = (page) => page.evaluate(() => window.__docx.editor.partText());
const paraSrc = (page, i) => ed(page, (e, i) => e.dt.src(i), i);
/** First paragraph whose text contains `needle`. */
const find = (page, needle) => ed(page, (e, n) => { for (let i = 0; i < e.paraCount; i++) if (e.paraText(i).includes(n)) return i; return -1; }, needle);

async function saveAndCheck(page, name, original, opt = {}) {
  const declared = await ed(page, (e) => e.declaredEdits());
  if (opt.keys) assert.deepEqual(normDecl(declared), normDecl(opt.keys), "declared keys come from the editor's operations");
  const [dl] = await Promise.all([page.waitForEvent("download"), rb(page).click("#save")]);
  const out = path.join(OUT, name);
  await dl.saveAs(out);
  const rows = await checkRoundtrip(new Uint8Array(fs.readFileSync(original)), new Uint8Array(fs.readFileSync(out)), { edits: declared.map(parseEdit), reopen: true, viewer: harnessViewer, scratch: process.env.OOXML_SCRATCH ?? os.tmpdir() });
  results.push({ name, declared, rules: Object.fromEntries(rows.map((r) => [r.id.split(" ")[0], r.status])) });
  const failed = rows.filter((r) => r.status === "FAIL");
  assert.deepEqual(failed, [], `${name}: ${failed.map((r) => `${r.id} ${r.detail}`).join("; ")}`);
  return out;
}

test("bold, italic, underline on a selection; undo; save", async () => {
  const page = await open(FIX);
  const i = await find(page, "This paragraph is set in 9 point");
  const runCount0 = ((await paraSrc(page, i)).match(/<w:r[ >]/g) ?? []).length;
  // Select "paragraph" (offset 5..14) with Shift+Right.
  await ed(page, (e, i) => e.setCaret({ i, o: 5 }), i);
  for (let k = 0; k < 9; k++) await page.keyboard.press("Shift+ArrowRight");
  assert.equal(await ed(page, (e) => e.state.selection), "paragraph");
  await page.keyboard.press("Control+b");
  await idle(page);
  let src = await paraSrc(page, i);
  assert.equal(((src.match(/<w:r[ >]/g) ?? []).length), runCount0 + 2, "run split at both edges");
  assert.match(src, /<w:rPr>(?:(?!<\/w:rPr>).)*<w:b\/>(?:(?!<\/w:rPr>).)*<\/w:rPr><w:t>paragraph<\/w:t>/);
  assert.equal(await ed(page, (e) => e.state.selection), "paragraph", "selection kept");
  // The redraw shows it bold.
  const bold = await page.evaluate(async () => {
    const d = window.__docx.doc;
    const runs = await d.collectPageRuns(0, { width: Math.round(d.pageSize(0).widthPt * 96 / 72) });
    return runs.find((r) => r.text === "paragraph")?.font ?? null;
  });
  assert.match(bold ?? "", /bold|[6-9]00/);
  await page.screenshot({ path: path.join(OUT, "c3-bold.png") });
  await page.keyboard.press("Control+i");
  await page.keyboard.press("Control+u");
  await idle(page);
  src = await paraSrc(page, i);
  assert.match(src, /<w:b\/><w:i\/>.*<w:u w:val="single"\/>.*<\/w:rPr><w:t>paragraph<\/w:t>/);
  // Toggle bold off again: only w:b goes.
  await page.keyboard.press("Control+b");
  await idle(page);
  src = await paraSrc(page, i);
  assert.ok(!/<w:b\/>/.test(src.slice(0, src.indexOf("<w:t>paragraph</w:t>")).split("<w:r").pop()), "bold removed");
  assert.match(src, /<w:i\/>.*<w:u w:val="single"\/>.*<\/w:rPr><w:t>paragraph<\/w:t>/);
  // Undo four times: back to the original paragraph.
  const orig = await ed(page, (e) => e.done[0].before.text);
  for (let k = 0; k < 4; k++) await page.keyboard.press("Control+z");
  await idle(page);
  assert.equal(await xml(page), orig);
  await page.keyboard.press("Control+Shift+z");
  await page.keyboard.press("Control+Shift+z");
  await idle(page);
  await saveAndCheck(page, "c3-bold-italic.docx", FIX, { keys: ["word/document.xml#w:body{rpr:p:6@5-14}"] });
  await page.context().close();
});

test("lists: Enter continues, Tab/Shift+Tab change level, Enter on empty item ends, toggle reuses w:num", { skip: !hasCorpus }, async () => {
  const file = corpus("docx-008-numbering.docx");
  const page = await open(file);
  const i = await find(page, "The count continues from item to item");
  const np = (s) => /<w:numPr>.*?<\/w:numPr>/.exec(s)?.[0] ?? null;
  const itemNumPr = np(await paraSrc(page, i));
  assert.ok(itemNumPr);
  await ed(page, (e, i) => e.setCaret({ i, o: e.paraText(i).length }), i);
  await page.keyboard.press("Enter");
  await page.keyboard.type("New item");
  await idle(page);
  assert.equal(np(await paraSrc(page, i + 1)), itemNumPr, "Enter copies w:numPr");
  // Tab: one level deeper (the list defines level 1); Shift+Tab back.
  await page.keyboard.press("Tab");
  await idle(page);
  assert.match(await paraSrc(page, i + 1), /<w:ilvl w:val="1"\/><w:numId w:val="1"\/>/);
  assert.equal(await ed(page, (e, i) => e.r.lists.get(i)?.level, i + 1), 1, "viewer numbers it at level 1");
  await page.screenshot({ path: path.join(OUT, "c3-list-level.png") });
  await page.keyboard.press("Shift+Tab");
  await idle(page);
  assert.match(await paraSrc(page, i + 1), /<w:ilvl w:val="0"\/><w:numId w:val="1"\/>/);
  // Enter twice: the second Enter on the empty item ends the list.
  await ed(page, (e, i) => e.setCaret({ i, o: e.paraText(i).length }), i + 1);
  await page.keyboard.press("Enter");
  await page.keyboard.press("Enter");
  await idle(page);
  assert.equal(await ed(page, (e, i) => e.paraText(i), i + 2), "");
  assert.equal(np(await paraSrc(page, i + 2)), null, "numPr removed");
  assert.equal(await ed(page, (e, i) => e.r.lists.has(i), i + 2), false);
  // Toggle a bullet list on a plain paragraph: reuses the existing bullet w:num 2.
  await page.keyboard.type("Bullet me");
  await page.keyboard.press("Control+Shift+8");
  await idle(page);
  assert.match(await paraSrc(page, i + 2), /<w:numPr><w:ilvl w:val="0"\/><w:numId w:val="2"\/><\/w:numPr>/);
  assert.deepEqual(await ed(page, (e) => e.state.editedParts), ["word/document.xml"], "numbering.xml unchanged");
  await saveAndCheck(page, "c3-lists-008.docx", file, { keys: ["word/document.xml#w:body{p:+2,ppr:+2}"] });
  await page.context().close();
});

test("lists: a file with no bullet definition gets exactly one new w:abstractNum + w:num", { skip: !hasCorpus }, async () => {
  const file = corpus("docx-028-paper-furniture.docx");
  const page = await open(file);
  const i = await ed(page, (e) => { for (let i = 0; i < e.paraCount; i++) if (e.paraText(i).length > 5 && e.editable(i) && !e.listOf(i)) return i; return -1; });
  await ed(page, (e, i) => e.setCaret({ i, o: 1 }), i);
  await rb(page).click("#list");
  await idle(page);
  const parts = await ed(page, (e) => e.state.editedParts);
  assert.deepEqual(parts, ["word/document.xml", "word/numbering.xml"]);
  const num = await ed(page, (e) => e.num.cur);
  const orig = await ed(page, (e) => e.num.orig);
  assert.equal((num.match(/<w:abstractNum /g) ?? []).length, (orig.match(/<w:abstractNum /g) ?? []).length + 1);
  assert.equal((num.match(/<w:num /g) ?? []).length, (orig.match(/<w:num /g) ?? []).length + 1);
  assert.ok(await ed(page, (e, i) => e.r.lists.has(i), i), "viewer numbers the paragraph");
  // A second paragraph reuses the new definition.
  await ed(page, (e, i) => e.setCaret({ i: i + 1, o: 0 }), i);
  if (!(await ed(page, (e, i) => e.listOf(i + 1), i))) {
    await rb(page).click("#list");
    await idle(page);
  }
  assert.equal(((await ed(page, (e) => e.num.cur)).match(/<w:num /g) ?? []).length, (orig.match(/<w:num /g) ?? []).length + 1);
  await saveAndCheck(page, "c3-lists-028-new-def.docx", file, { keys: ["word/document.xml#w:body{ppr:p:0,ppr:p:1}", "word/numbering.xml#w:numbering{abstractNum:1,num:2}"] });
  // Undo removes the definition again.
  for (let k = 0; k < 2; k++) await page.keyboard.press("Control+z");
  await idle(page);
  assert.deepEqual(await ed(page, (e) => e.state.editedParts), []);
  await page.context().close();
});

test("table cells: type in a cell, Tab selects the next cell, Shift+Tab the previous", { skip: !hasCorpus }, async () => {
  const file = corpus("docx-003-table-iso-216.docx");
  const page = await open(file);
  const cell = await ed(page, (e) => { for (let i = 0; i < e.paraCount; i++) if (e.inCell(i) && e.editable(i) && e.paraText(i).length > 1) return i; return -1; });
  assert.ok(cell >= 0);
  // Click on the cell's text.
  const pt = await ed(page, (e, i) => e.setCaret({ i, o: 1 }).then(() => e.caretGeometry()), cell);
  const box = await page.locator(`.page[data-page="${pt.page}"]`).boundingBox();
  await page.mouse.click(box.x + pt.x + 1, box.y + pt.y + pt.h / 2);
  await idle(page);
  assert.equal((await ed(page, (e) => e.state.caret)).i, cell);
  const t0 = await ed(page, (e, i) => e.paraText(i), cell);
  await page.keyboard.press("End");
  await page.keyboard.type(" +1");
  await idle(page);
  assert.equal(await ed(page, (e, i) => e.paraText(i), cell), t0 + " +1");
  await page.keyboard.press("Tab");
  const sel = await ed(page, (e) => ({ caret: e.state.caret, selection: e.state.selection }));
  assert.notEqual(sel.caret.i, cell);
  const nextText = await ed(page, (e, i) => e.paraText(i), sel.caret.i);
  assert.equal(sel.selection, nextText, "Tab selects the next cell's text");
  const rPrOf = (src) => /<w:r[ >](?:(?!<\/w:r>).)*?(<w:rPr>.*?<\/w:rPr>|)<w:t/.exec(src)?.[1] ?? "";
  const rPr0 = rPrOf(await paraSrc(page, sel.caret.i));
  await page.keyboard.type("X");
  await idle(page);
  assert.equal(await ed(page, (e, i) => e.paraText(i), sel.caret.i), "X");
  assert.equal(rPrOf(await paraSrc(page, sel.caret.i)), rPr0, "typing over the cell keeps its run format");
  await page.screenshot({ path: path.join(OUT, "c3-table.png") });
  await page.keyboard.press("Shift+Tab");
  assert.equal((await ed(page, (e) => e.state.caret)).i, cell);
  await saveAndCheck(page, "c3-table-003.docx", file, { keys: ["word/document.xml#w:body{p:3,p:4}"] });
  await page.context().close();
});

test("copy and paste plain text inside and between paragraphs; one undo step per paste", async () => {
  const page = await open(FIX);
  const a = await find(page, "Captions are 8 point");
  const t = (i) => ed(page, (e, i) => e.paraText(i), i);
  const ta = await t(a), tb = await t(a + 1);
  // Select from the middle of paragraph a into paragraph a+1 and copy (Ctrl+C).
  await ed(page, (e, p) => e.setCaret({ i: p.a + 1, o: 5 }, { i: p.a, o: 9 }), { a });
  const copied = await ed(page, (e) => e.state.selection);
  assert.equal(copied, ta.slice(9) + "\n" + tb.slice(0, 5));
  await page.keyboard.press("Control+c");
  const clip = await page.evaluate(() => navigator.clipboard.readText());
  assert.equal(clip, copied);
  // Paste at the start of another paragraph: two paragraphs come out of one paste.
  const c = await find(page, "Space before 0 pt");
  const tc = await t(c);
  const count0 = await ed(page, (e) => e.paraCount);
  await ed(page, (e, c) => e.setCaret({ i: c, o: 0 }), c);
  const undo0 = await ed(page, (e) => e.done.length);
  await page.keyboard.press("Control+v");
  await idle(page);
  assert.equal(await ed(page, (e) => e.paraCount), count0 + 1);
  assert.equal(await t(c), ta.slice(9));
  assert.equal(await t(c + 1), tb.slice(0, 5) + tc);
  assert.equal(await ed(page, (e) => e.done.length), undo0 + 1, "one undo step");
  await page.screenshot({ path: path.join(OUT, "c3-paste.png") });
  await page.keyboard.press("Control+z");
  await idle(page);
  assert.equal(await ed(page, (e) => e.paraCount), count0);
  assert.equal(await t(c), tc);
  // Paste inside a paragraph, replacing a selection (synthetic paste event: same handler).
  await ed(page, (e, c) => e.setCaret({ i: c, o: 5 }, { i: c, o: 0 }), c);
  await page.evaluate(() => {
    const dt = new DataTransfer();
    dt.setData("text/plain", "PASTED");
    document.querySelector(".docx-ime").dispatchEvent(new ClipboardEvent("paste", { clipboardData: dt, bubbles: true, cancelable: true }));
  });
  await idle(page);
  assert.equal(await t(c), "PASTED" + tc.slice(5));
  await saveAndCheck(page, "c3-paste.docx", FIX, { keys: ["word/document.xml#w:body{p:12}"] });
  await page.context().close();
});

test("view-only mode still loads no editor code and shows no format buttons", async () => {
  const ctx = await browser.newContext();
  const page = await ctx.newPage();
  const seen = [];
  page.on("request", (r) => {
    const u = new URL(r.url());
    if (u.origin === new URL(base).origin && !u.pathname.startsWith("/vendor/")) seen.push(u.pathname);
  });
  await page.goto(base + "?mode=view");
  await page.setInputFiles("#pick", FIX);
  await page.waitForFunction(() => window.__docx.doc);
  assert.ok(!seen.some((p) => p.includes("docx-editor") || p.startsWith("/chunks/")), seen.join(" "));
  for (const id of ["bold", "italic", "underline", "list", "save"]) assert.ok(await page.locator(`#${id}`).evaluate((b) => b.classList.contains("hide")));
  results.push({ name: "view-only-requests", requests: seen });
  await ctx.close();
});


test("list: Tab on the first item moves the whole list (Word), only numbering.xml changes", { skip: !hasCorpus }, async () => {
  const file = corpus("docx-008-numbering.docx");
  const page = await open(file);
  const first = await ed(page, (e) => { for (let i = 0; i < e.paraCount; i++) if (e.listOf(i) && (i === 0 || !e.listOf(i - 1))) return i; return -1; });
  const numId = await ed(page, (e, i) => e.listOf(i).numId, first);
  const doc0 = await ed(page, (e) => e.dt.text);
  const num0 = await ed(page, (e) => e.num.cur);
  const xs = async () => page.evaluate(async (first) => {
    const e = window.__docx.editor;
    return e.positionsOf(e.toRendered(first))[0].x;
  }, first);
  const x0 = await xs();
  await ed(page, (e, i) => e.setCaret({ i, o: 0 }), first);
  await page.keyboard.press("Tab");
  await idle(page);
  assert.equal(await ed(page, (e) => e.dt.text), doc0, "no paragraph changed: the level stays");
  assert.equal(await ed(page, (e, i) => e.r.lists.get(i)?.level, first), 0);
  const num1 = await ed(page, (e) => e.num.cur);
  assert.notEqual(num1, num0);
  assert.match(num1, /<w:ind w:left="2769" w:hanging="2409"\/>/, "level 0 left indent 2409 + 360");
  const x1 = await xs();
  assert.ok(Math.abs(x1 - x0 - 24) < 1.5, `text moved right by 360 twips = 24 px: ${x0} -> ${x1}`);
  await page.screenshot({ path: path.join(OUT, "c3-list-first-tab.png") });
  // Shift+Tab moves it back: numbering.xml returns to its original bytes.
  await page.keyboard.press("Shift+Tab");
  await idle(page);
  assert.equal(await ed(page, (e) => e.num.cur), num0);
  await page.keyboard.press("Tab");
  await idle(page);
  void numId;
  await saveAndCheck(page, "c3-list-first-tab-008.docx", file, { keys: ["word/numbering.xml#w:numbering{abstractNum:0}"] });
  await page.context().close();
});

test("table: Tab in the last cell adds a row (Word), copying w:trPr / w:tcPr; typing goes into the new row", { skip: !hasCorpus }, async () => {
  const file = corpus("docx-003-table-iso-216.docx");
  const page = await open(file);
  const last = await ed(page, (e) => { let l = -1; for (let i = 0; i < e.paraCount; i++) if (e.inCell(i)) l = i; else if (l >= 0) break; return l; });
  const rows0 = await ed(page, (e) => (e.dt.text.match(/<w:tr[ >]/g) ?? []).length);
  const lastRow = await ed(page, (e) => { const t = e.dt.text; const a = t.lastIndexOf("<w:tr", t.indexOf("</w:tbl>")); return t.slice(a, t.indexOf("</w:tr>", a) + 7); });
  await ed(page, (e, i) => e.setCaret({ i, o: e.paraText(i).length }), last);
  await page.keyboard.press("Tab");
  await idle(page);
  assert.equal(await ed(page, (e) => (e.dt.text.match(/<w:tr[ >]/g) ?? []).length), rows0 + 1);
  assert.equal((await ed(page, (e) => e.state.caret)).i, last + 1, "caret in the new row's first cell");
  const newRow = await ed(page, (e) => { const t = e.dt.text; const a = t.lastIndexOf("<w:tr", t.indexOf("</w:tbl>")); return t.slice(a, t.indexOf("</w:tr>", a) + 7); });
  const trPr = /<w:trPr>.*?<\/w:trPr>|<w:trPr\/>/.exec(lastRow)?.[0];
  if (trPr) assert.ok(newRow.includes(trPr), "w:trPr copied");
  for (const tcPr of lastRow.match(/<w:tcPr>.*?<\/w:tcPr>/g) ?? []) assert.ok(newRow.includes(tcPr.replace(/<w:vMerge[^>]*\/>/, "")), "w:tcPr copied");
  const cells = (lastRow.match(/<w:tc>/g) ?? []).length;
  assert.equal((newRow.match(/<w:tc>/g) ?? []).length, cells);
  await page.keyboard.type("A11");
  await page.keyboard.press("Tab");
  await page.keyboard.type("18");
  await idle(page);
  assert.equal(await ed(page, (e, i) => e.paraText(i), last + 1), "A11");
  assert.equal(await ed(page, (e, i) => e.paraText(i), last + 2), "18");
  await page.screenshot({ path: path.join(OUT, "c3-table-add-row.png") });
  const out = await saveAndCheck(page, "c3-table-add-row-003.docx", file, { keys: [`word/document.xml#w:body{p:+${cells},tbl:0/tr:+1}`] });
  void out;
  await page.context().close();
});
