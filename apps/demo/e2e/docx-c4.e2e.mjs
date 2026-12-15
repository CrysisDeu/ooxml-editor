// E2E for c4: header/footer editing, comments and tracked changes kept
// intact, empty-paragraph caret measured in the background and cached.
// Env as docx.e2e.mjs; OOXML_DOCX_GEN holds the spike's generated
// word-features.docx (w:ins / w:del) and long-*.docx. Every save: harness L1-L8.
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
const GEN = process.env.OOXML_DOCX_GEN ?? path.resolve(repo, "../ooxml-spikes/docx/public/gen");
const OUT = process.env.OOXML_E2E_OUT ?? fs.mkdtempSync(path.join(os.tmpdir(), "ooxml-docx-c4-"));
if (path.resolve(OUT).startsWith(repo + path.sep)) throw new Error("OOXML_E2E_OUT must be outside the repository");
fs.mkdirSync(OUT, { recursive: true });
const corpus = (n) => path.join(CORPUS, n);
const have = (f) => fs.existsSync(f);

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
  fs.writeFileSync(path.join(OUT, "results-c4.json"), JSON.stringify(results, null, 1));
  await browser?.close();
  server?.close();
});

async function open(file, query = "") {
  const ctx = await browser.newContext({ viewport: { width: 1100, height: 1000 } });
  const page = await ctx.newPage();
  await page.goto(base + query);
  await page.setInputFiles("#pick", file);
  await page.waitForFunction(() => window.__docx.editor, null, { timeout: 120_000 });
  await idle(page);
  return page;
}
const ed = (page, fn, arg) => page.evaluate(([src, a]) => new Function("e", "a", `return (${src})(e, a)`)(window.__docx.editor, a), [fn.toString(), arg]);
const idle = (page) => page.evaluate(() => window.__docx.editor.idle());
const partText = (page, part) => ed(page, (e, p) => e.idle().then(() => e.stories.get(p)?.dt.text ?? null), part);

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

/** Page coordinates of the first rendered run of a story kind on a page. */
async function storyRun(page, pg, kind) {
  return page.evaluate(async ([pg, kind]) => {
    const d = window.__docx.doc;
    const runs = await d.collectPageRuns(pg, { width: Math.round(d.pageSize(pg).widthPt * 96 / 72) });
    const r = runs.find((x) => x.source?.story === kind && x.text.trim().length > 2);
    return r ? { x: r.x, y: r.y, w: r.w, h: r.h, text: r.text } : null;
  }, [pg, kind]);
}
async function clickPage(page, pg, x, y) {
  const el = page.locator(`.page[data-page="${pg}"]`);
  await el.evaluate((n, y) => n.ownerDocument.defaultView.scrollTo(0, n.offsetTop + y - 300), y);
  const box = await el.boundingBox();
  await page.mouse.click(box.x + x, box.y + y);
  await idle(page);
}

test("header and footer: click, type, IME, Enter, undo, back to the body; save", { skip: !have(corpus("docx-009-headers-footers.docx")) }, async () => {
  const file = corpus("docx-009-headers-footers.docx");
  const page = await open(file);
  const h = await storyRun(page, 0, "header");
  await clickPage(page, 0, h.x + h.w - 2, h.y + h.h / 2);
  assert.equal(await ed(page, (e) => e.state.story), "word/header1.xml");
  assert.equal(await page.locator(".docx-story-frame").count(), 1);
  const head0 = await ed(page, (e) => e.paraText(0));
  await ed(page, (e) => e.setCaret({ i: 0, o: e.paraText(0).length }));
  await page.keyboard.type(" (edited)");
  const cdp = await page.context().newCDPSession(page);
  await cdp.send("Input.imeSetComposition", { text: "ye mei", selectionStart: 6, selectionEnd: 6 });
  assert.equal(await page.evaluate(() => window.__docx.editor.stories.get("word/header1.xml").dt.text.includes("ye mei")), false, "nothing written while composing");
  await cdp.send("Input.insertText", { text: "页眉" });
  await idle(page);
  assert.equal(await ed(page, (e) => e.paraText(0)), head0 + " (edited)页眉");
  // The same header part is drawn on page 2 too.
  const onPage2 = await page.evaluate(async () => {
    const d = window.__docx.doc;
    const runs = await d.collectPageRuns(1, { width: Math.round(d.pageSize(1).widthPt * 96 / 72) });
    return runs.filter((r) => r.source?.story === "header").map((r) => r.text).join("");
  });
  assert.match(onPage2, /\(edited\)页眉/);
  await page.screenshot({ path: path.join(OUT, "c4-header.png") });
  // Enter in the header makes a second header paragraph (w:pPr copied); undo takes it back.
  await page.keyboard.press("Enter");
  await page.keyboard.type("Second header line");
  await idle(page);
  assert.equal(await ed(page, (e) => e.paraCount), 2);
  await page.keyboard.press("Control+z"); // the typed line
  await page.keyboard.press("Control+z"); // the Enter
  await idle(page);
  assert.equal(await ed(page, (e) => e.paraCount), 1);
  // Footer.
  const f = await storyRun(page, 0, "footer");
  await clickPage(page, 0, f.x + 2, f.y + f.h / 2);
  assert.equal(await ed(page, (e) => e.state.story), "word/footer1.xml");
  await page.keyboard.type("F:");
  await idle(page);
  assert.match(await partText(page, "word/footer1.xml"), /F:/);
  // Back to the body.
  const b = await page.evaluate(async () => {
    const d = window.__docx.doc;
    const runs = await d.collectPageRuns(0, { width: Math.round(d.pageSize(0).widthPt * 96 / 72) });
    const r = runs.find((x) => x.source?.story === "body" && x.text.trim().length > 3);
    return { x: r.x + 2, y: r.y + r.h / 2 };
  });
  await clickPage(page, 0, b.x, b.y);
  assert.equal(await ed(page, (e) => e.state.story), "word/document.xml");
  await page.keyboard.type("B");
  await idle(page);
  // Undo goes back through the stories: body, then footer.
  await page.keyboard.press("Control+z");
  await page.keyboard.press("Control+z");
  await idle(page);
  assert.ok(!(await partText(page, "word/footer1.xml")).includes("F:"));
  await page.keyboard.press("Control+Shift+z");
  await idle(page);
  assert.match(await partText(page, "word/footer1.xml"), /F:/);
  const parts = await ed(page, (e) => e.state.editedParts);
  assert.deepEqual(parts.sort(), ["word/footer1.xml", "word/header1.xml"]);
  await saveAndCheck(page, "c4-header-footer-009.docx", file, { keys: ["word/footer1.xml#w:ftr{p:0}", "word/header1.xml#w:hdr{p:0}"] });
  await page.context().close();
});

test("sections with their own headers: the click picks the part drawn on that page", { skip: !have(corpus("docx-033-article-sections.docx")) }, async () => {
  const file = corpus("docx-033-article-sections.docx");
  const page = await open(file);
  const seen = [];
  for (const pg of [0, 1]) {
    const h = await storyRun(page, pg, "header");
    if (!h) continue;
    await clickPage(page, pg, h.x + 2, h.y + h.h / 2);
    const st = await ed(page, (e) => e.state.story);
    seen.push(st);
    const expect = await page.evaluate(async ([pg, text]) => text, [pg, h.text]);
    assert.ok((await ed(page, (e) => [...Array(e.paraCount).keys()].map((i) => e.paraText(i)).join("\n"))).includes(expect.trim()), `page ${pg} header text is in ${st}`);
    await page.keyboard.type("~");
  }
  await idle(page);
  results.push({ name: "c4-sections-033", parts: seen });
  assert.ok(seen.length === 2 && seen[0] !== seen[1], `different header parts: ${seen}`);
  await saveAndCheck(page, "c4-sections-033.docx", file, { keys: ["word/header1.xml#w:hdr{p:0}", "word/header3.xml#w:hdr{p:0}"] });
  await page.context().close();
});

const count = (s, re) => (s.match(re) ?? []).length;

test("comments: typing next to a comment range and Enter inside it keep every marker", { skip: !have(corpus("docx-066-cell-clipping.docx")) }, async () => {
  const file = corpus("docx-066-cell-clipping.docx");
  const page = await open(file);
  const before = await partText(page, "word/document.xml");
  const i = await ed(page, (e) => { for (let i = 0; i < e.paraCount; i++) if (e.dt.src(i).includes("commentRangeStart")) return i; return -1; });
  const src = await ed(page, (e, i) => e.dt.src(i), i);
  const markers = (s) => [count(s, /<w:commentRangeStart w:id="0"\/>/g), count(s, /<w:commentRangeEnd w:id="0"\/>/g), count(s, /<w:commentReference w:id="0"\/>/g)];
  assert.deepEqual(markers(before), [1, 1, 1]);
  // The comment starts after the first run: type at that boundary, and at the paragraph end (after the reference).
  const at = await ed(page, (e, i) => e.paraText(i).indexOf("A1 line 1 of 3") + "A1 line 1 of 3".length, i);
  await ed(page, (e, p) => e.setCaret(p), { i, o: at });
  await page.keyboard.type("<");
  await ed(page, (e, i) => e.setCaret({ i, o: e.paraText(i).length }), i);
  await page.keyboard.type(">");
  await idle(page);
  let now = await partText(page, "word/document.xml");
  assert.deepEqual(markers(now), [1, 1, 1]);
  // Text at the range start joins the run before the start marker; at the paragraph end
  // (after the zero-width reference run) it joins the last text run, inside the range.
  assert.match(now, /A1 line 1 of 3&lt;<\/w:t><\/w:r><w:commentRangeStart w:id="0"\/>/);
  assert.match(now, /A1 line 3, hidden&gt;<\/w:t><\/w:r><w:commentRangeEnd w:id="0"\/><w:r><w:commentReference w:id="0"\/><\/w:r><\/w:p>/);
  // Enter inside the commented text: start stays in the first half, end + reference in the second.
  await ed(page, (e, p) => e.setCaret(p), { i, o: at + 1 + 3 }); // inside "A1 line 2"
  await page.keyboard.press("Enter");
  await idle(page);
  now = await partText(page, "word/document.xml");
  assert.deepEqual(markers(now), [1, 1, 1]);
  assert.ok((await ed(page, (e, i) => e.dt.src(i), i)).includes("commentRangeStart"));
  assert.ok((await ed(page, (e, i) => e.dt.src(i + 1), i)).includes("commentRangeEnd"));
  assert.deepEqual(await ed(page, (e) => e.state.editedParts), ["word/document.xml"], "comments.xml untouched");
  void src;
  await saveAndCheck(page, "c4-comments-066.docx", file, { keys: ["word/document.xml#w:body{p:5,p:+1}"] });
  await page.context().close();
});

test("tracked changes: typing next to w:ins / w:del keeps them; inside is refused", { skip: !have(path.join(GEN, "word-features.docx")) }, async () => {
  const file = path.join(GEN, "word-features.docx");
  // Tracked changes drawn (deleted text struck through), so the deleted text can be clicked.
  const page = await open(file, "?changes=show");
  const doc0 = await partText(page, "word/document.xml");
  const insXml = /<w:ins [^>]*>.*?<\/w:ins>/s.exec(doc0)[0];
  const delXml = /<w:del [^>]*>.*?<\/w:del>/s.exec(doc0)[0];
  const i = await ed(page, (e) => { for (let i = 0; i < e.paraCount; i++) if (/<w:ins |<w:del /.test(e.dt.src(i))) return i; return -1; });
  const para = await ed(page, (e, i) => ({ text: e.paraText(i), segs: e.dt.para(i).segs.map((s) => [s.off, s.len, s.noType]) }), i);
  const ins = para.segs.find((s) => s[2] === "tracked insertion");
  assert.ok(ins, JSON.stringify(para));
  // Inside the inserted text: refused, nothing changes.
  await ed(page, (e, p) => e.setCaret(p), { i, o: ins[0] + 1 });
  await page.keyboard.type("Z");
  await idle(page);
  assert.match(await ed(page, (e) => e.state.notice), /tracked insertion/);
  assert.equal(await partText(page, "word/document.xml"), doc0);
  await page.keyboard.press("Backspace");
  await idle(page);
  assert.equal(await partText(page, "word/document.xml"), doc0);
  // Right before the inserted text: allowed, goes into the run before it.
  await ed(page, (e, p) => e.setCaret(p), { i, o: ins[0] });
  await page.keyboard.type("[");
  await idle(page);
  let now = await partText(page, "word/document.xml");
  assert.ok(now.includes(insXml), "w:ins byte for byte");
  assert.ok(now.includes(delXml), "w:del byte for byte");
  // Deleted text: a click on it puts the caret next to it, and typing is refused.
  const dz = await ed(page, (e) => e.r.dead[0] ?? null);
  assert.ok(dz, "deleted text is drawn and known as a dead zone");
  {
    await clickPage(page, dz.page, dz.x + dz.w / 2, dz.y + dz.h / 2);
    await page.keyboard.type("Q");
    await idle(page);
    assert.match(await ed(page, (e) => e.state.notice), /tracked deletion/);
    assert.equal(await partText(page, "word/document.xml"), now);
    // Arrow away and back: the lock is gone, typing goes next to the deletion.
    await page.keyboard.press("ArrowLeft");
    await page.keyboard.press("ArrowRight");
    await page.keyboard.type("q");
    await idle(page);
    now = await partText(page, "word/document.xml");
    assert.ok(now.includes(delXml), "w:del byte for byte after typing next to it");
  }
  results.push({ name: "c4-tracked", deadZones: dz ? 1 : 0 });
  assert.equal(count(now, /<w:ins /g), count(doc0, /<w:ins /g));
  assert.equal(count(now, /<w:del /g), count(doc0, /<w:del /g));
  await page.screenshot({ path: path.join(OUT, "c4-tracked.png") });
  await saveAndCheck(page, "c4-tracked-word-features.docx", file, { keys: ["word/document.xml#w:body{p:1}"] });
  await page.context().close();
});

test("empty-paragraph caret: no hidden layout in the redraw; cached after an edit elsewhere; exact", async () => {
  const page = await open(FIX);
  await ed(page, (e) => e.setCaret({ i: 2, o: e.paraText(2).length }));
  await page.keyboard.press("Enter");
  await page.keyboard.press("Enter");
  await idle(page);
  const g1 = await ed(page, (e) => e.setCaret({ i: 3, o: 0 }).then(() => e.caretGeometry()));
  assert.ok(g1.measured && !g1.estimated);
  const st1 = await ed(page, (e) => e.state);
  // Type in a paragraph below: the empty paragraph above keeps its caret from the cache, no new measuring.
  await ed(page, (e) => e.setCaret({ i: 8, o: 2 }));
  await page.keyboard.type("xy");
  await idle(page);
  const st2 = await ed(page, (e) => e.state);
  assert.equal(st2.measureMs.length, st1.measureMs.length, "no new hidden layout");
  assert.ok(st2.cacheHits.at(-1) >= 1);
  const g2 = await ed(page, (e) => e.setCaret({ i: 3, o: 0 }).then(() => e.caretGeometry()));
  assert.deepEqual([g2.x, g2.y, g2.measured], [g1.x, g1.y, true]);
  // Typing into it lands exactly there.
  await page.keyboard.type("x");
  await idle(page);
  const real = await ed(page, (e) => e.setCaret({ i: 3, o: 0 }).then(() => e.caretGeometry()));
  assert.ok(Math.abs(real.x - g1.x) <= 2 && Math.abs(real.y - g1.y) <= 2);
  results.push({ name: "c4-empty-cache", st1: { reopenMs: st1.reopenMs, measureMs: st1.measureMs }, st2: { reopenMs: st2.reopenMs, measureMs: st2.measureMs, cacheHits: st2.cacheHits } });
  await page.context().close();
});

test("view-only mode loads no editor code", async () => {
  const ctx = await browser.newContext();
  const page = await ctx.newPage();
  const seen = [];
  page.on("request", (r) => {
    const u = new URL(r.url());
    if (u.origin === new URL(base).origin && !u.pathname.startsWith("/vendor/")) seen.push(u.pathname);
  });
  await page.goto(base + "?mode=view");
  await page.setInputFiles("#pick", have(corpus("docx-009-headers-footers.docx")) ? corpus("docx-009-headers-footers.docx") : FIX);
  await page.waitForFunction(() => window.__docx.doc);
  assert.ok(!seen.some((p) => p.includes("docx-editor") || p.startsWith("/chunks/")), seen.join(" "));
  await ctx.close();
});


test("review 7 findings 4 and 11: a join over a body-level bookmark is refused; setCaret past the end is the end", async () => {
  const { openPackage } = await import("../../../packages/opc-patch/dist/src/index.js");
  const DOC = "word/document.xml";
  const pkg = await openPackage(new Uint8Array(fs.readFileSync(FIX)));
  const t = await pkg.readText(DOC);
  const at = [...t.matchAll(/<w:p[ >]/g)][3].index;
  await pkg.editPart(DOC, [{ start: at, end: at, insert: '<w:bookmarkStart w:id="90" w:name="bodyMark"/><w:bookmarkEnd w:id="90"/>' }]);
  const file = path.join(OUT, "r7-body-bookmark.orig.docx");
  fs.writeFileSync(file, await pkg.save());
  const page = await open(file);
  const doc0 = await partText(page, DOC);
  // Backspace at the start of paragraph 3 would join it onto 2 over the bookmark (probe P3).
  await ed(page, (e) => e.setCaret({ i: 3, o: 0 }));
  await page.keyboard.press("Backspace");
  await idle(page);
  assert.match(await ed(page, (e) => e.state.notice), /cannot join these paragraphs: <w:bookmarkStart> sits between them/);
  assert.equal(await partText(page, DOC), doc0);
  // ... and so would a selection across it.
  await ed(page, (e) => e.setCaret({ i: 3, o: 2 }, { i: 2, o: 2 }));
  await page.keyboard.press("Delete");
  await idle(page);
  assert.equal(await partText(page, DOC), doc0);
  // Probe P2: an offset past the end types at the end, in the paragraph's own run format.
  const len = await ed(page, (e) => e.paraText(3).length);
  await ed(page, (e, o) => e.setCaret({ i: 3, o }), len + 1);
  await page.keyboard.type("Z");
  await idle(page);
  assert.ok((await ed(page, (e) => e.paraText(3))).endsWith("Z"));
  await saveAndCheck(page, "r7-caret-past-end.docx", file, { keys: [`${DOC}#w:body{p:3}`] });
  await page.context().close();
});

test("review 8 finding 12: Enter in a paragraph whose mark is a tracked insertion keeps one w:id", async () => {
  const { openPackage } = await import("../../../packages/opc-patch/dist/src/index.js");
  const DOC = "word/document.xml";
  const pkg = await openPackage(new Uint8Array(fs.readFileSync(FIX)));
  const t = await pkg.readText(DOC);
  // Paragraph 3's mark gets a tracked insertion (as Open-Xml-PowerTools RP047 has).
  const p3 = [...t.matchAll(/<w:p[ >]/g)][3].index;
  const pPrEnd = t.indexOf("</w:pPr>", p3), pEnd = t.indexOf("</w:p>", p3);
  assert.ok(pPrEnd > 0 && pPrEnd < pEnd && !t.slice(p3, pPrEnd).includes("<w:rPr>"), "paragraph 3 has a w:pPr with no mark w:rPr");
  const ins = '<w:rPr><w:ins w:id="77" w:author="r8" w:date="2026-01-01T00:00:00Z"/></w:rPr>';
  await pkg.editPart(DOC, [{ start: pPrEnd, end: pPrEnd, insert: ins }]);
  const file = path.join(OUT, "r8-mark-ins.orig.docx");
  fs.writeFileSync(file, await pkg.save());
  const page = await open(file);
  await ed(page, (e) => e.setCaret({ i: 3, o: 5 }));
  await page.keyboard.press("Enter");
  await page.keyboard.type("new");
  await idle(page);
  assert.equal(count(await partText(page, DOC), /w:id="77"/g), 1);
  await saveAndCheck(page, "r8-mark-ins-enter.docx", file, { keys: [`${DOC}#w:body{p:3,p:+1}`] });
  await page.context().close();
});

test("review 8 finding 14: WordprocessingML under ns0: opens view only and says why", async () => {
  const { openPackage } = await import("../../../packages/opc-patch/dist/src/index.js");
  const DOC = "word/document.xml";
  const pkg = await openPackage(new Uint8Array(fs.readFileSync(FIX)));
  const t = await pkg.readText(DOC);
  const n = t.replace(/(<\/?)w:/g, "$1ns0:").replace(/(\s)w:(?=[\w.-]+\s*=)/g, "$1ns0:").replace(/xmlns:w=/, "xmlns:ns0=");
  await pkg.editPart(DOC, [{ start: 0, end: t.length, insert: n }]);
  const file = path.join(OUT, "r8-ns0.docx");
  fs.writeFileSync(file, await pkg.save());
  const ctx = await browser.newContext({ viewport: { width: 1100, height: 1000 } });
  const page = await ctx.newPage();
  await page.goto(base);
  await page.setInputFiles("#pick", file);
  await page.waitForFunction(() => /view only/.test(document.getElementById("status").textContent), null, { timeout: 120_000 });
  assert.match(await page.textContent("#status"), /prefix ns0: and editing supports w: only/);
  assert.ok(await page.evaluate(() => window.__docx.doc && !window.__docx.editor));
  await ctx.close();
});
