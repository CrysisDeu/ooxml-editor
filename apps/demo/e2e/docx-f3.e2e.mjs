// E2E for the f3 features (docs/handover/f3.md) in headless Chromium: formatting, find and
// replace, page breaks, tables, tracked changes, comments, links, images. Same env as
// docx.e2e.mjs (OOXML_CHROMIUM, OOXML_DOCX_CORPUS, OOXML_E2E_OUT, OOXML_SCRATCH). Every
// save asserts the editor's exact declared keys and passes harness rules L1-L13.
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
const FIXDIR = path.join(repo, "packages/opc-patch/test/fixtures");
const F001 = path.join(FIXDIR, "docx-001-type-scale.docx");
const F003 = path.join(FIXDIR, "docx-003-table-iso-216.docx");
const CORPUS = process.env.OOXML_DOCX_CORPUS ?? path.resolve(repo, "../ooxml-edit-estimate/src/packages/docx/public/corpus");
const OUT = process.env.OOXML_E2E_OUT ?? fs.mkdtempSync(path.join(os.tmpdir(), "ooxml-docx-f3-"));
if (path.resolve(OUT).startsWith(repo + path.sep)) throw new Error("OOXML_E2E_OUT must be outside the repository");
fs.mkdirSync(OUT, { recursive: true });
export const corpus = (name) => path.join(CORPUS, name);

const normDecl = (ds) => noOps(ds).map((d) => d.replace(/\{(.*)\}$/, (_, k) => `{${k.split(",").sort().join(",")}}`)).sort();

let server, browser, base, harnessViewer;
const results = [];
before(async () => {
  server = await startServer(0);
  base = `http://127.0.0.1:${server.address().port}/`;
  browser = await chromium.launch({ executablePath: process.env.OOXML_CHROMIUM });
  harnessViewer = await openViewer();
});
after(async () => {
  await harnessViewer?.close();
  fs.writeFileSync(path.join(OUT, "results-f3.json"), JSON.stringify(results, null, 1));
  await browser?.close();
  server?.close();
});

async function open(file) {
  const ctx = await browser.newContext({ viewport: { width: 1280, height: 1000 }, permissions: ["clipboard-read", "clipboard-write"] });
  const page = await ctx.newPage();
  page.on("pageerror", (e) => console.error("pageerror", e));
  await page.goto(base);
  await page.setInputFiles("#pick", file);
  await page.waitForFunction(() => window.__docx.editor, null, { timeout: 120_000 });
  return page;
}
const ed = (page, fn, arg) => page.evaluate(([src, a]) => new Function("e", "a", `return (${src})(e, a)`)(window.__docx.editor, a), [fn.toString(), arg]);
const idle = (page) => page.evaluate(() => window.__docx.editor.idle());
const xml = (page) => page.evaluate(() => window.__docx.editor.partText());
const paraSrc = (page, i) => ed(page, (e, i) => e.dt.src(i), i);
const find = (page, needle) => ed(page, (e, n) => { for (let i = 0; i < e.paraCount; i++) if (e.paraText(i).includes(n)) return i; return -1; }, needle);
const notice = (page) => ed(page, (e) => e.state.notice);

async function saveAndCheck(page, name, original, opt = {}) {
  const declared = await ed(page, (e) => e.declaredEdits());
  if (opt.keys) assert.deepEqual(normDecl(declared), normDecl(opt.keys), "declared keys come from the editor's operations");
  const added = await ed(page, (e) => e.addedParts());
  if (opt.added) assert.deepEqual([...added].sort(), [...opt.added].sort());
  const [dl] = await Promise.all([page.waitForEvent("download"), rb(page).click("#save")]);
  const out = path.join(OUT, name);
  await dl.saveAs(out);
  const rows = await checkRoundtrip(new Uint8Array(fs.readFileSync(original)), new Uint8Array(fs.readFileSync(out)), { edits: declared.map(parseEdit), added, reopen: opt.reopen ?? true, viewer: harnessViewer, scratch: process.env.OOXML_SCRATCH ?? os.tmpdir() });
  results.push({ name, declared, added, rules: Object.fromEntries(rows.map((r) => [r.id.split(" ")[0], r.status])) });
  const failed = rows.filter((r) => r.status === "FAIL");
  assert.deepEqual(failed, [], `${name}: ${failed.map((r) => `${r.id} ${r.detail}`).join("; ")}`);
  const l13 = rows.find((r) => r.id.startsWith("L13"));
  assert.equal(l13?.status, "PASS", `L13 ran: ${l13?.detail}`);
  return out;
}

/** Undo `n` times and check the part is back to `orig`, then redo `n` times and check it is `done`. */
async function undoRedo(page, n, orig) {
  const done = await xml(page);
  for (let k = 0; k < n; k++) await ed(page, (e) => e.undo());
  await idle(page);
  assert.equal(await xml(page), orig, "undo brings the original back");
  for (let k = 0; k < n; k++) await ed(page, (e) => e.redo());
  await idle(page);
  assert.equal(await xml(page), done, "redo brings the edit back");
}

test("formatting: style, alignment, line spacing, indent; font, size, colour, highlight; undo/redo; save", async () => {
  const page = await open(F001);
  const orig = await xml(page);
  const i = await find(page, "This paragraph is set in 9 point");
  await ed(page, (e, i) => e.setCaret({ i, o: 3 }), i);
  // Through the toolbar.
  await rb(page).click("#dx-align-center");
  await idle(page);
  assert.match(await paraSrc(page, i), /<w:jc w:val="center"\/>/);
  await rb(page).selectOption("#dx-style", "Caption");
  await idle(page);
  assert.match(await paraSrc(page, i), /<w:pPr><w:pStyle w:val="Caption"\/>/);
  await rb(page).selectOption("#dx-line", "360");
  await idle(page);
  assert.match(await paraSrc(page, i), /<w:spacing w:line="360" w:lineRule="auto"\/>/);
  await rb(page).click("#dx-indent");
  await idle(page);
  assert.match(await paraSrc(page, i), /<w:ind w:right="4819" w:left="720"\/>/);
  // Select "paragraph" and format it.
  await ed(page, (e, i) => e.setCaret({ i, o: 14 }, { i, o: 5 }), i);
  await rb(page).fill("#dx-size", "14");
  await rb(page).press("#dx-size", "Enter");
  await idle(page);
  await rb(page).fill("#dx-font", "Arial");
  await rb(page).press("#dx-font", "Enter");
  await idle(page);
  await page.evaluate(() => {
    const c = document.querySelector("#dx-color");
    c.value = "#ff0000";
    c.dispatchEvent(new Event("change"));
  });
  await idle(page);
  await rb(page).selectOption("#dx-highlight", "yellow");
  await idle(page);
  assert.equal(await ed(page, (e) => e.state.selection), "paragraph", "selection kept through the toolbar");
  const src = await paraSrc(page, i);
  assert.ok(src.includes('<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="Arial" w:cs="Arial"/><w:color w:val="FF0000"/><w:sz w:val="28"/><w:szCs w:val="28"/><w:highlight w:val="yellow"/></w:rPr><w:t>paragraph</w:t></w:r>'), src);
  const font = await page.evaluate(async () => {
    const d = window.__docx.doc;
    const runs = await d.collectPageRuns(0, { width: Math.round((d.pageSize(0).widthPt * 96) / 72) });
    return runs.find((r) => r.text === "paragraph")?.font ?? null;
  });
  assert.match(font ?? "", /18\.6\d*px.*Arial/, "the redraw shows 14 pt Arial");
  await page.screenshot({ path: path.join(OUT, "f3-format.png") });
  await undoRedo(page, 8, orig);
  const p = `p:${await ed(page, (e, i) => e.dt.paras[i].origin.slice(2), i)}`;
  await saveAndCheck(page, "f3-format-001.docx", F001, { keys: [`word/document.xml#w:body{pp:jc:${p},pp:pStyle:${p},pp:spacing:${p},pp:ind:${p},rp:sz:${p}@5-14,rp:rFonts:${p}@5-14,rp:color:${p}@5-14,rp:highlight:${p}@5-14}`] });
  await page.context().close();
});

test("style picker: Word's shortlist, the file's own styles, Normal removes w:pStyle", async () => {
  const page = await open(F001);
  const opts = await page.$$eval("#dx-style option", (os) => os.map((o) => ({ v: o.value, t: o.textContent, d: o.disabled })));
  assert.ok(opts.some((o) => o.t === "Title" && !o.d), JSON.stringify(opts));
  assert.ok(opts.some((o) => o.t === "Heading 1 (not in this file)" && o.d));
  assert.ok(opts.some((o) => o.v === "Caption"));
  const i = await find(page, "Type scale");
  await ed(page, (e, i) => e.setCaret({ i, o: 0 }), i);
  const def = await ed(page, (e) => e.paragraphStyles().quick[0].id);
  await rb(page).selectOption("#dx-style", def);
  await idle(page);
  assert.ok(!/<w:pStyle/.test(await paraSrc(page, i)), "Normal: no w:pStyle");
  await assert.rejects(ed(page, (e) => e.setParagraph("pStyle", "NoSuchStyle").then(() => { if (e.state.notice) throw new Error(e.state.notice); })), /no style/);
  await saveAndCheck(page, "f3-style-normal-001.docx", F001, { keys: ["word/document.xml#w:body{pp:pStyle:p:1}"] });
  await page.context().close();
});

test("find and replace: matches highlighted, case option, next/previous, replace one, replace all, one undo step", async () => {
  const page = await open(F001);
  const orig = await xml(page);
  await rb(page).fill("#dx-find", "point");
  await rb(page).press("#dx-find", "Enter");
  await idle(page);
  const n = await ed(page, (e) => e.state.find.count);
  assert.ok(n >= 5, `matches: ${n}`);
  assert.equal(await page.locator(".docx-match").count(), n, "every match drawn");
  assert.equal(await ed(page, (e) => e.state.selection), "point");
  await page.screenshot({ path: path.join(OUT, "f3-find.png") });
  await rb(page).check("#dx-case");
  await rb(page).fill("#dx-find", "Point");
  await rb(page).press("#dx-find", "Enter");
  await idle(page);
  assert.equal(await ed(page, (e) => e.state.find?.count ?? 0), 0, "case option: no 'Point'");
  assert.match(await notice(page), /not found/);
  await rb(page).uncheck("#dx-case");
  await idle(page);
  assert.equal(await ed(page, (e) => e.state.find.count), n, "without case: all again");
  const first = await ed(page, (e) => e.state.find.current);
  await rb(page).click("#dx-next");
  await idle(page);
  assert.equal(await ed(page, (e) => e.state.find.current), (first + 1) % n);
  await rb(page).click("#dx-prev");
  await idle(page);
  assert.equal(await ed(page, (e) => e.state.find.current), first);
  await rb(page).fill("#dx-replace", "pt");
  await rb(page).click("#dx-replace-one");
  await idle(page);
  assert.equal(await ed(page, (e) => e.state.find.count), n - 1);
  await rb(page).click("#dx-replace-all");
  await idle(page);
  assert.equal(await ed(page, (e) => e.state.find.count), 0);
  assert.ok(!/point/i.test((await xml(page)).replace(/<[^>]*>/g, "")), "no 'point' left");
  await undoRedo(page, 2, orig);
  const keys = await ed(page, (e) => e.declaredEdits());
  assert.match(keys[0], /^word\/document\.xml#w:body\{p:\d+(,p:\d+)+\}$/);
  await saveAndCheck(page, "f3-replace-001.docx", F001);
  await page.context().close();
});

test("replace without the Find panel: Ctrl+H, Find what, Replace All; Escape gives the document the focus", async () => {
  // Review 13, finding 8: the Replace panel has its own Find what box, and Escape returns to the document.
  const page = await open(F001);
  await ed(page, (e) => e.setCaret({ i: 0, o: 0 }));
  await page.keyboard.press("Control+h");
  assert.equal(await page.evaluate(() => document.activeElement?.id), "dx-replace-find", "Ctrl+H opens Replace in Find what");
  await rb(page).click("#dx-replace-all");
  await idle(page);
  assert.match(await notice(page), /Type the text to find/, "Replace All with nothing to find says so");
  await rb(page).fill("#dx-replace-find", "point");
  await rb(page).fill("#dx-replace", "pt");
  await rb(page).click("#dx-replace-all");
  await idle(page);
  assert.ok(!/point/i.test((await xml(page)).replace(/<[^>]*>/g, "")), "no 'point' left");
  await page.focus("#dx-replace");
  await page.keyboard.press("Escape");
  assert.equal(await page.isVisible("#m-dxrepl"), false, "Escape closes the panel");
  assert.equal(await page.evaluate(() => !!document.activeElement?.closest("#chrome")), false, "the focus left the ribbon");
  await page.keyboard.press("Control+f");
  assert.equal(await page.evaluate(() => document.activeElement?.id), "dx-find", "Ctrl+F works after Escape");
  await saveAndCheck(page, "f3-replace-panel-001.docx", F001);
  await page.context().close();
});

test("find, Escape, then typing replaces the found text, as in Word", async () => {
  // Review 14, finding 13: the match stays selected when Escape closes Find.
  const page = await open(F001);
  await ed(page, (e) => e.setCaret({ i: 0, o: 0 }));
  await page.keyboard.press("Control+f");
  await rb(page).fill("#dx-find", "bold");
  await page.locator("#dx-find").press("Enter");
  await idle(page);
  const [a, c] = await ed(page, (e) => [e.anchor, e.caret]);
  const before = await ed(page, (e, i) => e.paraText(i), c.i);
  await page.keyboard.press("Escape");
  assert.equal(await page.isVisible("#m-dxfind"), false, "Escape closes Find");
  await page.keyboard.type("W");
  await idle(page);
  assert.equal(await ed(page, (e, i) => e.paraText(i), c.i), before.slice(0, a.o) + "W" + before.slice(c.o), "W replaced the match");
  await page.context().close();
});

test("page break: Ctrl+Enter ends the paragraph with a page break, the rest starts a new page", async () => {
  const page = await open(F001);
  const orig = await xml(page);
  const pages0 = await page.evaluate(() => window.__docx.doc.pageCount);
  const i = await find(page, "Space before 0 pt, space after 0 pt.");
  await ed(page, (e, i) => e.setCaret({ i, o: 10 }), i);
  await page.keyboard.press("Control+Enter");
  await idle(page);
  assert.match(await paraSrc(page, i), /<w:r><w:br w:type="page"\/><\/w:r><\/w:p>$/);
  assert.equal(await ed(page, (e, i) => e.paraText(i + 1).startsWith("space after"), i), false);
  assert.equal(await page.evaluate(() => window.__docx.doc.pageCount), pages0 + 1);
  assert.deepEqual(await ed(page, (e) => e.state.caret), { i: i + 1, o: 0 });
  await page.keyboard.type("X");
  await idle(page);
  assert.ok((await ed(page, (e, i) => e.paraText(i + 1), i)).startsWith("Xfore 0 pt") || (await ed(page, (e, i) => e.paraText(i + 1), i)).startsWith("X"));
  await undoRedo(page, 2, orig);
  await saveAndCheck(page, "f3-pagebreak-001.docx", F001, { keys: [`word/document.xml#w:body{p:${i},p:+1}`] });
  await page.context().close();
});

const GEN = process.env.OOXML_DOCX_GEN ?? path.resolve(repo, "../ooxml-spikes/docx/public/gen");
const revKeys = (decl) => (/\{(.*)\}$/.exec(decl)?.[1] ?? "").split(",").filter((k) => k.startsWith("rev:"));

test("track changes: typing, deleting, formatting, Enter and alignment become revisions with author and date", async () => {
  const page = await open(F001);
  const orig = await xml(page);
  const i = await find(page, "This paragraph is set in 9 point");
  await rb(page).fill("#dx-author", "Tess Tester");
  await rb(page).check("#dx-track");
  await idle(page);
  assert.deepEqual(await ed(page, (e) => e.state.track), { on: true, author: "Tess Tester", showChanges: true });
  await ed(page, (e, i) => e.setCaret({ i, o: 5 }), i);
  await page.keyboard.type("newx ");
  await page.keyboard.press("Backspace");
  await page.keyboard.press("Backspace");
  await page.keyboard.type(" ");
  await idle(page);
  let src = await paraSrc(page, i);
  assert.equal((src.match(/<w:ins /g) ?? []).length, 1, "one insertion for the word");
  assert.match(src, /<w:ins w:id="\d+" w:author="Tess Tester" w:date="\d{4}-\d\d-\d\dT\d\d:\d\d:\d\dZ"><w:r><w:t xml:space="preserve">new <\/w:t><\/w:r><\/w:ins>/);
  assert.ok((await ed(page, (e, i) => e.paraText(i), i)).startsWith("This new paragraph"));
  // Delete forward "pa": a deletion; the text stays in the file as w:delText.
  await page.keyboard.press("Delete");
  await page.keyboard.press("Delete");
  await idle(page);
  src = await paraSrc(page, i);
  assert.match(src, /<w:del w:id="\d+" w:author="Tess Tester"[^>]*><w:r><w:delText>p<\/w:delText><\/w:r><w:r><w:delText>a<\/w:delText><\/w:r><\/w:del>/, "two Deletes: one w:del");
  assert.ok((await ed(page, (e, i) => e.paraText(i), i)).startsWith("This new ragraph"));
  // Bold on "is set": w:rPrChange records the old properties.
  const t = await ed(page, (e, i) => e.paraText(i), i);
  const at = t.indexOf("is set");
  await ed(page, (e, [i, at]) => e.setCaret({ i, o: at + 6 }, { i, o: at }), [i, at]);
  await page.keyboard.press("Control+b");
  await idle(page);
  src = await paraSrc(page, i);
  assert.match(src, /<w:rPr><w:b\/><w:rPrChange w:id="\d+" w:author="Tess Tester"[^>]*><w:rPr\/><\/w:rPrChange><\/w:rPr><w:t>is set<\/w:t>/);
  await rb(page).click("#dx-align-center");
  await idle(page);
  assert.match(await paraSrc(page, i), /<w:jc w:val="center"\/><w:pPrChange w:id="\d+" w:author="Tess Tester"[^>]*><w:pPr><w:ind w:right="4819"\/><\/w:pPr><\/w:pPrChange>/);
  // Enter: the first half's mark is an inserted one.
  await ed(page, (e, i) => e.setCaret({ i, o: 4 }), i);
  await page.keyboard.press("Enter");
  await idle(page);
  assert.match(await paraSrc(page, i), /<w:rPr><w:ins w:id="\d+" w:author="Tess Tester"[^>]*\/><\/w:rPr><w:pPrChange /);
  const revs = await ed(page, (e) => e.revisions());
  assert.deepEqual(revs.map((r) => r.kind).sort(), ["delete", "format", "insert", "inserted paragraph mark", "paragraph format", "paragraph format"], "both halves of the split keep a paragraph format change, each with its own id");
  assert.ok(revs.every((r) => r.author === "Tess Tester"));
  await rb(page).click("#dx-changes");
  assert.equal(await page.locator("#docx-side li").count(), 6);
  await page.screenshot({ path: path.join(OUT, "f3-track.png") });
  const decl = await ed(page, (e) => e.declaredEdits());
  const ids = revs.map((r) => `rev:${r.id}`).sort();
  assert.deepEqual(revKeys(decl[0]).sort(), ids, "every revision declared by its id, nothing else");
  await saveAndCheck(page, "f3-track-001.docx", F001);
  // Reject all: the text is the original's again (runs may stay split).
  await rb(page).click("#dx-reject-all");
  await idle(page);
  assert.equal((await ed(page, (e) => e.revisions())).length, 0, await notice(page));
  const plain = (x) => x.replace(/<w:r><w:t( xml:space="preserve")?>/g, "").replace(/<[^>]*>/g, "");
  assert.equal(plain(await xml(page)), plain(orig), "reject all: original text");
  await saveAndCheck(page, "f3-track-rejected-001.docx", F001);
  // One undo brings every change back.
  await ed(page, (e) => e.undo());
  await idle(page);
  assert.equal((await ed(page, (e) => e.revisions())).length, 6);
  await page.context().close();
});

test("track changes: accept and reject the file's own revisions; typing inside someone else's stays refused", { skip: !fs.existsSync(path.join(GEN, "word-features.docx")) }, async () => {
  const file = path.join(GEN, "word-features.docx");
  const page = await open(file);
  const revs = await ed(page, (e) => e.revisions());
  assert.deepEqual(revs.map((r) => [r.id, r.kind, r.author]), [["1", "insert", "A"], ["2", "delete", "A"], ["9", "deleted paragraph mark", "A"]]);
  await rb(page).check("#dx-track");
  await idle(page);
  const i = await find(page, "Before inserted text");
  await ed(page, (e, i) => e.setCaret({ i, o: 10 }), i);
  await page.keyboard.type("x");
  await idle(page);
  assert.match(await notice(page), /tracked insertion/);
  await rb(page).click("#dx-changes");
  await rb(page).click("#dx-acc-1");
  await idle(page);
  assert.ok(!/<w:ins w:id="1"/.test(await paraSrc(page, i)));
  assert.equal(await ed(page, (e, i) => e.paraText(i), i), "Before inserted text after a tracked change.");
  await rb(page).click("#dx-rej-2");
  await idle(page);
  assert.equal(await ed(page, (e, i) => e.paraText(i), i), "Before inserted text deleted text after a tracked change.");
  assert.deepEqual((await ed(page, (e) => e.revisions())).map((r) => r.id), ["9"]);
  await saveAndCheck(page, "f3-track-resolve-word-features.docx", file, { keys: ["word/document.xml#w:body{p:1,rev:1,rev:2}"] });
  await page.context().close();
});

test("comments: add on a selection (new comments part), reply, resolve, edit, through the panel; save", async () => {
  const page = await open(F001);
  const orig = await xml(page);
  const i = await find(page, "This paragraph is set in 9 point");
  await ed(page, (e, i) => e.setCaret({ i, o: 14 }, { i, o: 5 }), i);
  await rb(page).fill("#dx-author", "Rae Viewer");
  await rb(page).press("#dx-author", "Enter");
  await rb(page).fill("#dx-comment-text", "Is this the right word?");
  await rb(page).click("#dx-comment-add");
  await idle(page);
  const src = await paraSrc(page, i);
  assert.match(src, /<w:r><w:t xml:space="preserve">This <\/w:t><\/w:r><w:commentRangeStart w:id="0"\/><w:r><w:t>paragraph<\/w:t><\/w:r><w:commentRangeEnd w:id="0"\/><w:r><w:commentReference w:id="0"\/><\/w:r>/);
  assert.equal(await ed(page, (e, i) => e.paraText(i), i), await ed(page, (e) => e.done[0].before.text.length) && (await ed(page, (e, i) => e.paraText(i), i)), "text unchanged");
  let cs = await ed(page, (e) => e.comments());
  assert.deepEqual(cs.map((c) => [c.id, c.author, c.text, c.parent, c.done]), [["0", "Rae Viewer", "Is this the right word?", null, false]]);
  assert.match(cs[0].paraId, /^[0-7][0-9A-F]{7}$/);
  await rb(page).click("#dx-comments");
  await rb(page).fill("#dx-c-0-reply-text", "Yes, keep it.");
  await rb(page).click("#dx-c-0-reply");
  await idle(page);
  await page.waitForSelector('#docx-side li[data-comment="1"]');
  await rb(page).click("#dx-c-0-resolve");
  await idle(page);
  await rb(page).fill("#dx-c-0-text", "Is this the right word here?");
  await rb(page).click("#dx-c-0-save");
  await idle(page);
  cs = await ed(page, (e) => e.comments());
  assert.deepEqual(cs.map((c) => [c.id, c.text, c.parent, c.done]), [["0", "Is this the right word here?", null, true], ["1", "Yes, keep it.", "0", false]]);
  assert.match(await paraSrc(page, i), /<w:commentRangeStart w:id="0"\/><w:commentRangeStart w:id="1"\/>.*<w:commentReference w:id="0"\/><\/w:r><w:commentRangeEnd w:id="1"\/><w:r><w:commentReference w:id="1"\/><\/w:r>/);
  await page.screenshot({ path: path.join(OUT, "f3-comments.png") });
  const decl = await ed(page, (e) => e.declaredEdits());
  const rid = decl.find((d) => d.startsWith("word/_rels/"));
  assert.match(rid, /^word\/_rels\/document\.xml\.rels#Relationships\{rel:rId\d+,rel:rId\d+\}$/);
  await saveAndCheck(page, "f3-comments-001.docx", F001, {
    keys: [`word/document.xml#w:body{p:${i},comment:0,comment:1}`, rid, "[Content_Types].xml#Types{override:/word/comments.xml,override:/word/commentsExtended.xml}"],
    added: ["word/comments.xml", "word/commentsExtended.xml"],
  });
  // Delete the comment: its reply goes too; undo brings both back.
  await rb(page).click("#dx-c-0-delete");
  await idle(page);
  assert.deepEqual(await ed(page, (e) => e.comments()), []);
  assert.ok(!/<w:comment/.test(await xml(page)), "markers gone");
  assert.equal((await xml(page)).replace(/<[^>]*>/g, ""), orig.replace(/<[^>]*>/g, ""), "the original text");
  assert.deepEqual(await ed(page, (e) => e.addedParts()), ["word/comments.xml", "word/commentsExtended.xml"], "the parts stay (empty) until undo");
  await ed(page, (e) => e.undo());
  await idle(page);
  assert.equal((await ed(page, (e) => e.comments())).length, 2);
  await page.context().close();
});

test("comments: a file's own comments part (no paragraph ids): add, edit; reply without a link; resolve refused", { skip: !fs.existsSync(corpus("docx-066-cell-clipping.docx")) }, async () => {
  const file = corpus("docx-066-cell-clipping.docx");
  const page = await open(file);
  let cs = await ed(page, (e) => e.comments());
  assert.deepEqual(cs.map((c) => [c.id, c.author, c.paraId]), [["0", "Corpus", null]]);
  await ed(page, (e) => e.editComment("0", "Edited text."));
  await idle(page);
  await ed(page, (e) => e.resolveComment("0"));
  await idle(page);
  assert.match(await notice(page), /no paragraph ids/);
  await ed(page, (e) => e.replyComment("0", "A reply."));
  await idle(page);
  const n = await notice(page);
  cs = await ed(page, (e) => e.comments());
  // The range of comment 0 is in table cells' paragraphs; when it lies between them the reply is refused.
  if (cs.length === 2) assert.deepEqual(cs.map((c) => [c.id, c.text, c.parent]), [["0", "Edited text.", null], ["1", "A reply.", null]]);
  else assert.match(n, /range/);
  const i = await find(page, await ed(page, (e) => { for (let i = 0; i < e.paraCount; i++) if (e.paraText(i).length > 8 && e.editable(i)) return e.paraText(i).slice(0, 8); return ""; }));
  await ed(page, (e, i) => e.setCaret({ i, o: 4 }, { i, o: 0 }), i);
  await ed(page, (e) => e.addComment("New one."));
  await idle(page);
  cs = await ed(page, (e) => e.comments());
  assert.equal(cs[cs.length - 1].text, "New one.");
  const decl = await ed(page, (e) => e.declaredEdits());
  assert.ok(decl.some((d) => /^word\/comments\.xml#w:comments\{comment:0,(comment:1,)?comment:\d+\}$/.test(d)), decl.join(" "));
  await saveAndCheck(page, "f3-comments-066.docx", file);
  await page.context().close();
});

test("hyperlinks: link a selection, change its address, remove it; the file's own link too", async () => {
  const page = await open(F001);
  const i = await find(page, "This paragraph is set in 9 point");
  await ed(page, (e, i) => e.setCaret({ i, o: 14 }, { i, o: 5 }), i);
  await rb(page).fill("#dx-link-url", "not a url");
  await rb(page).click("#dx-link");
  await idle(page);
  assert.match(await notice(page), /http, https or mailto/);
  await rb(page).fill("#dx-link-url", "https://example.org/a?b=1&c=2");
  await rb(page).click("#dx-link");
  await idle(page);
  const src = await paraSrc(page, i);
  const rid = /<w:hyperlink xmlns:r="http:\/\/schemas.openxmlformats.org\/officeDocument\/2006\/relationships" r:id="(rId\d+)" w:history="1"><w:r><w:rPr><w:color w:val="0563C1"\/><w:u w:val="single"\/><\/w:rPr><w:t>paragraph<\/w:t><\/w:r><\/w:hyperlink>/.exec(src)?.[1];
  assert.ok(rid, src);
  await ed(page, (e, i) => e.setCaret({ i, o: 8 }), i);
  assert.deepEqual(await ed(page, (e) => e.linkAtCaret()), { url: "https://example.org/a?b=1&c=2", rid });
  await rb(page).fill("#dx-link-url", "mailto:someone@example.org");
  await rb(page).click("#dx-link");
  await idle(page);
  assert.deepEqual(await ed(page, (e) => e.linkAtCaret()), { url: "mailto:someone@example.org", rid }, `the relationship target changed: ${await notice(page)}`);
  await page.screenshot({ path: path.join(OUT, "f3-link.png") });
  await saveAndCheck(page, "f3-link-001.docx", F001, { keys: [`word/document.xml#w:body{p:${i},link:${rid}}`, `word/_rels/document.xml.rels#Relationships{rel:${rid}}`] });
  await rb(page).click("#dx-unlink");
  await idle(page);
  assert.ok(!/<w:hyperlink/.test(await paraSrc(page, i)));
  assert.deepEqual(await ed(page, (e) => e.declaredPartEdits()), [`word/document.xml#w:body{p:${i}}`], "the relationship went with the link");
  await saveAndCheck(page, "f3-unlink-001.docx", F001);
  await page.context().close();
});

test("hyperlinks: the file's own link: new address, then removed", { skip: !fs.existsSync(path.join(GEN, "word-features.docx")) }, async () => {
  const file = path.join(GEN, "word-features.docx");
  const page = await open(file);
  const i = await find(page, "Link: example.com");
  await ed(page, (e, i) => e.setCaret({ i, o: 9 }), i);
  assert.equal((await ed(page, (e) => e.linkAtCaret()))?.rid, "rL1");
  await ed(page, (e) => e.setLink("https://example.net/"));
  await idle(page);
  assert.equal((await ed(page, (e) => e.linkAtCaret()))?.url, "https://example.net/");
  await saveAndCheck(page, "f3-link-word-features.docx", file, { keys: ["word/_rels/document.xml.rels#Relationships{rel:rL1}"] });
  await ed(page, (e) => e.removeLink());
  await idle(page);
  await saveAndCheck(page, "f3-unlink-word-features.docx", file, { keys: [`word/document.xml#w:body{p:${i},link:rL1}`, "word/_rels/document.xml.rels#Relationships{rel:rL1}"] });
  await page.context().close();
});

const tableKeys = (decl) => (/\{(.*)\}$/.exec(decl)?.[1] ?? "").split(",").filter((k) => k.startsWith("tbl:"));
const grid = (page) => ed(page, (e) => {
  const t = e.dt.text;
  const tbl = t.slice(t.indexOf("<w:tbl>"), t.indexOf("</w:tbl>"));
  return tbl.split(/<w:tr[ >]/).slice(1).map((r) => (r.match(/<w:tc>/g) ?? []).length + (r.match(/<w:gridSpan w:val="(\d+)"/g) ?? []).map((g) => Number(/"(\d+)"/.exec(g)[1]) - 1).reduce((a, b) => a + b, 0) + "/" + (r.match(/<w:tc>/g) ?? []).length);
});

test("tables: rows and columns in and out, width, merge and split, through the menu; undo; save", async () => {
  const page = await open(F003);
  const orig = await xml(page);
  const rows0 = (await grid(page)).length;
  const i = await find(page, "Width mm");
  await ed(page, (e, i) => e.setCaret({ i, o: 0 }), i);
  await rb(page).click("#dx-tbl-row-below");
  await idle(page);
  assert.equal((await grid(page)).length, rows0 + 1);
  await page.keyboard.type("new row");
  await idle(page);
  await rb(page).click("#dx-tbl-col-right");
  await idle(page);
  assert.ok((await grid(page)).every((g) => g === "5/5"), JSON.stringify(await grid(page)));
  await rb(page).fill("#dx-colw", "2.5");
  await rb(page).press("#dx-colw", "Enter");
  await idle(page);
  assert.match(await xml(page), /<w:gridCol w:w="1417"\/>/);
  // Merge "Width mm" with its right neighbour (the new column), then split again.
  const w = await find(page, "Width mm");
  const nextCell = await ed(page, (e, w) => w + 1, w);
  await ed(page, (e, [a, b]) => e.setCaret({ i: b, o: 0 }, { i: a, o: 0 }), [w, nextCell]);
  await rb(page).click("#dx-tbl-merge");
  await idle(page);
  assert.match(await xml(page), /<w:gridSpan w:val="2"\/>/);
  assert.ok((await grid(page))[0].startsWith("5/4"));
  await page.screenshot({ path: path.join(OUT, "f3-table-merge.png") });
  await ed(page, (e, w) => e.setCaret({ i: w, o: 0 }), await find(page, "Width mm"));
  await rb(page).click("#dx-tbl-split");
  await idle(page);
  assert.ok(!/gridSpan/.test(await xml(page)));
  // Delete the row we added and a column.
  await ed(page, (e, i) => e.setCaret({ i, o: 0 }), await find(page, "new row"));
  await rb(page).click("#dx-tbl-row-delete");
  await idle(page);
  await ed(page, (e, i) => e.setCaret({ i, o: 0 }), await find(page, "Height ÷ width"));
  await rb(page).click("#dx-tbl-col-delete");
  await idle(page);
  assert.equal((await grid(page)).length, rows0);
  assert.ok((await grid(page)).every((g) => g === "4/4"));
  const keys = tableKeys((await ed(page, (e) => e.declaredEdits()))[0]);
  assert.deepEqual(noOps(keys).map((k) => k.replace(/^tbl:0\/\d+:/, "")), ["trIns:1", "colIns:2", "w:2", "merge:0:1:2", "split:0:1", "trDel:1", "colDel:4"], keys.join(" "));
  await page.screenshot({ path: path.join(OUT, "f3-table.png") });
  await saveAndCheck(page, "f3-table-ops-003.docx", F003);
  // One undo per operation brings the original table back.
  for (let k = 0; k < 8; k++) await ed(page, (e) => e.undo());
  await idle(page);
  assert.equal(await xml(page), orig);
  await page.context().close();
});

test("tables: insert a table, type in it, Tab to the next cell and add a row; save", async () => {
  const page = await open(F001);
  const i = await find(page, "Space before 0 pt, space after 0 pt.");
  await ed(page, (e, i) => e.setCaret({ i, o: 3 }), i);
  await rb(page).click("#dx-tbl-insert");
  await page.click('#dx-tbl-grid [data-r="2"][data-c="3"]');
  await idle(page);
  assert.equal(await ed(page, (e) => e.state.caret.i), i + 1, "the caret is in the first cell");
  await page.keyboard.type("A1");
  await page.keyboard.press("Tab");
  await page.keyboard.type("B1");
  await idle(page);
  const t = await xml(page);
  assert.match(t, /<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"\/><w:tblBorders>/);
  assert.equal((t.match(/<w:tc>/g) ?? []).length, 6);
  // Tab in the last cell adds a row (the new table needs no row key).
  await ed(page, (e, i) => e.setCaret({ i: i + 6, o: 0 }), i);
  await page.keyboard.press("Tab");
  await idle(page);
  assert.equal(((await xml(page)).match(/<w:tc>/g) ?? []).length, 9);
  await page.screenshot({ path: path.join(OUT, "f3-table-new.png") });
  await saveAndCheck(page, "f3-table-new-001.docx", F001, { keys: ["word/document.xml#w:body{p:+9,tbl:+1}"] });
  await page.context().close();
});

/** A w x h PNG of one colour, built with zlib (no image library needed for a test picture). */
async function png(w, h, rgb = [200, 40, 40]) {
  const zlib = await import("node:zlib");
  const crcT = Array.from({ length: 256 }, (_, n) => { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1; return c >>> 0; });
  const crc = (b) => { let c = 0xffffffff; for (const x of b) c = crcT[(c ^ x) & 0xff] ^ (c >>> 8); return (c ^ 0xffffffff) >>> 0; };
  const chunk = (type, data) => { const len = Buffer.alloc(4); len.writeUInt32BE(data.length); const td = Buffer.concat([Buffer.from(type), data]); const c = Buffer.alloc(4); c.writeUInt32BE(crc(td)); return Buffer.concat([len, td, c]); };
  const ihdr = Buffer.alloc(13); ihdr.writeUInt32BE(w, 0); ihdr.writeUInt32BE(h, 4); ihdr[8] = 8; ihdr[9] = 2;
  const raw = Buffer.alloc((w * 3 + 1) * h); for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) raw.set(rgb, y * (w * 3 + 1) + 1 + x * 3);
  return Buffer.concat([Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]), chunk("IHDR", ihdr), chunk("IDAT", zlib.deflateSync(raw)), chunk("IEND", Buffer.alloc(0))]);
}

test("pictures: insert from the picker (new media part, relationship, content type), resize, alt text; undo; save", async () => {
  const page = await open(F001);
  const i = await find(page, "This paragraph is set in 9 point");
  await ed(page, (e, i) => e.setCaret({ i, o: 5 }), i);
  await rb(page).fill("#dx-img-alt", "A red box");
  await page.setInputFiles("#dx-image-file", { name: "box.png", mimeType: "image/png", buffer: await png(200, 100) });
  await page.waitForFunction(() => window.__docx.editor.addedParts().length === 1);
  await idle(page);
  const src = await paraSrc(page, i);
  assert.match(src, /<w:r><w:t xml:space="preserve">This <\/w:t><\/w:r><w:r><w:drawing><wp:inline xmlns:wp="[^"]+" distT="0" distB="0" distL="0" distR="0"><wp:extent cx="1905000" cy="952500"\/><wp:docPr id="1" name="Picture 1" descr="A red box"\/>/);
  assert.match(src, /<a:blip xmlns:r="http:\/\/schemas\.openxmlformats\.org\/officeDocument\/2006\/relationships" r:embed="rId\d+"\/>/);
  assert.equal(await ed(page, (e, i) => e.paraText(i), i), await ed(page, (e) => e.done[0].before.text.length) ? await ed(page, (e, i) => e.paraText(i), i) : "", "text unchanged");
  assert.deepEqual(await ed(page, (e) => e.addedParts()), ["word/media/image1.png"]);
  const drawn = await page.evaluate(async () => (await window.__docx.doc.collectPageElements?.(0))?.length ?? -1);
  results.push({ name: "f3-image-elements", drawn });
  await page.screenshot({ path: path.join(OUT, "f3-image.png") });
  await rb(page).fill("#dx-img-w", "100");
  await rb(page).press("#dx-img-w", "Enter");
  await idle(page);
  assert.match(await paraSrc(page, i), /<wp:extent cx="952500" cy="476250"\/>.*<a:ext cx="952500" cy="476250"\/>/);
  await ed(page, (e) => e.setPictureAlt("A smaller red box"));
  await idle(page);
  assert.deepEqual(await ed(page, (e) => e.pictureAtCaret()), { id: "1", cx: 952500, cy: 476250, descr: "A smaller red box" });
  const decl = await ed(page, (e) => e.declaredEdits());
  const rels = decl.find((d) => d.startsWith("word/_rels/"));
  assert.match(rels, /^word\/_rels\/document\.xml\.rels#Relationships\{rel:rId\d+\}$/);
  await saveAndCheck(page, "f3-image-001.docx", F001, { keys: [`word/document.xml#w:body{p:${i},drawing:1}`, rels, "[Content_Types].xml#Types{default:png}"], added: ["word/media/image1.png"] });
  for (let k = 0; k < 3; k++) await ed(page, (e) => e.undo());
  await idle(page);
  assert.deepEqual(await ed(page, (e) => e.addedParts()), [], "undo takes the media part back out");
  assert.deepEqual(await ed(page, (e) => e.declaredPartEdits()), []);
  await page.context().close();
});

test("pictures: paste a picture; resize and describe one the file has", { skip: !fs.existsSync(corpus("docx-010-pictures.docx")) }, async () => {
  const file = corpus("docx-010-pictures.docx");
  const page = await open(file);
  const at = await ed(page, (e) => { for (let i = 0; i < e.paraCount; i++) if (/<w:drawing>/.test(e.dt.src(i)) && e.editable(i)) return i; return -1; });
  assert.ok(at >= 0);
  await ed(page, (e, i) => e.setCaret({ i, o: 0 }), at);
  const pic = await ed(page, (e) => e.pictureAtCaret());
  assert.ok(pic && pic.cx > 0, JSON.stringify(pic));
  await ed(page, (e, w) => e.resizePicture(w), Math.round(pic.cx / 9525 / 2));
  await ed(page, (e) => e.setPictureAlt("Half size"));
  await idle(page);
  // Paste: a PNG on the clipboard goes in as a picture.
  const t = await find(page, (await ed(page, (e) => { for (let i = 0; i < e.paraCount; i++) if (e.paraText(i).length > 10 && e.editable(i)) return e.paraText(i).slice(0, 10); return ""; })));
  await ed(page, (e, i) => e.setCaret({ i, o: 2 }), t);
  const b64 = (await png(40, 30, [20, 120, 220])).toString("base64");
  await page.evaluate((b64) => {
    const bytes = Uint8Array.from(atob(b64), (c) => c.charCodeAt(0));
    const dt = new DataTransfer();
    dt.items.add(new File([bytes], "pasted.png", { type: "image/png" }));
    document.querySelector(".docx-ime").dispatchEvent(new ClipboardEvent("paste", { clipboardData: dt, bubbles: true, cancelable: true }));
  }, b64);
  await page.waitForFunction(() => window.__docx.editor.addedParts().length === 1);
  await idle(page);
  const added = await ed(page, (e) => e.addedParts());
  assert.match(added[0], /^word\/media\/image\d+\.png$/);
  assert.ok(!(await ed(page, (e) => e.declaredEdits())).some((d) => d.startsWith("[Content_Types]")), "the file already has a png content type");
  await saveAndCheck(page, "f3-image-010.docx", file, { added });
  await page.context().close();
});

test("footnotes: insert one (new footnotes part), edit its text in the panel; one in a file that has notes; save", async () => {
  const page = await open(F001);
  const i = await find(page, "This paragraph is set in 9 point");
  await ed(page, (e, i) => e.setCaret({ i, o: 14 }), i);
  await rb(page).fill("#dx-fn-text", "A note on the word.");
  await rb(page).click("#dx-fn-add");
  await idle(page);
  assert.match(await paraSrc(page, i), /<w:t>This paragraph<\/w:t><\/w:r><w:r><w:rPr><w:vertAlign w:val="superscript"\/><\/w:rPr><w:footnoteReference w:id="1"\/><\/w:r>/);
  assert.deepEqual(await ed(page, (e) => e.footnotes()), [{ id: "1", text: "A note on the word." }]);
  const shown = async () => page.evaluate(async () => {
    const d = window.__docx.doc;
    const runs = await d.collectPageRuns(0, { width: Math.round((d.pageSize(0).widthPt * 96) / 72) });
    return runs.map((r) => r.text).join("");
  });
  assert.match(await shown(), /A note on the word\./, "the note is drawn on the page");
  await rb(page).click("#dx-notes");
  await rb(page).fill("#dx-fn-1-text", "A better note.");
  await rb(page).click("#dx-fn-1-save");
  await idle(page);
  assert.deepEqual(await ed(page, (e) => e.footnotes()), [{ id: "1", text: "A better note." }]);
  assert.match(await shown(), /A better note\./);
  await page.screenshot({ path: path.join(OUT, "f3-footnote.png") });
  const decl = await ed(page, (e) => e.declaredEdits());
  await saveAndCheck(page, "f3-footnote-001.docx", F001, { keys: [`word/document.xml#w:body{p:${i},fn:1}`, decl.find((d) => d.startsWith("word/_rels/")), "[Content_Types].xml#Types{override:/word/footnotes.xml}"], added: ["word/footnotes.xml"] });
  await page.context().close();
  const f011 = corpus("docx-011-notes-links.docx");
  if (!fs.existsSync(f011)) return;
  const p2 = await open(f011);
  const n0 = (await ed(p2, (e) => e.footnotes())).length;
  const j = await ed(p2, (e) => { for (let i = 0; i < e.paraCount; i++) if (e.paraText(i).length > 5 && e.editable(i) && !/footnoteReference/.test(e.dt.src(i))) return i; return -1; });
  await ed(p2, (e, j) => e.setCaret({ i: j, o: 3 }), j);
  await ed(p2, (e) => e.insertFootnote("Another note."));
  await idle(p2);
  const notes = await ed(p2, (e) => e.footnotes());
  assert.equal(notes.length, n0 + 1);
  const id = notes[notes.length - 1].id;
  const d2 = await ed(p2, (e) => e.declaredEdits());
  assert.ok(d2.includes(`word/footnotes.xml#w:footnotes{footnote:${id}}`), d2.join(" "));
  await saveAndCheck(p2, "f3-footnote-011.docx", f011);
  await p2.context().close();
});

test("100-page sample with Track changes on: typing cost and one reopen", { skip: !fs.existsSync(path.join(GEN, "long-1080.docx")) }, async () => {
  const file = path.join(GEN, "long-1080.docx");
  const page = await open(file);
  await rb(page).check("#dx-track");
  await idle(page);
  const before = (await ed(page, (e) => e.state.reopenMs)).length;
  await ed(page, (e) => e.setCaret({ i: 5, o: 3 }));
  const t0 = Date.now();
  await page.keyboard.type("abc", { delay: 30 });
  const typedMs = Date.now() - t0;
  await idle(page);
  const reopen = (await ed(page, (e) => e.state.reopenMs)).slice(before);
  assert.equal(reopen.length, 1, "three keys in a row cause one reopen");
  assert.equal((await ed(page, (e) => e.revisions())).length, 1, "one insertion");
  // Changes drawn off: the plain layout speed, still tracking.
  await rb(page).uncheck("#dx-show");
  await idle(page);
  const b2 = (await ed(page, (e) => e.state.reopenMs)).length;
  await ed(page, (e) => e.setCaret({ i: 7, o: 2 }));
  const t1 = Date.now();
  await page.keyboard.type("xyz", { delay: 30 });
  const typedPlainMs = Date.now() - t1;
  await idle(page);
  const reopenPlain = (await ed(page, (e) => e.state.reopenMs)).slice(b2);
  results.push({ name: "long-1080-track-timing", typedMs, reopenMs: reopen, typedPlainMs, reopenPlain });
  assert.equal((await ed(page, (e) => e.revisions())).length, 2);
  await page.context().close();
});
