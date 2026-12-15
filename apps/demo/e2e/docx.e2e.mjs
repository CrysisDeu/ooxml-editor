// End-to-end tests of the DOCX demo page in headless Chromium.
//
//   npm run build && node --test --test-concurrency=1 apps/demo/e2e/docx.e2e.mjs
//
// Env: OOXML_CHROMIUM (Chromium binary); OOXML_DOCX_CORPUS (upstream public
// DOCX specimens, read in place; the corpus sweep is skipped when absent);
// OOXML_DOCX_GEN (spike-generated public samples: mixed-cjk, long-1080);
// OOXML_PRIVATE_CORPUS (private samples; every *.docx there is swept, results
// print as P1..Pn); OOXML_E2E_OUT (saved files + results.json, outside the repo;
// default: a temp dir); OOXML_SWEEP_LIMIT (first N corpus files only).
//
// No real IME exists in headless Chromium. Chinese input is driven by CDP
// Input.imeSetComposition + Input.insertText (Chromium's own composition
// pipeline) and by synthetic CompositionEvents on the input element.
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
const PRIVATE = process.env.OOXML_PRIVATE_CORPUS ?? path.resolve(repo, "../ooxml-private-corpus");
const OUT = process.env.OOXML_E2E_OUT ?? fs.mkdtempSync(path.join(os.tmpdir(), "ooxml-docx-e2e-"));
const LIMIT = Number(process.env.OOXML_SWEEP_LIMIT ?? Infinity);
const ONLY = process.env.OOXML_SWEEP_ONLY ? new RegExp(process.env.OOXML_SWEEP_ONLY) : null;
if (path.resolve(OUT).startsWith(repo + path.sep)) throw new Error("OOXML_E2E_OUT must be outside the repository");
fs.mkdirSync(OUT, { recursive: true });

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
  fs.writeFileSync(path.join(OUT, "results.json"), JSON.stringify(results, null, 1));
  await browser?.close();
  server?.close();
});

export async function openDoc(page, file, mode = "") {
  await page.goto(base + (mode ? `?mode=${mode}` : ""));
  await page.setInputFiles("#pick", file);
  await page.waitForFunction(() => window.__docx.doc && (window.__docx.viewOnly || window.__docx.editor), null, { timeout: 120_000 });
}

const ed = (page, fn, arg) => page.evaluate(([src, a]) => new Function("e", "a", `return (${src})(e, a)`)(window.__docx.editor, a), [fn.toString(), arg]);
const idle = (page) => page.evaluate(() => window.__docx.editor.idle());
const partText = (page) => page.evaluate(() => window.__docx.editor.partText());

/** A rendered body cluster to click: page coordinates and the character drawn there. */
async function clusterAt(page, pick) {
  return page.evaluate(async (pick) => {
    const d = window.__docx.doc;
    const w = Math.round(d.pageSize(0).widthPt * 96 / 72);
    const runs = (await d.collectPageRuns(0, { width: w })).filter((r) => r.source?.story === "body" && r.text.trim() && r.clusterBoxes?.length > pick);
    const r = runs[Math.min(runs.length - 1, 1)];
    const cb = r.clusterBoxes[pick];
    return { x: r.x + cb.x + Math.min(2, cb.width / 4), y: r.y + r.h / 2, ch: r.text.slice(cb.start, cb.end), text: r.text };
  }, pick);
}

async function clickPage(page, pageIndex, x, y, opts = {}) {
  const box = await page.locator(`.page[data-page="${pageIndex}"]`).boundingBox();
  await page.mouse.click(box.x + x, box.y + y, opts);
  await idle(page);
}

async function saveAndCheck(page, name, original, opt = {}) {
  const declared = await page.evaluate(() => window.__docx.editor.declaredEdits());
  if (opt.keys) assert.deepEqual(normDecl(declared), normDecl(opt.keys), "declared keys come from the editor's operations");
  const [dl] = await Promise.all([page.waitForEvent("download"), rb(page).click("#save")]);
  const out = path.join(OUT, name);
  await dl.saveAs(out);
  const rows = await checkRoundtrip(new Uint8Array(fs.readFileSync(original)), new Uint8Array(fs.readFileSync(out)), { edits: declared.map(parseEdit), reopen: opt.reopen ?? true, viewer: harnessViewer, scratch: process.env.OOXML_SCRATCH ?? os.tmpdir() });
  results.push({ name, declared, rows });
  const failed = rows.filter((r) => r.status === "FAIL");
  assert.deepEqual(failed, [], `${name}: ${failed.map((r) => `${r.id} ${r.detail}`).join("; ")}`);
  return { out, rows, declared };
}

test("docx-001: click, arrows, selection, typing, Enter, Backspace, IME, undo/redo, save, reopen", async () => {
  const page = await browser.newPage({ viewport: { width: 1100, height: 1000 } });
  await openDoc(page, FIX);
  // Click on a character: the caret lands before it.
  const c = await clusterAt(page, 3);
  await clickPage(page, 0, c.x, c.y);
  const caret = await ed(page, (e) => e.state.caret);
  assert.equal(await ed(page, (e, p) => e.paraText(p.i).slice(p.o, p.o + 1), caret), c.ch[0]);
  // Arrow keys and selection.
  await page.keyboard.press("ArrowRight");
  assert.equal((await ed(page, (e) => e.state.caret)).o, caret.o + 1);
  await page.keyboard.press("Shift+ArrowRight");
  await page.keyboard.press("Shift+ArrowRight");
  assert.equal(await ed(page, (e) => e.state.selection), await ed(page, (e, p) => e.paraText(p.i).slice(p.o + 1, p.o + 3), caret));
  await page.keyboard.press("ArrowLeft"); // collapses to the selection start
  assert.equal((await ed(page, (e) => e.state.caret)).o, caret.o + 1);
  await page.keyboard.press("ArrowDown");
  await idle(page);
  const down = await ed(page, (e) => e.state.caret);
  assert.ok(down.i > caret.i || down.o > caret.o, "ArrowDown moves on");
  await page.keyboard.press("ArrowUp");
  assert.equal((await ed(page, (e) => e.state.caret)).i, caret.i);

  // Type at the end of the first paragraph, then Enter + a new line.
  await ed(page, (e) => e.setCaret({ i: 0, o: e.paraText(0).length }));
  const orig0 = await ed(page, (e) => e.paraText(0));
  await page.keyboard.type(" (edited)", { delay: 20 });
  // Typing shows in the preview at once; the redraw waits for a pause.
  assert.equal(await page.locator(".docx-preview").count(), 1);
  assert.match(await page.locator(".docx-preview").innerText(), /\(edited\)/);
  await page.keyboard.press("Enter");
  await page.keyboard.type("Added line", { delay: 20 });
  await idle(page);
  assert.equal(await page.locator(".docx-preview").count(), 0, "preview removed after the redraw");
  assert.equal(await ed(page, (e) => e.paraText(0)), orig0 + " (edited)");
  assert.equal(await ed(page, (e) => e.paraText(1)), "Added line");
  // Backspace at a paragraph start joins it to the one before; undo brings it back.
  await ed(page, (e) => e.setCaret({ i: 1, o: 0 }));
  await page.keyboard.press("Backspace");
  await idle(page);
  assert.equal(await ed(page, (e) => e.paraText(0)), orig0 + " (edited)Added line");
  await page.keyboard.press("Control+z");
  await idle(page);
  assert.equal(await ed(page, (e) => e.paraText(1)), "Added line");

  // CDP IME: nothing written while composing; one undo step on commit.
  await ed(page, (e) => e.setCaret({ i: 1, o: "Added line".length }));
  const beforeIme = await partText(page);
  const cdp = await page.context().newCDPSession(page);
  await cdp.send("Input.imeSetComposition", { text: "zhong", selectionStart: 5, selectionEnd: 5 });
  await cdp.send("Input.imeSetComposition", { text: "中文", selectionStart: 2, selectionEnd: 2 });
  assert.equal(await partText(page), beforeIme, "part unchanged while composing");
  assert.match(await page.locator(".docx-preedit").innerText(), /中文/);
  await page.screenshot({ path: path.join(OUT, "docx-001-composing.png") });
  await cdp.send("Input.insertText", { text: "中文" });
  await idle(page);
  assert.equal(await ed(page, (e) => e.paraText(1)), "Added line中文");
  // Synthetic composition events.
  await page.evaluate(() => {
    const t = document.querySelector(".docx-ime");
    t.dispatchEvent(new CompositionEvent("compositionstart", { data: "" }));
    t.dispatchEvent(new CompositionEvent("compositionupdate", { data: "ce" }));
    t.dispatchEvent(new CompositionEvent("compositionupdate", { data: "测试" }));
  });
  assert.equal(await ed(page, (e) => e.paraText(1)), "Added line中文");
  await page.evaluate(() => document.querySelector(".docx-ime").dispatchEvent(new CompositionEvent("compositionend", { data: "测试" })));
  await idle(page);
  assert.equal(await ed(page, (e) => e.paraText(1)), "Added line中文测试");
  await page.keyboard.press("Control+z");
  await idle(page);
  assert.equal(await ed(page, (e) => e.paraText(1)), "Added line中文", "undo removes only the last composition");
  await page.keyboard.press("Control+Shift+z");
  await idle(page);
  assert.equal(await ed(page, (e) => e.paraText(1)), "Added line中文测试");
  await page.keyboard.press("Control+z");
  await idle(page);

  const { out } = await saveAndCheck(page, "docx-001.c2-edited.docx", FIX, { keys: ["word/document.xml#w:body{p:0,p:+1}"] });
  // Reopen the saved file in the demo and read the text back.
  const p2 = await browser.newPage();
  await openDoc(p2, out);
  const t = await p2.evaluate(() => [window.__docx.editor.paraText(0), window.__docx.editor.paraText(1)]);
  assert.deepEqual(t, [orig0 + " (edited)", "Added line中文"]);
  await p2.close();
  await page.close();
});

test("empty paragraph: caret is placed, typing into it works, estimate vs real position", async () => {
  const page = await browser.newPage({ viewport: { width: 1100, height: 1000 } });
  await openDoc(page, FIX);
  // Make an empty paragraph after paragraph 2 (Enter at its end), let it redraw.
  await ed(page, (e) => e.setCaret({ i: 2, o: e.paraText(2).length }));
  await page.keyboard.press("Enter");
  await idle(page);
  assert.equal(await ed(page, (e) => e.paraText(3)), "");
  assert.ok((await ed(page, (e) => e.emptyParagraphs())).includes(3));
  // Arrow into it from below, then from above.
  await ed(page, (e) => e.setCaret({ i: 4, o: 0 }));
  await page.keyboard.press("ArrowLeft");
  assert.deepEqual(await ed(page, (e) => e.state.caret), { i: 3, o: 0 });
  const est = await ed(page, (e) => e.caretGeometry());
  assert.ok(est && est.measured && !est.estimated);
  await page.screenshot({ path: path.join(OUT, "empty-para-caret.png") });
  await page.keyboard.type("x");
  await idle(page);
  const real = await ed(page, (e) => e.setCaret({ i: 3, o: 0 }).then(() => e.caretGeometry()));
  results.push({ name: "empty-paragraph-estimate", est, real, dx: real.x - est.x, dy: real.y - est.y });
  assert.equal(await ed(page, (e) => e.paraText(3)), "x");
  assert.ok(Math.abs(real.x - est.x) <= 2 && Math.abs(real.y - est.y) <= 2, `caret off by ${real.x - est.x}, ${real.y - est.y}`);
  // Click on the empty paragraph's line lands in it.
  await ed(page, (e) => e.setCaret({ i: 3, o: 1 }));
  await page.keyboard.press("Backspace");
  await idle(page);
  await ed(page, (e) => e.setCaret({ i: 0, o: 0 }));
  await clickPage(page, 0, est.x + 2, est.y + est.h / 2);
  assert.equal((await ed(page, (e) => e.state.caret)).i, 3);
  await saveAndCheck(page, "docx-001.empty-para.docx", FIX, { reopen: false, keys: ["word/document.xml#w:body{p:+1}"] });
  await page.close();
});

test("mixed CJK sample: click, type Chinese, Enter, save", { skip: !fs.existsSync(path.join(GEN, "mixed-cjk.docx")) }, async () => {
  const file = path.join(GEN, "mixed-cjk.docx");
  const page = await browser.newPage({ viewport: { width: 1100, height: 1000 } });
  await openDoc(page, file);
  const c = await clusterAt(page, 2);
  await clickPage(page, 0, c.x, c.y);
  const caret = await ed(page, (e) => e.state.caret);
  assert.equal(await ed(page, (e, p) => e.paraText(p.i).slice(p.o, p.o + 1), caret), c.ch[0]);
  const cdp = await page.context().newCDPSession(page);
  await cdp.send("Input.imeSetComposition", { text: "ceshi", selectionStart: 5, selectionEnd: 5 });
  await cdp.send("Input.insertText", { text: "测试" });
  await page.keyboard.press("Enter");
  await idle(page);
  const t = await ed(page, (e, p) => [e.paraText(p.i), e.paraText(p.i + 1)], caret);
  assert.ok(t[0].endsWith("测试"));
  await saveAndCheck(page, "mixed-cjk.c2-edited.docx", file, { keys: ["word/document.xml#w:body{p:0,p:+1}"] });
  await page.close();
});

test("view-only mode loads no editor code", async () => {
  const page = await browser.newPage();
  const seen = [];
  page.on("request", (r) => {
    const u = new URL(r.url());
    if (u.origin === new URL(base).origin && !u.pathname.startsWith("/vendor/")) seen.push(u.pathname);
  });
  await openDoc(page, FIX, "view");
  assert.equal(await page.evaluate(() => window.__docx.editor), null);
  assert.ok(!seen.some((p) => p.includes("docx-editor") || p.startsWith("/chunks/")), seen.join(" "));
  assert.equal(await page.locator(".docx-ime").count(), 0);
  assert.ok(await page.locator("#save").evaluate((b) => b.classList.contains("hide")));
  results.push({ name: "view-only-requests", requests: seen });
  // Control: edit mode does load the editor entry.
  const p2 = await browser.newPage();
  const seen2 = [];
  p2.on("request", (r) => {
    const u = new URL(r.url());
    if (u.origin === new URL(base).origin && !u.pathname.startsWith("/vendor/")) seen2.push(u.pathname);
  });
  await openDoc(p2, FIX);
  assert.ok(seen2.includes("/docx-editor.js"));
  results.push({ name: "edit-mode-requests", requests: seen2 });
  await p2.close();
  await page.close();
});

test("100-page sample: reopen time after a pause", { skip: !fs.existsSync(path.join(GEN, "long-1080.docx")) }, async () => {
  const file = path.join(GEN, "long-1080.docx");
  const page = await browser.newPage({ viewport: { width: 1100, height: 1000 } });
  await openDoc(page, file);
  const pages = await page.evaluate(() => window.__docx.doc.pageCount);
  await ed(page, (e) => e.setCaret({ i: 5, o: 3 }));
  const t0 = Date.now();
  await page.keyboard.type("abc", { delay: 30 });
  const typedMs = Date.now() - t0;
  await idle(page);
  const reopen = await ed(page, (e) => e.state.reopenMs);
  results.push({ name: "long-1080-timing", pages, typedMs, reopenMs: reopen });
  assert.equal(reopen.length, 1, "three keys in a row cause one reopen");
  await saveAndCheck(page, "long-1080.c2-edited.docx", file, { reopen: false, keys: ["word/document.xml#w:body{p:5}"] });
  await page.close();
});

/** Every public specimen (and private DOCX, if any): type, Enter, save, harness L1-L8. */
function sweepFiles() {
  const pub = fs.existsSync(CORPUS) ? fs.readdirSync(CORPUS).filter((f) => f.endsWith(".docx") && (!ONLY || ONLY.test(f))).sort().slice(0, LIMIT).map((f) => ({ name: f, file: path.join(CORPUS, f) })) : [];
  const priv = fs.existsSync(PRIVATE) ? fs.readdirSync(PRIVATE).filter((f) => f.endsWith(".docx")).sort().map((f, k) => ({ name: `P-docx-${k + 1}`, file: path.join(PRIVATE, f), private: true })) : [];
  return [...pub, ...priv];
}

test("corpus sweep: edit, save, harness", { skip: !sweepFiles().length, timeout: 3_600_000 }, async () => {
  const page = await browser.newPage({ viewport: { width: 1100, height: 1000 } });
  const failures = [];
  for (const f of sweepFiles()) {
    const row = { name: f.name, private: !!f.private };
    try {
      await openDoc(page, f.file);
      await idle(page); // the empty-paragraph caret is measured in the background after opening
      const pagesBefore = await page.evaluate(() => window.__docx.doc.pageCount);
      // Empty-paragraph caret: estimate first, then type into it and read the real place.
      // Paragraphs that anchor a text box are left out here: typing into them is
      // its own test below (the harness has no key for them yet, c5.md R6).
      const empty = (await ed(page, (e) => e.emptyParagraphs().filter((i) => e.editable(i) && !e.dt.src(i).includes("<w:txbxContent"))))[0];
      const expectKeys = [];
      if (empty != null) {
        expectKeys.push(await ed(page, (e, i) => e.dt.paras[i].origin, empty));
        const est = await ed(page, (e, i) => e.setCaret({ i, o: 0 }).then(() => e.caretGeometry()), empty);
        await page.keyboard.type("x");
        await idle(page);
        const real = await ed(page, (e, i) => e.setCaret({ i, o: 0 }).then(() => e.caretGeometry()), empty);
        row.empty = { est, real, dx: real && est ? real.x - est.x : null, dy: real && est ? real.y - est.y : null, page: est?.page === real?.page };
        const z = row.empty;
        if (!z.est?.measured || !z.page || Math.abs(z.dx ?? 99) > 2 || Math.abs(z.dy ?? 99) > 2) failures.push(`${f.name}: empty-paragraph caret ${JSON.stringify(z)}`);
      }
      // The first paragraph the editor can type into and split: middle of its text.
      const target = await ed(page, async (e) => {
        for (let i = 0; i < e.paraCount; i++) {
          const t = e.paraText(i);
          if (t.trim().length < 2 || !e.editable(i)) continue;
          const o = Math.floor(t.length / 2);
          await e.setCaret({ i, o });
          if (!e.caretGeometry()) continue;
          return { i, o, len: t.length };
        }
        return null;
      });
      if (!target) {
        row.skipped = "no editable paragraph";
        results.push(row);
        continue;
      }
      expectKeys.push(await ed(page, (e, i) => e.dt.paras[i].origin, target.i), "p:+1");
      await page.keyboard.type("Edited ✓ 改 & <ok>");
      await page.keyboard.press("Enter");
      await page.keyboard.type("x");
      await idle(page);
      row.notice = await ed(page, (e) => e.state.notice);
      row.target = target;
      const [dl] = await Promise.all([page.waitForEvent("download"), rb(page).click("#save")]);
      const out = path.join(OUT, f.private ? `${f.name}.c2-edited.docx` : f.name.replace(/\.docx$/, ".c2-edited.docx"));
      await dl.saveAs(out);
      const declared = await ed(page, (e) => e.declaredEdits());
      const rows = await checkRoundtrip(new Uint8Array(fs.readFileSync(f.file)), new Uint8Array(fs.readFileSync(out)), { edits: declared.map(parseEdit), reopen: true, viewer: harnessViewer, scratch: process.env.OOXML_SCRATCH ?? os.tmpdir() });
      row.declared = declared;
      if (!declared.filter((d) => !d.startsWith("[input]#")).length) failures.push(`${f.name}: nothing changed (${row.notice})`);
      // What the editor did: the empty paragraph typed into, the paragraph typed in and split, one new paragraph.
      const want = normDecl([`word/document.xml#w:body{${expectKeys.join(",")}}`]);
      if (JSON.stringify(normDecl(declared)) !== JSON.stringify(want)) failures.push(`${f.name}: declared ${JSON.stringify(declared)}, expected ${JSON.stringify(want)}`);
      row.rules = Object.fromEntries(rows.map((r) => [r.id.split(" ")[0], r.status]));
      row.fails = rows.filter((r) => r.status === "FAIL").map((r) => `${r.id}: ${r.detail}`);
      row.viewerPages = [pagesBefore, await page.evaluate(() => window.__docx.doc.pageCount)];
      // The edit adds a line. When that alone moves LibreOffice to more pages,
      // L8's equal-page-count rule cannot hold for this
      // edit; then the same file must pass every rule with a length-neutral
      // edit (type over 3 characters, Enter, Backspace: split and join).
      const growth = row.fails.length === 1 && /^L8 .*pages (\d+) -> (\d+)/.exec(row.fails[0]);
      if (growth && Number(growth[2]) > Number(growth[1])) {
        row.l8PageGrowth = row.fails[0];
        await openDoc(page, f.file);
        await ed(page, (e, t) => e.setCaret({ i: t.i, o: t.o + 3 }, { i: t.i, o: t.o }), target);
        await page.keyboard.type("XYZ");
        await page.keyboard.press("Enter");
        await page.keyboard.press("Backspace");
        await idle(page);
        const [dl2] = await Promise.all([page.waitForEvent("download"), rb(page).click("#save")]);
        const out2 = out.replace(/\.docx$/, ".neutral.docx");
        await dl2.saveAs(out2);
        const d2 = await ed(page, (e) => e.declaredEdits());
        const rows2 = await checkRoundtrip(new Uint8Array(fs.readFileSync(f.file)), new Uint8Array(fs.readFileSync(out2)), { edits: d2.map(parseEdit), reopen: true, viewer: harnessViewer, scratch: process.env.OOXML_SCRATCH ?? os.tmpdir() });
        row.neutral = { declared: d2, rules: Object.fromEntries(rows2.map((r) => [r.id.split(" ")[0], r.status])), fails: rows2.filter((r) => r.status === "FAIL").map((r) => `${r.id}: ${r.detail}`) };
        row.fails = row.neutral.fails;
        if (!d2.length) row.fails.push("neutral edit changed nothing");
      }
      if (row.fails.length) failures.push(`${f.name}: ${row.fails.join(" | ")}`);
    } catch (e) {
      row.error = String(e.message ?? e).slice(0, 300);
      failures.push(`${f.name}: ${row.error}`);
    }
    results.push(row);
  }
  await page.close();
  assert.deepEqual(failures, []);
});

test("typing into a paragraph that anchors a text box: every rule passes (host:<n>, c5.md R6)", { skip: !fs.existsSync(path.join(CORPUS, "docx-042-shapes-callouts.docx")) }, async () => {
  const file = path.join(CORPUS, "docx-042-shapes-callouts.docx");
  const page = await browser.newPage({ viewport: { width: 1100, height: 1000 } });
  await openDoc(page, file);
  await idle(page);
  const host = await ed(page, (e) => { for (let i = 0; i < e.paraCount; i++) if (e.editable(i) && e.dt.src(i).includes("<w:txbxContent")) return i; return -1; });
  assert.ok(host >= 0);
  await ed(page, (e, i) => e.setCaret({ i, o: 0 }), host);
  await page.keyboard.type("x");
  await idle(page);
  assert.equal(await ed(page, (e, i) => e.paraText(i), host), "x");
  const declared = await page.evaluate(() => window.__docx.editor.declaredEdits());
  const [dl] = await Promise.all([page.waitForEvent("download"), rb(page).click("#save")]);
  const out = path.join(OUT, "docx-042.textbox-anchor.docx");
  await dl.saveAs(out);
  const rows = await checkRoundtrip(new Uint8Array(fs.readFileSync(file)), new Uint8Array(fs.readFileSync(out)), { edits: declared.map(parseEdit), reopen: true, viewer: harnessViewer, scratch: process.env.OOXML_SCRATCH ?? os.tmpdir() });
  results.push({ name: "docx-042.textbox-anchor", declared, rules: Object.fromEntries(rows.map((r) => [r.id.split(" ")[0], r.status])) });
  const failed = rows.filter((r) => r.status === "FAIL");
  assert.deepEqual(failed, [], JSON.stringify(failed));
  assert.ok(declared.some((d) => /\bhost:\d+/.test(d)), JSON.stringify(declared));
  assert.deepEqual(normDecl(declared), ["word/document.xml#w:body{host:0}"]);
  await page.close();
});

test("docx-076 (review round 2, finding 1): typing in p:0 and Enter declares only p:0 and one p:+1", { skip: !fs.existsSync(path.join(CORPUS, "docx-076-note-numbering.docx")) }, async () => {
  const file = path.join(CORPUS, "docx-076-note-numbering.docx");
  const page = await browser.newPage({ viewport: { width: 1100, height: 1000 } });
  await openDoc(page, file);
  await idle(page);
  await ed(page, (e) => e.setCaret({ i: 0, o: 4 }));
  await page.keyboard.type("Edited ✓ 改 & <ok>");
  await page.keyboard.press("Enter");
  await page.keyboard.type("x");
  await idle(page);
  await saveAndCheck(page, "docx-076.p0-enter.docx", file, { keys: ["word/document.xml#w:body{p:0,p:+1}"] });
  await page.close();
});

test("IME: a click in another paragraph while composing commits where the composition started (review H1c)", async () => {
  const page = await browser.newPage({ viewport: { width: 1100, height: 1000 } });
  await openDoc(page, FIX);
  const before0 = await ed(page, (e) => e.paraText(0));
  await ed(page, (e) => e.setCaret({ i: 0, o: e.paraText(0).length }));
  const cdp = await page.context().newCDPSession(page);
  await cdp.send("Input.imeSetComposition", { text: "zai", selectionStart: 3, selectionEnd: 3 });
  await idle(page);
  const target = await ed(page, (e) => { for (let i = 3; i < e.paraCount; i++) if (e.paraText(i).length > 8 && e.editable(i)) return i; return -1; });
  const g = await page.evaluate(async (i) => {
    const e = window.__docx.editor;
    const r = e.toRendered(i);
    const p = e.positionsOf(r).find((q) => q.o === 2);
    return { page: p.page, x: p.x, y: p.y, h: p.h };
  }, target);
  const box = await page.locator(`.page[data-page="${g.page}"]`).boundingBox();
  await page.mouse.click(box.x + g.x + 1, box.y + g.y + g.h / 2);
  await idle(page);
  assert.equal(await ed(page, (e) => e.state.composing), true, "still composing after the click");
  assert.equal(await page.locator(".docx-preedit").count(), 1, "preedit still shown at its start");
  await cdp.send("Input.insertText", { text: "在" });
  await idle(page);
  assert.equal(await ed(page, (e) => e.paraText(0)), before0 + "在");
  const t = await ed(page, (e, i) => e.paraText(i), target);
  assert.ok(!t.includes("在"), "nothing written where the click went");
  assert.deepEqual(await ed(page, (e) => e.state.caret), { i: target, o: 2 }, "the caret stays where the click put it");
  await saveAndCheck(page, "docx-001.ime-click-away.docx", FIX, { keys: ["word/document.xml#w:body{p:0}"] });
  await page.close();
});

// ---------- review 3: IME over a selection, IME cancel, Tab while composing (c7) ----------

const keyCdp = async (cdp, key, code, vk) => {
  await cdp.send("Input.dispatchKeyEvent", { type: "rawKeyDown", key, code, windowsVirtualKeyCode: vk });
  await cdp.send("Input.dispatchKeyEvent", { type: "keyUp", key, code, windowsVirtualKeyCode: vk });
};

test("IME over a selection across paragraphs: one undo step brings every deleted paragraph back (review 3, 2a)", async () => {
  const page = await browser.newPage({ viewport: { width: 1100, height: 1000 } });
  await openDoc(page, FIX);
  const doc0 = await ed(page, (e) => e.partText());
  const n0 = await ed(page, (e) => e.paraCount);
  const [t2, t4] = await ed(page, (e) => [e.paraText(2), e.paraText(4)]);
  await ed(page, (e) => e.setCaret({ i: 4, o: 3 }, { i: 2, o: 5 }));
  const cdp = await page.context().newCDPSession(page);
  await cdp.send("Input.imeSetComposition", { text: "zi", selectionStart: 2, selectionEnd: 2 });
  await idle(page);
  await cdp.send("Input.insertText", { text: "字" });
  await idle(page);
  assert.equal(await ed(page, (e) => e.paraText(2)), t2.slice(0, 5) + "字" + t4.slice(3));
  assert.equal(await ed(page, (e) => e.paraCount), n0 - 2);
  assert.deepEqual(normDecl(await ed(page, (e) => e.declaredEdits())), ["word/document.xml#w:body{p:2,p:3,p:4}"]);
  assert.equal(await ed(page, (e) => e.done.length), 1, "delete + commit = one undo step");
  await page.keyboard.press("Control+z");
  await idle(page);
  assert.equal(await ed(page, (e) => e.partText()), doc0, "one undo: original bytes");
  assert.deepEqual(await ed(page, (e) => e.declaredPartEdits()), []);
  await page.keyboard.press("Control+Shift+z");
  await idle(page);
  assert.equal(await ed(page, (e) => e.paraText(2)), t2.slice(0, 5) + "字" + t4.slice(3));
  await saveAndCheck(page, "docx-001.ime-over-selection.docx", FIX, { keys: ["word/document.xml#w:body{p:2,p:3,p:4}"] });
  await page.close();
});

test("IME cancel over a selection: the text and the selection come back, nothing to undo (review 3, 2b)", async () => {
  const page = await browser.newPage({ viewport: { width: 1100, height: 1000 } });
  await openDoc(page, FIX);
  const doc0 = await ed(page, (e) => e.partText());
  const t2 = await ed(page, (e) => e.paraText(2));
  await ed(page, (e) => e.setCaret({ i: 2, o: 15 }, { i: 2, o: 0 }));
  const cdp = await page.context().newCDPSession(page);
  await cdp.send("Input.imeSetComposition", { text: "ab", selectionStart: 2, selectionEnd: 2 });
  await idle(page);
  assert.ok(!(await ed(page, (e) => e.paraText(2))).startsWith(t2.slice(0, 15)), "the preedit replaces the selection while composing");
  await cdp.send("Input.imeSetComposition", { text: "", selectionStart: 0, selectionEnd: 0 });
  await cdp.send("Input.insertText", { text: "" });
  await idle(page);
  assert.equal(await ed(page, (e) => e.state.composing), false);
  assert.equal(await ed(page, (e) => e.paraText(2)), t2);
  assert.equal(await ed(page, (e) => e.partText()), doc0);
  assert.equal(await ed(page, (e) => e.state.selection), t2.slice(0, 15), "selection restored");
  assert.equal(await ed(page, (e) => e.state.canUndo), false);
  assert.deepEqual(await ed(page, (e) => e.declaredPartEdits()), []);
  // Typing now still replaces the restored selection.
  await page.keyboard.type("X");
  await idle(page);
  assert.equal(await ed(page, (e) => e.paraText(2)), "X" + t2.slice(15));
  await saveAndCheck(page, "docx-001.ime-cancel.docx", FIX, { keys: ["word/document.xml#w:body{p:2}"] });
  await page.close();
});

test("Tab while composing keeps focus and the commit; no list level change (review 3, 11b)", { skip: !fs.existsSync(path.join(CORPUS, "docx-008-numbering.docx")) }, async () => {
  const file = path.join(CORPUS, "docx-008-numbering.docx");
  const page = await browser.newPage({ viewport: { width: 1100, height: 1000 } });
  await openDoc(page, file);
  const target = await ed(page, (e) => { const l = []; for (let k = 0; k < e.paraCount; k++) if (e.listOf(k)) l.push(k); return l[1]; });
  const t0 = await ed(page, (e, k) => e.paraText(k), target);
  const src0 = await ed(page, (e, k) => e.dt.src(k), target);
  const origin = await ed(page, (e, k) => e.dt.paras[k].origin, target);
  await ed(page, (e, k) => e.setCaret({ i: k, o: 2 }), target);
  const cdp = await page.context().newCDPSession(page);
  await cdp.send("Input.imeSetComposition", { text: "zhong", selectionStart: 5, selectionEnd: 5 });
  await idle(page);
  await keyCdp(cdp, "Tab", "Tab", 9);
  await idle(page);
  assert.ok(await page.evaluate(() => document.activeElement?.classList.contains("docx-ime")), "focus stays in the editor");
  await cdp.send("Input.insertText", { text: "中" });
  await idle(page);
  assert.equal(await ed(page, (e) => e.state.composing), false);
  assert.equal(await ed(page, (e, k) => e.paraText(k), target), t0.slice(0, 2) + "中" + t0.slice(2));
  assert.equal(/<w:numPr>.*?<\/w:numPr>/.exec(await ed(page, (e, k) => e.dt.src(k), target))?.[0], /<w:numPr>.*?<\/w:numPr>/.exec(src0)?.[0], "level unchanged");
  await saveAndCheck(page, "docx-008.tab-while-composing.docx", file, { keys: [`word/document.xml#w:body{${origin}}`] });
  await page.close();
});
