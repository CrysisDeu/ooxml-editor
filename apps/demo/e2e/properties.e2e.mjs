// Property tests through the real path (review 16, findings 1 and 10): random edit sequences given as a person gives
// them, keys, text, the selection on screen (PPTX) or the shell's setCaret command (DOCX), the format shortcuts, undo
// and redo, into the demo app in a browser. The app shell's input recorder logs them, the editor classes run them,
// the Save button saves, and the round-trip harness checks the save with the editor's declaration plus the recorder's
// log, so the expected-result oracle (L14) judges what the editor did against what was asked. No editor function is
// called directly and no test writes the op log.
//
// fast-check (MIT), fixed seed; OOXML_FC_SEED and OOXML_FC_RUNS widen a run (default 6 per file). OOXML_PROPS_ONLY=pptx|docx.
// A seeded bug (scripts/seed-check.mjs) is found when a property fails.
import { test, before, after } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import fc from "fast-check";
import { chromium } from "playwright-core";
import { checkRoundtrip, parseEdit } from "../../../packages/roundtrip-harness/dist/src/check.js";
import { startServer } from "../server.mjs";
import { rb } from "./ribbon.mjs";

const here = path.dirname(fileURLToPath(import.meta.url));
const FIX = path.resolve(here, "../../../packages/opc-patch/test/fixtures");
const SEED = Number(process.env.OOXML_FC_SEED ?? 20261214);
const RUNS = Number(process.env.OOXML_FC_RUNS ?? 6);
const ONLY = process.env.OOXML_PROPS_ONLY ?? "";
// A failing sequence again (the JSON array printed with the failure), once; OOXML_PROPS_KEEP=<dir> keeps the save there.
const REPLAY = process.env.OOXML_PROPS_REPLAY ? JSON.parse(process.env.OOXML_PROPS_REPLAY) : null;
const KEEP = process.env.OOXML_PROPS_KEEP ?? "";
const OUT = fs.mkdtempSync(path.join(process.env.TMPDIR ?? os.tmpdir(), "ooxml-props-"));
const PPTX = (process.env.OOXML_PROPS_PPTX ?? "pptx-008-placeholders.pptx,pptx-005-japanese-text.pptx").split(",");
const DOCX = (process.env.OOXML_PROPS_DOCX ?? "docx-001-type-scale.docx,docx-008-numbering.docx").split(",");

let server, browser, base;
before(async () => {
  server = await startServer(0);
  base = `http://127.0.0.1:${server.address().port}/`;
  browser = await chromium.launch({ executablePath: process.env.OOXML_CHROMIUM });
});
after(async () => {
  await browser?.close();
  server?.close();
  fs.rmSync(OUT, { recursive: true, force: true });
});

const frac = fc.noBias(fc.integer({ min: 0, max: 999 })).map((n) => n / 1000);
// A paragraph as a fraction, or -1: the paragraph of the last caret or selection, so that a format and a later edit
// often meet in one paragraph (the seeds K2 and K4 need that).
const para = fc.oneof({ weight: 1, arbitrary: frac }, { weight: 2, arbitrary: fc.constant(-1) });
const text = fc.string({ unit: fc.constantFrom("a", "B", " ", "é", "中", "x", "&"), minLength: 1, maxLength: 4 });
const cmd = fc.oneof(
  { weight: 4, arbitrary: fc.record({ k: fc.constant("type"), text }) },
  // A click somewhere (often in the paragraph worked on), then typing: an edit before a formatted range (seed K4).
  { weight: 3, arbitrary: fc.record({ k: fc.constant("type"), text, p: para, o: frac }) },
  { weight: 3, arbitrary: fc.record({ k: fc.constant("caret"), p: para, o: frac }) },
  { weight: 3, arbitrary: fc.record({ k: fc.constant("select"), p: para, o: frac, len: fc.integer({ min: 1, max: 6 }) }) },
  // A format as a person gives it: select some text (often in the paragraph worked on), then the shortcut.
  { weight: 3, arbitrary: fc.record({ k: fc.constant("fmt"), key: fc.constantFrom("b", "i", "u"), p: para, o: frac, len: fc.integer({ min: 1, max: 6 }) }) },
  { weight: 1, arbitrary: fc.record({ k: fc.constant("fmt"), key: fc.constantFrom("b", "i", "u") }) },
  { weight: 3, arbitrary: fc.record({ k: fc.constant("right") }) },
  // ArrowRight, then typing or Shift+Enter: after a format, at the formatted run's end (the seeds K9 and K11 need that).
  { weight: 2, arbitrary: fc.record({ k: fc.constant("right"), text }) },
  { weight: 1, arbitrary: fc.record({ k: fc.constant("right"), br: fc.constant(true) }) },
  { weight: 1, arbitrary: fc.record({ k: fc.constantFrom("enter", "br", "back", "del", "undo", "redo") }) },
  // r18 (review 17, finding 4): what a person also does. A real click on the text (DOCX: on the page; PPTX: in the
  // box), sometimes with Shift; the keys the oracle has to place from the layout or a word rule; Ctrl+Backspace and
  // Ctrl+Delete; held keys; a pause longer than the undo merge time (1 s), so the next typing is its own step.
  { weight: 3, arbitrary: fc.record({ k: fc.constant("click"), p: para, o: frac, shift: fc.boolean() }) },
  { weight: 2, arbitrary: fc.record({ k: fc.constant("click"), p: para, o: frac, shift: fc.constant(false), text }) },
  { weight: 3, arbitrary: fc.record({ k: fc.constant("nav"), key: fc.constantFrom("Home", "End", "ArrowUp", "ArrowDown", "Control+ArrowLeft", "Control+ArrowRight", "Shift+End", "Shift+Home") }) },
  { weight: 3, arbitrary: fc.record({ k: fc.constant("nav"), key: fc.constantFrom("Home", "End", "ArrowUp", "ArrowDown", "Control+ArrowLeft", "Control+ArrowRight"), text }) },
  { weight: 2, arbitrary: fc.record({ k: fc.constant("wdel"), key: fc.constantFrom("Control+Backspace", "Control+Delete") }) },
  { weight: 1, arbitrary: fc.record({ k: fc.constant("hold"), key: fc.constantFrom("Enter", "Backspace", "Control+z"), n: fc.integer({ min: 2, max: 3 }) }) },
  { weight: 2, arbitrary: fc.record({ k: fc.constant("pause"), ms: fc.integer({ min: 1600, max: 2000 }) }) },
  // Type, pause past the merge time, type again, undo: the undo takes back the second typing only (seeds S3, S4).
  { weight: 2, arbitrary: fc.record({ k: fc.constant("pause"), ms: fc.integer({ min: 1600, max: 2000 }), before: text, text, undo: fc.constant(true) }) },
);
/** A key held down: one press and n auto-repeats, as the browser sends them (keydown with repeat, then keyup). */
async function hold(page, key, n) {
  const parts = key.split("+"), k = parts.pop(), mods = parts;
  for (const m of mods) await page.keyboard.down(m);
  const code = k.length === 1 ? `Key${k.toUpperCase()}` : k;
  await page.keyboard.down(k);
  const cdp = await page.context().newCDPSession(page);
  for (let i = 0; i < n; i++)
    await cdp.send("Input.dispatchKeyEvent", { type: "rawKeyDown", key: k, code, windowsVirtualKeyCode: k === "Enter" ? 13 : k === "Backspace" ? 8 : k.toUpperCase().charCodeAt(0), autoRepeat: true, modifiers: mods.includes("Control") ? 2 : 0 });
  await page.keyboard.up(k);
  for (const m of mods.reverse()) await page.keyboard.up(m);
}
/** A real mouse click on a character of the PPTX box (paragraph p, a fraction o of its text). */
async function boxClick(page, p, o, shift) {
  const pt = await page.evaluate(([p, o]) => {
    const box = document.querySelector(".ooxml-edit-box");
    if (!box) return null;
    const divs = [...box.children];
    const i = p < 0 ? Math.min(window.__propsLastP ?? 0, divs.length - 1) : Math.floor(p * divs.length);
    window.__propsLastP = i;
    const nodes = [];
    const w = document.createTreeWalker(divs[i], NodeFilter.SHOW_TEXT);
    let n;
    while ((n = w.nextNode())) if (n.length) nodes.push(n);
    if (!nodes.length) return null;
    const total = nodes.reduce((s, x) => s + x.length, 0);
    let left = Math.min(total - 1, Math.floor(o * total));
    for (const x of nodes) {
      if (left < x.length) {
        const r = document.createRange();
        r.setStart(x, left);
        r.setEnd(x, left + 1);
        const b = r.getBoundingClientRect();
        return { x: b.left + b.width * 0.25, y: b.top + b.height / 2 };
      }
      left -= x.length;
    }
    return null;
  }, [p, o]);
  if (pt) await page.mouse.click(pt.x, pt.y, shift ? { modifiers: ["Shift"] } : {});
}
/** A real mouse click on the DOCX page, on a character the viewer drew (piece p of the body, a fraction o into it). */
async function pageClick(page, p, o, shift) {
  const pt = await page.evaluate(async ([p, o]) => {
    const d = window.__docx.doc, pages = [...document.getElementById("pages").children];
    const all = [];
    for (let i = 0; i < Math.min(d.pageCount, 3); i++) {
      const el = pages[i], r = el.getBoundingClientRect();
      for (const x of await d.collectPageRuns(i, { width: r.width })) if (x.source?.story === "body" && x.text.trim() && !x.inlineContent) all.push({ x, r });
    }
    if (!all.length) return null;
    const k = p < 0 ? Math.min(window.__propsLastPiece ?? 0, all.length - 1) : Math.floor(p * all.length);
    window.__propsLastPiece = k;
    const { x, r } = all[k];
    return { x: r.left + x.x + x.w * o, y: r.top + x.y + x.h / 2 };
  }, [p, o]);
  if (pt) await page.mouse.click(pt.x, pt.y, shift ? { modifiers: ["Shift"] } : {});
}
/** The steps both formats share. */
async function commonStep(page, c) {
  if (c.k === "nav") {
    await page.keyboard.press(c.key);
    if (c.text) await page.keyboard.type(c.text);
  } else if (c.k === "wdel") await page.keyboard.press(c.key);
  else if (c.k === "hold") await hold(page, c.key, c.n);
  else if (c.k === "pause") {
    if (c.before) await page.keyboard.type(c.before);
    await page.waitForTimeout(c.ms);
    if (c.text) await page.keyboard.type(c.text);
    if (c.undo) await page.keyboard.press("Control+z");
  }
  else return false;
  return true;
}

async function openPage(file, ready) {
  const ctx = await browser.newContext({ viewport: { width: 1400, height: 900 }, acceptDownloads: true });
  const page = await ctx.newPage();
  page.errors = [];
  page.on("pageerror", (e) => page.errors.push(String(e.message)));
  await page.goto(base);
  await page.setInputFiles("#pick", file);
  await page.waitForFunction(ready, null, { timeout: 60_000 });
  return page;
}
async function saveCheck(page, orig, g) {
  const declared = await page.evaluate((g) => window[g].editor.declaredEdits(), g);
  const parts = await page.evaluate((g) => window[g].editor.declaredParts?.() ?? { added: window[g].editor.addedParts?.() ?? [] }, g);
  if (process.env.OOXML_PROPS_DEBUG) console.error("declared", JSON.stringify(declared).slice(0, 300));
  if (!declared.length) return [];
  const [dl] = await Promise.all([page.waitForEvent("download"), rb(page).click("#save")]);
  const out = path.join(OUT, `s${Date.now()}`);
  await dl.saveAs(out);
  const rows = await checkRoundtrip(new Uint8Array(fs.readFileSync(orig)), new Uint8Array(fs.readFileSync(out)), { edits: declared.map(parseEdit), added: parts.added ?? [], removed: parts.removed ?? [], pasted: parts.pasted, copies: parts.copies, reopen: false, scratch: OUT });
  if (KEEP) {
    fs.mkdirSync(KEEP, { recursive: true });
    // As a session folder (the review's drive15.mjs layout), for its check and dump scripts.
    const fmt = path.extname(orig).slice(1);
    fs.copyFileSync(out, path.join(KEEP, `replay.saved.${fmt}`));
    fs.copyFileSync(orig, path.join(KEEP, `replay.orig.${fmt}`));
    fs.writeFileSync(path.join(KEEP, "replay.json"), JSON.stringify({ id: "replay", fmt, declared, parts }, null, 1));
  }
  fs.rmSync(out, { force: true });
  if (process.env.OOXML_PROPS_DEBUG) console.error("L14", rows.find((r) => r.id.startsWith("L14"))?.status, rows.find((r) => r.id.startsWith("L14"))?.detail.slice(0, 300));
  return rows.filter((r) => r.status === "FAIL").map((r) => `${r.id}: ${r.detail.slice(0, 400)}`);
}
const idle = (page) => page.waitForTimeout(40);

// ---------- PPTX: the text box of the largest text on slide 1 ----------
async function pptxBox(page) {
  const box = await page.evaluate(async () => {
    const pres = window.__demo.pres;
    const k = 960 / pres.slideWidth;
    const runs = (await pres.collectSlideRuns(0, 960)).filter((r) => r.shapeId && r.text.trim().length > 3);
    const els = new Map((await pres.collectSlideElements(0)).filter((e) => e.origin === "slide" && e.elementType === "shape").map((e) => [e.shapeId, e]));
    const r = runs.filter((x) => els.has(x.shapeId)).sort((a, b) => b.fontSize - a.fontSize)[0];
    return r ? { x: r.shapeX + r.inShapeX + Math.min(8, r.w / 2), y: r.shapeY + r.inShapeY + r.h / 2 } : null;
  });
  if (!box) return false;
  const c = await page.locator("#canvas").boundingBox();
  await page.mouse.click(c.x + box.x, c.y + box.y);
  await page.waitForSelector(".ooxml-selection", { timeout: 5000 });
  await page.mouse.click(c.x + box.x, c.y + box.y);
  await page.waitForSelector(".ooxml-edit-box", { timeout: 5000 });
  return true;
}
/** A DOM selection in the box at fractions, as a person makes it (drag or click). */
const domSelect = (page, p, o, len) =>
  page.evaluate(([p, o, len]) => {
    const box = document.querySelector(".ooxml-edit-box");
    const divs = [...box.children];
    const i = p < 0 ? Math.min(window.__propsLastP ?? 0, divs.length - 1) : Math.floor(p * divs.length);
    window.__propsLastP = i;
    const d = divs[i];
    const nodes = [];
    const w = document.createTreeWalker(d, NodeFilter.SHOW_TEXT);
    let n;
    while ((n = w.nextNode())) nodes.push(n);
    const total = nodes.reduce((s, x) => s + x.length, 0);
    const at = (off) => {
      let left = off;
      for (const x of nodes) {
        if (left <= x.length) return [x, left];
        left -= x.length;
      }
      return nodes.length ? [nodes[nodes.length - 1], nodes[nodes.length - 1].length] : [d, 0];
    };
    const a = Math.floor(o * (total + 1)), b = Math.min(total, a + len);
    const [an, ao] = at(a), [bn, bo] = at(b);
    document.getSelection().setBaseAndExtent(an, ao, bn, bo);
  }, [p, o, len]);

async function pptxStep(page, c) {
  if (await commonStep(page, c)) {
  } else if (c.k === "click") {
    await boxClick(page, c.p, c.o, c.shift);
    if (c.text) await page.keyboard.type(c.text);
  } else if (c.k === "type") {
    if (c.p !== undefined) await domSelect(page, c.p, c.o, 0);
    await page.keyboard.type(c.text);
  } else if (c.k === "caret") await domSelect(page, c.p, c.o, 0);
  else if (c.k === "select") await domSelect(page, c.p, c.o, c.len);
  else if (c.k === "fmt") {
    if (c.p !== undefined) await domSelect(page, c.p, c.o, c.len);
    await page.keyboard.press(`Control+${c.key}`);
  } else if (c.k === "right") {
    await page.keyboard.press("ArrowRight");
    if (c.text) await page.keyboard.type(c.text);
    if (c.br) await page.keyboard.press("Shift+Enter");
  }
  else if (c.k === "enter") await page.keyboard.press("Enter");
  else if (c.k === "br") await page.keyboard.press("Shift+Enter");
  else if (c.k === "back") await page.keyboard.press("Backspace");
  else if (c.k === "del") await page.keyboard.press("Delete");
  else if (c.k === "undo") await page.keyboard.press("Control+z");
  else if (c.k === "redo") await page.keyboard.press("Control+Shift+z");
  await idle(page);
}

// ---------- DOCX: the shell's setCaret command and the keys ----------
async function docxStep(page, c) {
  const ed = (fn, a) => page.evaluate(([src, a]) => new Function("e", "a", `return (${src})(e, a)`)(window.__docx.editor, a), [fn.toString(), a]);
  if (await commonStep(page, c)) {
  } else if (c.k === "click") {
    await page.evaluate(() => window.__docx.editor.idle?.());
    await pageClick(page, c.p, c.o, c.shift);
    if (c.text) await page.keyboard.type(c.text);
  } else if (c.k === "caret" || c.k === "select" || ((c.k === "fmt" || c.k === "type") && c.p !== undefined)) {
    await ed(
      async (e, [p, o, len]) => {
        const i = p < 0 ? Math.min(window.__propsLastP ?? 0, e.paraCount - 1) : Math.floor(p * e.paraCount), t = e.paraText(i);
        window.__propsLastP = i;
        const a = Math.floor(o * (t.length + 1)), b = Math.min(t.length, a + len);
        await e.setCaret({ i, o: b }, { i, o: a });
        e.focus();
      },
      [c.p, c.o, c.k === "caret" || c.k === "type" ? 0 : c.len],
    );
    if (c.k === "fmt") await page.keyboard.press(`Control+${c.key}`);
    if (c.k === "type") await page.keyboard.type(c.text);
  } else if (c.k === "type") await page.keyboard.type(c.text);
  else if (c.k === "fmt") await page.keyboard.press(`Control+${c.key}`);
  else if (c.k === "right") {
    await page.keyboard.press("ArrowRight");
    if (c.text) await page.keyboard.type(c.text);
    if (c.br) await page.keyboard.press("Shift+Enter");
  }
  else if (c.k === "enter" || c.k === "br") await page.keyboard.press(c.k === "br" ? "Shift+Enter" : "Enter");
  else if (c.k === "back") await page.keyboard.press("Backspace");
  else if (c.k === "del") await page.keyboard.press("Delete");
  else if (c.k === "undo") await page.keyboard.press("Control+z");
  else if (c.k === "redo") await page.keyboard.press("Control+Shift+z");
  await page.evaluate(() => window.__docx.editor.idle?.());
}

async function property(kind, file, runs) {
  const orig = path.join(FIX, file);
  let failure = null;
  await fc.assert(
    // A DOCX sequence starts where the person put the caret: the recorder knows no caret before the first setCaret.
    fc.asyncProperty(REPLAY ? fc.constant(REPLAY) : fc.tuple(fc.record({ k: fc.constant("caret"), p: frac, o: frac }), fc.array(cmd, { minLength: 2, maxLength: 10 })).map(([c, cs]) => (kind === "docx" ? [c, ...cs] : cs)), async (cmds) => {
      const page = await openPage(orig, kind === "pptx" ? () => window.__demo?.editor : () => window.__docx?.editor);
      try {
        if (kind === "pptx") {
          if (!(await pptxBox(page))) throw new Error("no text box on slide 1");
          for (const c of cmds) await pptxStep(page, c);
          await page.keyboard.press("Escape");
          await page.waitForFunction(() => !window.__demo.editor.state.editing, null, { timeout: 20_000 }).catch(() => {});
        } else {
          await page.evaluate(() => window.__docx.editor.focus());
          for (const c of cmds) await docxStep(page, c);
        }
        const f = await saveCheck(page, orig, kind === "pptx" ? "__demo" : "__docx");
        if (f.length) failure = f[0];
        assert.deepEqual(f, [], `${file} after ${JSON.stringify(cmds)}`);
        assert.deepEqual(page.errors, []);
      } finally {
        await page.context().close();
      }
    }),
    { seed: SEED, numRuns: REPLAY ? 1 : runs, endOnFailure: true },
  );
  return failure;
}

for (const f of PPTX) test(`properties (input path): random PPTX edits on ${f} are what was asked`, { skip: Boolean(ONLY) && ONLY !== "pptx", timeout: 3_600_000 }, () => property("pptx", f, RUNS));
for (const f of DOCX) test(`properties (input path): random DOCX edits on ${f} are what was asked`, { skip: Boolean(ONLY) && ONLY !== "docx", timeout: 3_600_000 }, () => property("docx", f, RUNS));
