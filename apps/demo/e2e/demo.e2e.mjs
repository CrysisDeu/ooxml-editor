// End-to-end tests of the demo in headless Chromium.
//
//   npm run build && node --test apps/demo/e2e/demo.e2e.mjs
//
// Env: OOXML_CHROMIUM (Chromium binary), OOXML_PRIVATE_CORPUS (private decks,
// read in place, never copied into the repo; skipped when absent),
// OOXML_E2E_OUT (where saved files and results.json go; must be outside the
// repo; default: a temp dir).
//
// No real IME exists in headless Chromium. Chinese input is driven two ways:
// CDP Input.imeSetComposition + Input.insertText (Chromium's own composition
// pipeline, the closest to a real IME we can get here) and synthetic
// CompositionEvents dispatched on the edit box.
import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import { openPackage } from "@ooxml-editor/opc-patch";
import { checkRoundtrip, parseEdit } from "../../../packages/roundtrip-harness/dist/src/check.js";
import { SOFFICE, FIX, PRIVATE, privateDecks, useE2E, openDeck as open, titleShape, clickShape, editorState, partText, assertHarness, waitPart } from "./helpers.mjs";
import { rb } from "./ribbon.mjs";
// The input log rides with the declaration (input-recorder; roundtrip-harness input-ops.ts): keys are compared without it.
const noOps = (d) => d.filter((x) => !/^\[(ops|input)\]#/.test(x));

const ctx = useE2E("a2-text");
const OUT = ctx.OUT;
const results = ctx.results;
const openDeck = (page, file, mode) => open(ctx, page, file, mode);

/** How far the edit box's first line sits from the canvas's first line (CSS px). */
async function misalignment(page, t) {
  return page.evaluate((t) => {
    const ed = document.querySelector(".ooxml-edit-box");
    const canvas = document.getElementById("canvas").getBoundingClientRect();
    // The text node that starts with the same text as the canvas run we clicked.
    const walker = document.createTreeWalker(ed, NodeFilter.SHOW_TEXT);
    const head = t.run.text.slice(0, 8);
    let node = null;
    for (let n = walker.nextNode(); n; n = walker.nextNode()) if (n.data.startsWith(head)) { node = n; break; }
    if (!node) return null;
    const n = Math.min(node.length, t.run.text.length);
    const r = document.createRange();
    r.setStart(node, 0);
    r.setEnd(node, n);
    const rect = r.getClientRects()[0];
    return { dx: +(rect.left - canvas.left - t.run.x).toFixed(1), dy: +(rect.top - canvas.top - t.run.y).toFixed(1), widthRatio: +(rect.width / t.run.w).toFixed(3), sameText: node.data.slice(0, n) === t.run.text.slice(0, n) };
  }, t);
}


/** The whole scenario on one deck; returns what the harness reported. */
async function scenario(file, label, { shotDir } = {}) {
  const page = await ctx.browser.newPage({ viewport: { width: 1100, height: 760 } });
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await openDeck(page, file);
  const t = await titleShape(page);
  assert.ok(t, "deck has an editable text shape on slide 1");
  await clickShape(page, t);
  const align = await misalignment(page, t);
  const part = "ppt/slides/slide1.xml";
  const original = await partText(page, part);

  // 1. edit the title: go to the end of the text and type
  await page.keyboard.press("Control+End");
  await page.keyboard.type(" (edited)");
  // 2. add a line
  await page.keyboard.press("Enter");
  await page.keyboard.type("Added line");
  if (shotDir) await page.screenshot({ path: path.join(shotDir, `${label}-1-typing.png`) });

  // 3. Chinese through Chromium's composition pipeline
  const cdp = await page.context().newCDPSession(page);
  const beforeIme = await partText(page, part);
  await cdp.send("Input.imeSetComposition", { text: "zhong", selectionStart: 5, selectionEnd: 5 });
  const mid = await editorState(page);
  const midText = await partText(page, part);
  assert.equal(mid.composing, true, "composition started");
  assert.equal(midText, beforeIme, "nothing committed while composing");
  await cdp.send("Input.imeSetComposition", { text: "中文", selectionStart: 2, selectionEnd: 2 });
  assert.equal(await partText(page, part), beforeIme, "still nothing committed");
  await cdp.send("Input.insertText", { text: "中文" });
  await page.waitForFunction(() => !window.__demo.editor.state.composing);
  await waitPart(page, part, (t) => t.includes("中文"));
  const afterIme = await partText(page, part);
  assert.ok(!afterIme.includes("zhong"), "preedit text never committed");

  // 4. Chinese through synthetic composition events
  await page.evaluate(() => {
    const ed = document.querySelector(".ooxml-edit-box");
    ed.dispatchEvent(new CompositionEvent("compositionstart", { data: "" }));
    ed.dispatchEvent(new CompositionEvent("compositionupdate", { data: "ce" }));
  });
  assert.equal(await partText(page, part), afterIme, "synthetic: nothing committed while composing");
  await page.evaluate(() => document.querySelector(".ooxml-edit-box").dispatchEvent(new CompositionEvent("compositionend", { data: "测试" })));
  await waitPart(page, part, (t) => t.includes("测试"));
  if (shotDir) await page.screenshot({ path: path.join(shotDir, `${label}-2-chinese.png`) });

  // 5. undo / redo
  await page.keyboard.press("Control+z");
  await waitPart(page, part, (t) => !t.includes("测试"));
  assert.ok((await partText(page, part)).includes("中文"), "undo removed only the last edit");
  await page.keyboard.press("Control+Shift+z");
  await waitPart(page, part, (t) => t.includes("测试"));
  await page.keyboard.press("Control+y"); // nothing left to redo: no change
  await page.keyboard.press("Control+z");
  await waitPart(page, part, (t) => !t.includes("测试"));

  // 6. leave the box and save
  await page.keyboard.press("Escape");
  await page.waitForFunction(() => !window.__demo.editor.state.editing);
  if (shotDir) await page.screenshot({ path: path.join(shotDir, `${label}-3-after-edit.png`) });
  const declared = await page.evaluate(() => window.__demo.editor.declaredEdits());
  const [download] = await Promise.all([page.waitForEvent("download"), rb(page).click("#save")]);
  const savedPath = path.join(OUT, `${label}.a2-edited.pptx`);
  await download.saveAs(savedPath);
  const finalText = await partText(page, part);
  assert.notEqual(finalText, original);
  assert.ok(finalText.includes("Added line") && finalText.includes("中文") && !finalText.includes("测试"));

  // 7. harness on the saved file
  const orig = new Uint8Array(fs.readFileSync(file));
  const saved = new Uint8Array(fs.readFileSync(savedPath));
  const rules = await checkRoundtrip(orig, saved, { edits: declared.map(parseEdit), reopen: true, viewer: ctx.harnessViewer, scratch: OUT, ...SOFFICE });

  // 8. reopen the saved file in the demo and read the text back from the viewer
  await openDeck(page, savedPath);
  const texts = await page.evaluate(async () => (await window.__demo.pres.collectSlideRuns(0, 960)).map((r) => r.text).join("|"));
  if (shotDir) await page.screenshot({ path: path.join(shotDir, `${label}-4-reopened.png`) });
  await page.close();
  results.push({ label, declared, align, rules, reopenedHasText: texts.includes("Added line") && texts.includes("中文"), pageErrors: errors });
  return { rules, texts, errors };
}

for (const f of ["pptx-007-group-connectors.pptx", "pptx-008-placeholders.pptx", "pptx-005-japanese-text.pptx"]) {
  test(`edit, IME, undo, save on ${f}`, async () => {
    const shots = process.env.OOXML_EVIDENCE_DIR;
    const { rules, texts, errors } = await scenario(path.join(FIX, f), f.replace(".pptx", ""), { shotDir: shots });
    assertHarness(rules);
    assert.ok(texts.includes("Added line") && texts.includes("中文"), "reopened deck shows the new text");
    assert.deepEqual(errors, []);
  });
}

test("empty placeholder: typing creates a run with the endParaRPr format", async () => {
  // Build the fixture: the title placeholder of pptx-008 with its text removed.
  const pkg = await openPackage(new Uint8Array(fs.readFileSync(path.join(FIX, "pptx-008-placeholders.pptx"))));
  const part = "ppt/slides/slide1.xml";
  const xml = await pkg.readText(part);
  const from = xml.indexOf('<a:p><a:r><a:rPr lang="en-GB"/><a:t>Title placeholder');
  const to = xml.indexOf("</a:p>", from) + 6;
  await pkg.editPart(part, [{ start: from, end: to, insert: '<a:p><a:endParaRPr lang="zh-CN" altLang="en-US"/></a:p>' }]);
  const file = path.join(OUT, "empty-placeholder.pptx");
  fs.writeFileSync(file, await pkg.save());

  const page = await ctx.browser.newPage({ viewport: { width: 1100, height: 760 } });
  await openDeck(page, file);
  const ph = await page.evaluate(async () => {
    const els = await window.__demo.pres.collectSlideElements(0);
    return els.find((e) => e.shapeId === "3");
  });
  assert.ok(ph, "the empty title placeholder is reported");
  const scale = 960 / (await page.evaluate(() => window.__demo.pres.slideWidth));
  const box = await page.locator("#canvas").boundingBox();
  const at = [box.x + (ph.bounds.x + ph.bounds.width / 2) * scale, box.y + (ph.bounds.y + ph.bounds.height / 2) * scale];
  await page.mouse.click(...at); // select
  await page.waitForSelector(".ooxml-selection");
  await page.mouse.click(...at); // edit
  await page.waitForSelector(".ooxml-edit-box");
  await page.keyboard.type("New title ");
  const cdp = await page.context().newCDPSession(page);
  await cdp.send("Input.imeSetComposition", { text: "biaoti", selectionStart: 6, selectionEnd: 6 });
  await cdp.send("Input.insertText", { text: "标题" });
  await waitPart(page, part, (t) => t.includes("标题"));
  const text = await partText(page, part);
  assert.ok(text.includes('<a:p><a:r><a:rPr lang="zh-CN" altLang="en-US"/><a:t>New title 标题</a:t></a:r><a:endParaRPr lang="zh-CN" altLang="en-US"/></a:p>'), text.slice(from - 20, from + 200));
  await page.keyboard.press("Escape");
  const declared = await page.evaluate(() => window.__demo.editor.declaredEdits());
  const [download] = await Promise.all([page.waitForEvent("download"), rb(page).click("#save")]);
  const savedPath = path.join(OUT, "empty-placeholder.a2-edited.pptx");
  await download.saveAs(savedPath);
  await page.close();
  const rules = await checkRoundtrip(new Uint8Array(fs.readFileSync(file)), new Uint8Array(fs.readFileSync(savedPath)), { edits: declared.map(parseEdit), reopen: true, viewer: ctx.harnessViewer, scratch: OUT, ...SOFFICE });
  results.push({ label: "empty-placeholder (generated from pptx-008)", declared, rules });
  assertHarness(rules);
});

test("a selection across a paragraph end declares exactly the paragraphs it merged or removed (review 2, P2)", async () => {
  const file = path.join(FIX, "pptx-008-placeholders.pptx");
  const page = await ctx.browser.newPage({ viewport: { width: 1100, height: 760 } });
  await openDeck(page, file);
  const sh = await page.evaluate(async () => {
    const runs = await window.__demo.pres.collectSlideRuns(0, 960);
    const r = runs.find((x) => x.text.startsWith("Body placeholder idx 1"));
    return r && { shapeId: r.shapeId, run: { x: r.shapeX + r.inShapeX, y: r.shapeY + r.inShapeY, w: r.w, h: r.h, text: r.text } };
  });
  assert.ok(sh);
  await clickShape(page, sh);
  // From the end of paragraph 0 to the end of paragraph 1, then Delete: p:0 takes p:1's place.
  await page.evaluate(() => {
    const box = document.querySelector(".ooxml-edit-box");
    const [d0, d1] = [box.querySelector('[data-p="0"]'), box.querySelector('[data-p="1"]')];
    const r = document.createRange();
    r.setStart(d0, d0.childNodes.length);
    r.setEnd(d1, d1.childNodes.length);
    const sel = document.getSelection();
    sel.removeAllRanges();
    sel.addRange(r);
  });
  await page.keyboard.press("Delete");
  await page.keyboard.press("Escape");
  await page.waitForFunction(() => !window.__demo.editor.state.editing);
  const declared = await page.evaluate(() => window.__demo.editor.declaredEdits());
  assert.deepEqual(noOps(declared), ["ppt/slides/slide1.xml#p:txBody{p:0,p:1}"]);
  const [download] = await Promise.all([page.waitForEvent("download"), rb(page).click("#save")]);
  const savedPath = path.join(OUT, "paragraph-merge-pptx-008.pptx");
  await download.saveAs(savedPath);
  await page.close();
  const rules = await checkRoundtrip(new Uint8Array(fs.readFileSync(file)), new Uint8Array(fs.readFileSync(savedPath)), { edits: declared.map(parseEdit), reopen: true, viewer: ctx.harnessViewer, scratch: OUT, ...SOFFICE });
  results.push({ label: "selection across a paragraph end, Delete (pptx-008)", declared, rules });
  assertHarness(rules);
});

test("Tab inside the edit box types a tab and keeps the focus there (review 3, 11a)", async () => {
  const file = path.join(FIX, "pptx-008-placeholders.pptx");
  const page = await ctx.browser.newPage({ viewport: { width: 1100, height: 760 } });
  await openDeck(page, file);
  const sh = await page.evaluate(async () => {
    const runs = await window.__demo.pres.collectSlideRuns(0, 960);
    const r = runs.find((x) => x.text.startsWith("Body placeholder idx 1"));
    return r && { shapeId: r.shapeId, run: { x: r.shapeX + r.inShapeX, y: r.shapeY + r.inShapeY, w: r.w, h: r.h, text: r.text } };
  });
  await clickShape(page, sh);
  await page.keyboard.press("Control+Home");
  await page.keyboard.press("Tab");
  assert.ok(await page.evaluate(() => document.activeElement?.classList.contains("ooxml-edit-box")), "focus stays in the edit box");
  await page.keyboard.type("x");
  await page.keyboard.press("Escape");
  await page.waitForFunction(() => !window.__demo.editor.state.editing);
  const part = "ppt/slides/slide1.xml";
  assert.ok((await partText(page, part)).includes("<a:t>\txBody placeholder idx 1"), "a tab and the typed x went into the text");
  const declared = await page.evaluate(() => window.__demo.editor.declaredEdits());
  assert.deepEqual(noOps(declared), ["ppt/slides/slide1.xml#p:txBody{p:0}"]);
  const [download] = await Promise.all([page.waitForEvent("download"), rb(page).click("#save")]);
  const savedPath = path.join(OUT, "tab-in-box-pptx-008.pptx");
  await download.saveAs(savedPath);
  await page.close();
  const rules = await checkRoundtrip(new Uint8Array(fs.readFileSync(file)), new Uint8Array(fs.readFileSync(savedPath)), { edits: declared.map(parseEdit), reopen: true, viewer: ctx.harnessViewer, scratch: OUT, ...SOFFICE });
  results.push({ label: "Tab then x in the body text (pptx-008)", declared, rules });
  assertHarness(rules);
});

test("undo back to the original takes the shape out of the declaration (review 4, finding 13)", async () => {
  const file = path.join(FIX, "pptx-007-group-connectors.pptx");
  const page = await ctx.browser.newPage({ viewport: { width: 1100, height: 760 } });
  await openDeck(page, file);
  const shapes = await page.evaluate(async () => {
    const runs = await window.__demo.pres.collectSlideRuns(0, 960);
    const firstBy = new Map();
    for (const r of runs) if (r.shapeId && r.text.trim() && !firstBy.has(r.shapeId)) firstBy.set(r.shapeId, { shapeId: r.shapeId, run: { x: r.shapeX + r.inShapeX, y: r.shapeY + r.inShapeY, w: r.w, h: r.h, text: r.text } });
    return [...firstBy.values()].slice(0, 2);
  });
  const typeIn = async (sh, text) => {
    await clickShape(page, sh);
    await page.keyboard.press("Control+End");
    await page.keyboard.type(text);
    await page.keyboard.press("Escape");
    await page.waitForFunction(() => !window.__demo.editor.state.editing);
  };
  await typeIn(shapes[0], " a");
  await page.keyboard.press("Control+z");
  await page.waitForFunction(() => window.__demo.editor.declaredEdits().filter((d) => !d.startsWith("[input]#")).length === 0);
  await typeIn(shapes[1], " b");
  const declared = await page.evaluate(() => window.__demo.editor.declaredEdits());
  assert.equal(noOps(declared).length, 1);
  assert.doesNotMatch(declared[0], new RegExp(`shape:${shapes[0].shapeId}\\b`), declared[0]);
  await page.close();
});

test("IME cancelled over a selection changes nothing (review 4, finding 11)", async () => {
  const file = path.join(FIX, "pptx-008-placeholders.pptx");
  const page = await ctx.browser.newPage({ viewport: { width: 1100, height: 760 } });
  await openDeck(page, file);
  const part = "ppt/slides/slide1.xml";
  const orig = await partText(page, part);
  const sh = await page.evaluate(async () => {
    const runs = await window.__demo.pres.collectSlideRuns(0, 960);
    const r = runs.find((x) => x.text.startsWith("Body placeholder idx 1"));
    return r && { shapeId: r.shapeId, run: { x: r.shapeX + r.inShapeX, y: r.shapeY + r.inShapeY, w: r.w, h: r.h, text: r.text } };
  });
  await clickShape(page, sh);
  await page.evaluate(() => {
    const d = document.querySelector('.ooxml-edit-box [data-p="0"]');
    const w = document.createTreeWalker(d, NodeFilter.SHOW_TEXT);
    const n = w.nextNode();
    const r = document.createRange();
    r.setStart(n, 0);
    r.setEnd(n, 15);
    const sel = document.getSelection();
    sel.removeAllRanges();
    sel.addRange(r);
  });
  const cdp = await page.context().newCDPSession(page);
  await cdp.send("Input.imeSetComposition", { text: "ab", selectionStart: 2, selectionEnd: 2 });
  await cdp.send("Input.imeSetComposition", { text: "", selectionStart: 0, selectionEnd: 0 });
  await cdp.send("Input.insertText", { text: "" });
  await page.waitForFunction(() => !window.__demo.editor.state.composing);
  await page.waitForFunction(() => document.getSelection()?.toString().length === 15, null, { timeout: 5000 });
  await page.keyboard.press("Escape");
  await page.waitForFunction(() => !window.__demo.editor.state.editing);
  assert.equal(await partText(page, part), orig, "the selected text is still there");
  const st = await page.evaluate(() => ({ canUndo: window.__demo.editor.state.canUndo, declared: window.__demo.editor.declaredEdits().filter((d) => !d.startsWith("[input]#")) }));
  assert.deepEqual(st, { canUndo: false, declared: [] });
  await page.close();
});

test("undo and redo across two shapes, outside the edit box", async () => {
  const file = path.join(FIX, "pptx-007-group-connectors.pptx");
  const page = await ctx.browser.newPage({ viewport: { width: 1100, height: 760 } });
  await openDeck(page, file);
  const part = "ppt/slides/slide1.xml";
  const original = await partText(page, part);
  const shapes = await page.evaluate(async () => {
    const pres = window.__demo.pres;
    const runs = await pres.collectSlideRuns(0, 960);
    const firstBy = new Map();
    for (const r of runs) if (r.shapeId && r.text.trim() && !firstBy.has(r.shapeId)) firstBy.set(r.shapeId, { shapeId: r.shapeId, run: { x: r.shapeX + r.inShapeX, y: r.shapeY + r.inShapeY, w: r.w, h: r.h, text: r.text } });
    return [...firstBy.values()].slice(0, 2);
  });
  assert.equal(shapes.length, 2);
  for (const [i, sh] of shapes.entries()) {
    await clickShape(page, sh);
    await page.keyboard.press("Control+End");
    await page.keyboard.type(` shape${i}`);
    await page.keyboard.press("Escape");
    await page.waitForFunction(() => !window.__demo.editor.state.editing);
  }
  assert.match((await page.evaluate(() => window.__demo.editor.declaredPartEdits())).join(" "), /^ppt\/slides\/slide1\.xml#p:spTree\{shape:(\d+)\/txBody,shape:\1\/p:\d+,shape:(\d+)\/txBody,shape:\2\/p:\d+\}$/);
  await page.keyboard.press("Control+z");
  await waitPart(page, part, (t) => !t.includes("shape1"));
  assert.ok((await partText(page, part)).includes("shape0"));
  await page.keyboard.press("Control+z");
  await waitPart(page, part, (t) => !t.includes("shape0"));
  assert.equal(await partText(page, part), original, "two undos give back the original part text");
  assert.deepEqual((await page.evaluate(() => window.__demo.editor.state)).editedParts, [], "the part is no longer marked edited");
  await rb(page).click("#redo");
  await waitPart(page, part, (t) => t.includes("shape0"));
  await page.keyboard.press("Control+Shift+z");
  await waitPart(page, part, (t) => t.includes("shape1"));
  const [download] = await Promise.all([page.waitForEvent("download"), rb(page).click("#save")]);
  const savedPath = path.join(OUT, "two-shapes.a2-edited.pptx");
  await download.saveAs(savedPath);
  const declared = await page.evaluate(() => window.__demo.editor.declaredEdits());
  await page.close();
  const rules = await checkRoundtrip(new Uint8Array(fs.readFileSync(file)), new Uint8Array(fs.readFileSync(savedPath)), { edits: declared.map(parseEdit), reopen: true, viewer: ctx.harnessViewer, scratch: OUT, ...SOFFICE });
  results.push({ label: "two shapes, undo x2, redo x2 (pptx-007)", declared, rules });
  assertHarness(rules);
});

test("IME: Esc while composing keeps the box; commit then close keeps the text; click away keeps the preedit", async () => {
  // The review of main @ 77577b0, P1d-P1f (evidence/browser.mjs), on pptx-008.
  const file = path.join(FIX, "pptx-008-placeholders.pptx");
  const part = "ppt/slides/slide1.xml";
  const page = await ctx.browser.newPage({ viewport: { width: 1100, height: 760 } });
  await openDeck(page, file);
  const t = await titleShape(page);
  const cdp = await page.context().newCDPSession(page);
  await clickShape(page, t);
  await page.keyboard.press("End");
  // P1d: Esc during composition is the input method's (cancel), not "close the box".
  await cdp.send("Input.imeSetComposition", { text: "wen", selectionStart: 3, selectionEnd: 3 });
  await page.keyboard.press("Escape");
  await page.waitForTimeout(300);
  assert.equal(await page.locator(".ooxml-edit-box").count(), 1, "box still open after Esc while composing");
  await cdp.send("Input.insertText", { text: "文" });
  await waitPart(page, part, (x) => x.includes("文"));
  // P1e: compositionend then Escape in the same task: the committed text is kept.
  await cdp.send("Input.imeSetComposition", { text: "ce", selectionStart: 2, selectionEnd: 2 });
  await page.evaluate(() => {
    const el = document.querySelector(".ooxml-edit-box");
    el.dispatchEvent(new CompositionEvent("compositionend", { data: "测", bubbles: true }));
    el.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
  });
  await waitPart(page, part, (x) => x.includes("测"));
  await page.waitForFunction(() => !window.__demo.editor.state.editing);
  await cdp.send("Input.imeSetComposition", { text: "", selectionStart: 0, selectionEnd: 0 }).catch(() => {});
  // P1f: clicking another place on the slide while composing keeps the preedit.
  await clickShape(page, t);
  await page.keyboard.press("End");
  await cdp.send("Input.imeSetComposition", { text: "xie", selectionStart: 3, selectionEnd: 3 });
  const box = await page.locator("#canvas").boundingBox();
  await page.mouse.click(box.x + 900, box.y + 520); // empty slide area
  await waitPart(page, part, (x) => x.includes("xie"));
  await page.close();
});

test("view-only mode never fetches the editor chunk", async () => {
  const page = await ctx.browser.newPage();
  const urls = [];
  page.on("request", (r) => urls.push(new URL(r.url()).pathname));
  await openDeck(page, path.join(FIX, "pptx-007-group-connectors.pptx"), "view");
  const t = await titleShape(page);
  const box = await page.locator("#canvas").boundingBox();
  await page.mouse.click(box.x + t.run.x + 5, box.y + t.run.y + 5);
  await page.waitForTimeout(300); // a click handler, if any were loaded, would have run
  const own = urls.filter((u) => !u.startsWith("/vendor/"));
  assert.deepEqual(await page.locator(".ooxml-edit-box, .ooxml-selection").count(), 0);
  assert.ok(own.includes("/main.js"));
  assert.ok(!own.some((u) => u.includes("editor") || u.startsWith("/chunks/")), own.join(" "));
  assert.equal(await page.locator("#save").isVisible(), false);
  fs.writeFileSync(path.join(OUT, "view-only-requests.json"), JSON.stringify(urls, null, 1));
  results.push({ label: "view-only network log", requests: own });

  const page2 = await ctx.browser.newPage();
  const urls2 = [];
  page2.on("request", (r) => urls2.push(new URL(r.url()).pathname));
  await openDeck(page2, path.join(FIX, "pptx-007-group-connectors.pptx"));
  assert.ok(urls2.includes("/editor.js"), "edit mode does fetch it (control)");
  results.push({ label: "edit-mode network log", requests: urls2.filter((u) => !u.startsWith("/vendor/")) });
  await page.close();
  await page2.close();
});

privateDecks().forEach((f, i) => {
  test(`private deck P${i + 1}`, async () => {
    const shots = path.join(PRIVATE, "evidence");
    fs.mkdirSync(shots, { recursive: true });
    const { rules, texts } = await scenario(path.join(PRIVATE, f), `P${i + 1}`, { shotDir: shots });
    assertHarness(rules);
    assert.ok(texts.includes("Added line"));
  });
});
