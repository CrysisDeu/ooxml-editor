// p-pptx e2e: decks that cannot open say why in the status bar (no crash, no blank page, no earlier deck left
// on screen), and the Apache POI decks that needed a fix open and save.
//
//   npm run build && node --test --test-concurrency=1 apps/demo/e2e/unreadable.e2e.mjs
// Fixtures: packages/opc-patch/test/fixtures/unreadable/ (an encrypted copy of a repo fixture, see NOTICE.md) and
// a truncated copy written to $OOXML_E2E_OUT. With OOXML_POI_SLIDESHOW (Apache POI test-data/slideshow): every
// .pptx POI's own integration test notes mark as broken (test-data/poi-integration-exceptions.csv), the chart
// deck the viewer patch fixes (scripts/patch-ooxml.mjs), and a .pptm saved under its own extension.
import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import { FIX, useE2E, openDeck, titleShape, clickShape, saveAndCheck, assertHarness } from "./helpers.mjs";
import { rb } from "./ribbon.mjs";
// The input log rides with the declaration (input-recorder; roundtrip-harness input-ops.ts): keys are compared without it.
const noOps = (d) => d.filter((x) => !/^\[(ops|input)\]#/.test(x));

const ctx = useE2E("p-pptx-unreadable");
const POI = process.env.OOXML_POI_SLIDESHOW;
const GOOD = path.join(FIX, "pptx-008-placeholders.pptx");

async function newPage() {
  const page = await ctx.browser.newPage({ viewport: { width: 1400, height: 900 } });
  page.errors = [];
  page.on("pageerror", (e) => page.errors.push(e.message));
  page.on("dialog", (d) => void d.dismiss());
  await page.goto(ctx.base);
  return page;
}

/** Pick a file and wait until the status bar shows an error; return what the page shows. */
async function openFails(page, file) {
  await page.setInputFiles("#pick", file);
  // This file's own message: after an earlier failure the status bar is already an error.
  await page.waitForFunction((name) => { const st = document.getElementById("status"); return /\berror\b/.test(st.className) && st.textContent.startsWith(`${name} could not be opened: `); }, path.basename(file), { timeout: 30000 });
  return page.evaluate(() => ({
    status: document.getElementById("status").textContent,
    pres: !!window.__demo.pres,
    editor: !!window.__demo.editor,
    rail: document.getElementById("rail").children.length,
    save: document.getElementById("save").disabled,
    textbox: document.getElementById("textbox").disabled,
  }));
}

function assertClear(seen, name, words) {
  assert.ok(seen.status.startsWith(`${name} could not be opened: `), seen.status);
  assert.match(seen.status, words);
  assert.deepEqual({ pres: seen.pres, editor: seen.editor, rail: seen.rail, save: seen.save, textbox: seen.textbox }, { pres: false, editor: false, rail: 0, save: true, textbox: true });
}

test("an encrypted (password-protected) deck says so, and a good deck opens after it", async () => {
  const page = await newPage();
  const file = path.join(FIX, "unreadable/pptx-003-table-units-password-pw.pptx");
  const seen = await openFails(page, file);
  assertClear(seen, path.basename(file), /password-protected \(encrypted\)\. Remove the password in PowerPoint/);
  await openDeck(ctx, page, GOOD);
  assert.match(await page.textContent("#status"), /: \d+ slides$/);
  assert.deepEqual(page.errors, []);
  ctx.results.push({ label: "encrypted", status: seen.status });
  await page.close();
});

test("a damaged deck opened after a good one says so and leaves nothing of the good one on screen", async () => {
  const page = await newPage();
  await openDeck(ctx, page, GOOD);
  const cut = path.join(ctx.OUT, "truncated.pptx");
  fs.writeFileSync(cut, fs.readFileSync(GOOD).subarray(0, 4000));
  const seen = await openFails(page, cut);
  assertClear(seen, "truncated.pptx", /the file is damaged or is not a PowerPoint file/);
  // The canvas is cleared: no pixel of the earlier deck stays.
  const ink = await page.evaluate(() => {
    const c = document.getElementById("canvas");
    const d = c.getContext("2d").getImageData(0, 0, c.width, c.height).data;
    for (let i = 3; i < d.length; i += 4) if (d[i]) return true;
    return false;
  });
  assert.equal(ink, false);
  assert.deepEqual(page.errors, []);
  ctx.results.push({ label: "truncated", status: seen.status });
  await page.close();
});

/** The .pptx files POI's integration test notes list with an exception (each is a broken ZIP here). */
const poiBroken = () =>
  POI
    ? [...new Set(fs.readFileSync(path.join(POI, "../poi-integration-exceptions.csv"), "utf8").split("\n").map((l) => /^slideshow\/([^,]+\.pptx),/.exec(l)?.[1]).filter(Boolean))].sort()
    : [];

test("every deck Apache POI marks broken shows a clear message", { skip: !POI && "OOXML_POI_SLIDESHOW not set" }, async () => {
  const names = poiBroken();
  assert.ok(names.length >= 10, `POI broken decks: ${names.length}`);
  const page = await newPage();
  for (const f of names) {
    const seen = await openFails(page, path.join(POI, f));
    assertClear(seen, f, /the file is damaged or is not a PowerPoint file/);
    ctx.results.push({ label: `poi-broken ${f}`, status: seen.status });
  }
  assert.deepEqual(page.errors, []);
  await page.close();
});

test("POI chart-texture-bg.pptx (a tiled chart picture fill with no dpi) opens, edits and saves", { skip: !POI && "OOXML_POI_SLIDESHOW not set" }, async () => {
  const file = path.join(POI, "chart-texture-bg.pptx");
  const page = await newPage();
  await openDeck(ctx, page, file);
  assert.match(await page.textContent("#status"), /: 1 slides$/);
  // The slide is drawn (the chart's tiled picture included): the canvas is not blank.
  assert.ok(await page.evaluate(() => { const c = document.getElementById("canvas"); const d = c.getContext("2d").getImageData(0, 0, c.width, c.height).data; for (let i = 3; i < d.length; i += 4) if (d[i]) return true; return false; }));
  // Slide 1 holds only the chart: add a text box and type in it.
  await rb(page).click("#textbox");
  await page.waitForSelector(".ooxml-edit-box");
  await page.keyboard.type("p-pptx");
  await page.keyboard.press("Escape");
  await page.waitForFunction(() => !window.__demo.editor.state.editing);
  const { rules } = await saveAndCheck(ctx, page, file, "chart-texture-bg.p-pptx");
  assertHarness(rules);
  assert.deepEqual(page.errors, []);
  await page.close();
});

test("POI GeomLec1: a click on text drawn outside its shape's box selects the shape, a second click edits it", { skip: !POI && "OOXML_POI_SLIDESHOW not set" }, async () => {
  const file = path.join(POI, "ae.ac.uaeu.faculty_nafaachbili_GeomLec1.pptx");
  const page = await newPage();
  await openDeck(ctx, page, file);
  // Shape 2051's bottom-anchored text ("Math 260") is drawn above the top of its box.
  const at = await page.evaluate(async () => {
    const pres = window.__demo.pres;
    const k = 960 / pres.slideWidth;
    const r = (await pres.collectSlideRuns(0, 960)).find((r) => r.shapeId === "2051" && r.text.includes("Math"));
    const el = (await pres.collectSlideElements(0)).find((e) => e.shapeId === "2051");
    return { x: r.shapeX + r.inShapeX + 4, y: r.shapeY + r.inShapeY + r.h / 2, top: el.bounds.y * k, inViewer: !!(await pres.getElementContextAt(0, { x: (r.shapeX + r.inShapeX + 4) / k, y: (r.shapeY + r.inShapeY + r.h / 2) / k })) };
  });
  assert.ok(at.y < at.top, `the text line (${at.y}) is above the box (${at.top})`);
  assert.equal(at.inViewer, false, "the viewer's own hit test misses it");
  const box = await page.locator("#canvas").boundingBox();
  await page.mouse.click(box.x + at.x, box.y + at.y);
  await page.waitForFunction(() => window.__demo.editor.state.selected?.shapeId === "2051");
  await page.mouse.click(box.x + at.x, box.y + at.y);
  await page.waitForSelector(".ooxml-edit-box");
  await page.keyboard.press("End");
  await page.keyboard.type(" x");
  await page.keyboard.press("Escape");
  await page.waitForFunction(() => !window.__demo.editor.state.editing);
  const { rules, declared } = await saveAndCheck(ctx, page, file, "GeomLec1.p-pptx");
  assert.equal(noOps(declared).length, 1);
  assert.match(declared[0], /^ppt\/slides\/slide1\.xml#p:txBody\{p:\d+\}$/);
  assertHarness(rules);
  assert.deepEqual(page.errors, []);
  await page.close();
});

test("a .pptm (macros) saves under .pptm; the macro part is kept byte for byte (L1)", { skip: !POI && "OOXML_POI_SLIDESHOW not set" }, async () => {
  const file = path.join(POI, "SimpleMacro.pptm");
  const page = await newPage();
  await openDeck(ctx, page, file);
  const t = await titleShape(page);
  assert.ok(t, "a text shape on slide 1");
  await clickShape(page, t);
  await page.keyboard.press("End");
  await page.keyboard.type(" m");
  await page.keyboard.press("Escape");
  await page.waitForFunction(() => !window.__demo.editor.state.editing);
  const [dl] = await Promise.all([page.waitForEvent("download"), rb(page).click("#save")]);
  assert.equal(dl.suggestedFilename(), "SimpleMacro.edited.pptm");
  const { rules } = await saveAndCheck(ctx, page, file, "SimpleMacro.p-pptx");
  assertHarness(rules);
  await page.close();
});
