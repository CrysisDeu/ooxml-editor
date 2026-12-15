// a3 e2e: select, move (drag, arrows), resize (handles), add a text box,
// delete a shape, undo; every save checked by the round-trip harness.
//
//   npm run build && node --test --test-concurrency=1 apps/demo/e2e/shapes.e2e.mjs
import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import { openPackage, indexXml } from "@ooxml-editor/opc-patch";
import { FIX, PRIVATE, privateDecks, useE2E, openDeck, shapes, titleShape, canvasBox, drag, editorState, partText, saveAndCheck, assertHarness, xfrmOf, waitPart, until } from "./helpers.mjs";
import { rb } from "./ribbon.mjs";
// The input log rides with the declaration (input-recorder; roundtrip-harness input-ops.ts): keys are compared without it.
const noOps = (d) => d.filter((x) => !/^\[(ops|input)\]#/.test(x));

const ctx = useE2E("a3-shapes");
const SLIDE = "ppt/slides/slide1.xml";
const F007 = path.join(FIX, "pptx-007-group-connectors.pptx");
const F008 = path.join(FIX, "pptx-008-placeholders.pptx");
const NUDGE = 91440;

async function newPage(file) {
  const page = await ctx.browser.newPage({ viewport: { width: 1100, height: 760 } });
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  page.errors = errors;
  await openDeck(ctx, page, file);
  await page.bringToFront();
  return page;
}

const emuPerPx = (page) => page.evaluate(() => window.__demo.pres.slideWidth / 960);

/** Click points inside a shape until the editor selects that shape. */
async function selectShape(page, s) {
  const box = await canvasBox(page);
  for (const [fx, fy] of [[0.5, 0.5], [0.15, 0.5], [0.85, 0.5], [0.5, 0.2], [0.5, 0.8], [0.05, 0.05]]) {
    const w = Math.max(s.w, 1), h = Math.max(s.h, 1);
    await page.mouse.click(box.x + s.x + w * fx, box.y + s.y + h * fy);
    await page.waitForFunction(() => window.__demo.editor.state.selected !== null, null, { timeout: 2000 }).catch(() => {});
    if ((await editorState(page)).selected?.shapeId === s.shapeId) return;
    await page.keyboard.press("Escape");
  }
  throw new Error(`could not select shape ${s.shapeId}`);
}

/** Drag the selection frame body from its centre. */
async function dragFrame(page, dx, dy) {
  await mark(page);
  const f = await page.locator(".ooxml-selection").boundingBox();
  const c = await canvasBox(page);
  await drag(page, f.x - c.x + f.width / 2, f.y - c.y + f.height / 2, dx, dy);
}

async function dragHandle(page, dir, dx, dy) {
  await mark(page);
  const h = await page.locator(`.ooxml-handle[data-handle="${dir}"]`).boundingBox();
  const c = await canvasBox(page);
  await drag(page, h.x - c.x + h.width / 2, h.y - c.y + h.height / 2, dx, dy);
}

/** Wait until the part's text no longer equals `prev`. */
const changed = (page, prev) => waitPart(page, SLIDE, (t) => t !== prev, "a change");
/** Wait for a NEW selection of shape id (the editor reselects after it re-renders). */
async function selectedAgain(page, id, after) {
  const seq = after ?? lastSeq;
  await page.waitForFunction(([id, seq]) => window.__demo.editor.state.selected?.shapeId === id && window.__demo.editor.state.selected.seq > seq, [id, seq]);
}
const seqNow = async (page) => (await editorState(page)).selected?.seq ?? 0;
/** Selection seq just before the last action; selectedAgain waits past it. */
let lastSeq = 0;
const mark = async (page) => (lastSeq = await seqNow(page));

/** Undo everything; the part must be the original again and nothing marked edited. */
async function undoAll(page, original) {
  await mark(page);
  for (let i = 0; i < 50 && (await editorState(page)).canUndo; i++) {
    const prev = await partText(page, SLIDE);
    await page.keyboard.press("Control+z");
    await changed(page, prev);
  }
  assert.equal(await partText(page, SLIDE), original);
  assert.deepEqual((await editorState(page)).editedParts, []);
}

test("drag moves a top-level shape: only its a:off changes", async () => {
  const page = await newPage(F007);
  const original = await partText(page, SLIDE);
  const t = await titleShape(page);
  const s = (await shapes(page)).find((x) => x.shapeId === t.shapeId);
  await selectShape(page, s);
  const k = await emuPerPx(page);
  const before = xfrmOf(original, s.shapeId);
  await dragFrame(page, 40, 24);
  await changed(page, original);
  await selectedAgain(page, s.shapeId);
  const after = xfrmOf(await partText(page, SLIDE), s.shapeId);
  assert.deepEqual(after, { ...before, x: before.x + Math.round(40 * k), y: before.y + Math.round(24 * k) });
  const { rules, declared } = await saveAndCheck(ctx, page, F007, "a3-move-drag-pptx-007");
  assert.deepEqual(noOps(declared), [`${SLIDE}#p:spPr{xfrm}`]);
  assertHarness(rules);
  await undoAll(page, original);
  assert.deepEqual(page.errors, []);
  await page.close();
});

test("arrow keys nudge 0.1 inch per press, written as one undo step", async () => {
  const page = await newPage(F007);
  const original = await partText(page, SLIDE);
  const t = await titleShape(page);
  const s = (await shapes(page)).find((x) => x.shapeId === t.shapeId);
  await selectShape(page, s);
  const before = xfrmOf(original, s.shapeId);
  await mark(page);
  for (const k of ["ArrowRight", "ArrowRight", "ArrowRight", "ArrowDown"]) await page.keyboard.press(k);
  await changed(page, original);
  await selectedAgain(page, s.shapeId);
  assert.deepEqual(xfrmOf(await partText(page, SLIDE), s.shapeId), { ...before, x: before.x + 3 * NUDGE, y: before.y + NUDGE });
  const { rules } = await saveAndCheck(ctx, page, F007, "a3-move-arrows-pptx-007");
  assertHarness(rules);
  await page.keyboard.press("Control+z"); // one step undoes the whole burst
  await waitPart(page, SLIDE, (t) => t === original, "the original text");
  await page.close();
});

test("handles resize: se changes a:ext, nw changes a:off and a:ext", async () => {
  const page = await newPage(F007);
  const original = await partText(page, SLIDE);
  const t = await titleShape(page);
  const s = (await shapes(page)).find((x) => x.shapeId === t.shapeId);
  await selectShape(page, s);
  const k = await emuPerPx(page);
  const b0 = xfrmOf(original, s.shapeId);
  await dragHandle(page, "se", -60, 30);
  await changed(page, original);
  await selectedAgain(page, s.shapeId);
  const mid = await partText(page, SLIDE);
  assert.deepEqual(xfrmOf(mid, s.shapeId), { ...b0, cx: b0.cx - Math.round(60 * k), cy: b0.cy + Math.round(30 * k) });
  await dragHandle(page, "nw", 20, 10);
  await changed(page, mid);
  await selectedAgain(page, s.shapeId);
  const b2 = xfrmOf(await partText(page, SLIDE), s.shapeId);
  assert.equal(b2.x, b0.x + Math.round(20 * k));
  assert.equal(b2.cx, b0.cx - Math.round(60 * k) - Math.round(20 * k));
  const { rules, declared } = await saveAndCheck(ctx, page, F007, "a3-resize-pptx-007");
  assert.deepEqual(noOps(declared), [`${SLIDE}#p:spPr{xfrm}`]);
  assertHarness(rules);
  await page.close();
});

test("a group child moves in the group's child space (chExt twice ext)", async () => {
  const page = await newPage(F007);
  const original = await partText(page, SLIDE);
  const idx = indexXml(original);
  const grp = idx.elements.find((e) => e.name === "p:grpSp");
  const childIds = idx.elements.filter((e) => e.name === "p:cNvPr" && e.start > grp.start && e.end < grp.end && idx.elements[idx.elements[e.parent].parent].name === "p:sp").map((e) => e.attributes.id);
  const s = (await shapes(page)).find((x) => childIds.includes(x.shapeId));
  assert.ok(s, "a group child is selectable");
  await selectShape(page, s);
  const k = await emuPerPx(page);
  const before = xfrmOf(original, s.shapeId);
  await dragFrame(page, 30, 0);
  await changed(page, original);
  await selectedAgain(page, s.shapeId);
  const after = xfrmOf(await partText(page, SLIDE), s.shapeId);
  assert.equal(after.x - before.x, Math.round(30 * k * 2));
  assert.equal(after.y, before.y);
  const { rules } = await saveAndCheck(ctx, page, F007, "a3-group-child-pptx-007");
  assertHarness(rules);
  // The viewer draws the child 30 px to the right.
  const moved = (await shapes(page)).find((x) => x.shapeId === s.shapeId);
  assert.ok(Math.abs(moved.x - s.x - 30) < 1, `${moved.x} vs ${s.x}`);
  await page.close();
});

test("a placeholder with an empty p:spPr gets an a:xfrm when moved", async () => {
  const page = await newPage(F008);
  const original = await partText(page, SLIDE);
  assert.ok(original.includes('<p:cNvPr id="3" name="Title"/>') && /<p:cNvPr id="3"[^]*?<p:spPr\/>/.test(original));
  const s = (await shapes(page)).find((x) => x.shapeId === "3");
  await selectShape(page, s);
  const k = await emuPerPx(page);
  await dragFrame(page, 0, 40);
  await changed(page, original);
  await selectedAgain(page, "3");
  const b = xfrmOf(await partText(page, SLIDE), "3");
  assert.deepEqual(b, { x: Math.round(s.emu.x), y: Math.round(s.emu.y + 40 * k), cx: Math.round(s.emu.width), cy: Math.round(s.emu.height) });
  const { rules, declared } = await saveAndCheck(ctx, page, F008, "a3-placeholder-move-pptx-008");
  assert.deepEqual(noOps(declared), [`${SLIDE}#p:spPr{xfrm}`]);
  assertHarness(rules);
  await page.close();
});

test("a rotated shape moves but shows no resize handles", async () => {
  const pkg = await openPackage(new Uint8Array(fs.readFileSync(F008)));
  const xml = await pkg.readText(SLIDE);
  const at = xml.indexOf('<a:xfrm><a:off x="6172200"'); // the caption box
  await pkg.editPart(SLIDE, [{ start: at, end: at + "<a:xfrm>".length, insert: '<a:xfrm rot="1800000">' }]);
  const file = path.join(ctx.OUT, "rotated-caption.pptx");
  fs.writeFileSync(file, await pkg.save());
  const page = await newPage(file);
  const original = await partText(page, SLIDE);
  const s = (await shapes(page)).find((x) => x.rotation === 30);
  assert.ok(s, "the rotated shape is reported with rotation 30");
  await selectShape(page, s);
  assert.equal(await page.locator(".ooxml-handle").count(), 0);
  await dragFrame(page, -50, 0);
  await changed(page, original);
  assert.ok((await partText(page, SLIDE)).includes('<a:xfrm rot="1800000">'), "rotation kept");
  const { rules } = await saveAndCheck(ctx, page, file, "a3-rotated-move");
  assertHarness(rules);
  await page.close();
});

test("add a text box: new p:sp with the next id, typed text, IME", async () => {
  const page = await newPage(F007);
  const original = await partText(page, SLIDE);
  const maxId = Math.max(...[...original.matchAll(/<p:cNvPr id="(\d+)"/g)].map((m) => +m[1]));
  await rb(page).click("#textbox");
  await page.waitForSelector(".ooxml-edit-box");
  await page.keyboard.type("New box ");
  const cdp = await page.context().newCDPSession(page);
  await cdp.send("Input.imeSetComposition", { text: "nihao", selectionStart: 5, selectionEnd: 5 });
  await cdp.send("Input.insertText", { text: "你好" });
  await waitPart(page, SLIDE, (t) => t.includes("你好"));
  await page.keyboard.press("Escape");
  await page.waitForFunction(() => !window.__demo.editor.state.editing);
  const xml = await partText(page, SLIDE);
  const added = xml.slice(xml.lastIndexOf("<p:sp>"));
  assert.ok(xml.includes(`<p:cNvPr id="${maxId + 1}" name="TextBox ${maxId}"/>`), added);
  assert.ok(xml.includes('<a:p><a:r><a:rPr lang="en-US"/><a:t>New box 你好</a:t></a:r><a:endParaRPr lang="en-US"/></a:p>'), added);
  const { rules, declared } = await saveAndCheck(ctx, page, F007, "a3-add-textbox-pptx-007");
  assert.match(noOps(declared).join(" "), /^ppt\/slides\/slide1\.xml#p:spTree\{shape:\d+[^ ]*\}$/);
  assertHarness(rules);
  const texts = await page.evaluate(async () => (await window.__demo.pres.collectSlideRuns(0, 960)).map((r) => r.text).join("|"));
  assert.ok(texts.replace(/\|/g, "").includes("New box 你好"), texts); // the viewer splits Latin and CJK into separate runs
  await undoAll(page, original); // undo the typing, then the insertion
  await page.close();
});

test("delete a shape: only that element goes; undo brings it back", async () => {
  const page = await newPage(F008);
  const original = await partText(page, SLIDE);
  const s = (await shapes(page)).find((x) => x.shapeId === "5");
  await selectShape(page, s);
  await page.keyboard.press("Delete");
  await changed(page, original);
  const xml = await partText(page, SLIDE);
  const idx = indexXml(original);
  const cnv = idx.elements.find((e) => e.name === "p:cNvPr" && e.attributes.id === "5");
  const sp = idx.elements[idx.elements[cnv.parent].parent];
  assert.equal(xml, original.slice(0, sp.start) + original.slice(sp.end));
  const { rules, declared } = await saveAndCheck(ctx, page, F008, "a3-delete-pptx-008");
  assert.match(noOps(declared).join(" "), /^ppt\/slides\/slide1\.xml#p:spTree\{shape:\d+[^ ]*\}$/);
  assertHarness(rules);
  await undoAll(page, original);
  await selectedAgain(page, "5"); // undo reselects the restored shape
  await page.close();
});

test("delete is refused for a shape a connector is attached to", async () => {
  const page = await newPage(F007);
  const original = await partText(page, SLIDE);
  const id = /<a:stCxn id="(\d+)"/.exec(original)[1];
  const s = (await shapes(page)).find((x) => x.shapeId === id);
  await selectShape(page, s);
  await page.keyboard.press("Delete");
  await page.waitForFunction(() => /connector/.test(window.__demo.editor.state.notice ?? ""));
  assert.equal(await partText(page, SLIDE), original);
  assert.match(await page.locator("#status").textContent(), /Not deleted: a connector/);
  await page.close();
});

test("every action then undo all: the saved file is byte-identical part by part", async () => {
  const page = await newPage(F008);
  const original = await partText(page, SLIDE);
  const all = await shapes(page);
  await selectShape(page, all.find((x) => x.shapeId === "3"));
  await dragFrame(page, 10, 10);
  await changed(page, original);
  await selectedAgain(page, "3");
  await dragHandle(page, "e", 20, 0);
  await page.waitForFunction(() => window.__demo.editor.state.selected?.shapeId === "3");
  await page.keyboard.press("ArrowLeft");
  await page.waitForTimeout(600);
  await rb(page).click("#textbox");
  await page.waitForSelector(".ooxml-edit-box");
  await page.keyboard.type("temp");
  await page.keyboard.press("Escape");
  await page.waitForFunction(() => window.__demo.editor.state.selected);
  await page.keyboard.press("Escape");
  await selectShape(page, (await shapes(page)).find((x) => x.shapeId === "5"));
  await page.keyboard.press("Delete");
  await waitPart(page, SLIDE, (t) => !t.includes('<p:cNvPr id="5"'));
  await undoAll(page, original);
  const { rules, declared } = await saveAndCheck(ctx, page, F008, "a3-undo-all-pptx-008");
  assert.deepEqual(noOps(declared), []);
  assertHarness(rules);
  await page.close();
});

test("opening another file detaches the previous editor", async () => {
  const page = await newPage(F008);
  await selectShape(page, (await shapes(page)).find((x) => x.shapeId === "5"));
  await page.setInputFiles("#pick", F007);
  await page.waitForFunction(() => window.__demo.pres?.slideCount === 1 && window.__demo.editor && !window.__demo.editor.state.selected);
  await until(async () => (await partText(page, SLIDE)).includes("pptx-007"), { what: "pptx-007 loaded" });
  assert.equal(await page.locator(".ooxml-selection").count(), 0, "old frame removed");
  const t = await titleShape(page);
  await selectShape(page, (await shapes(page)).find((x) => x.shapeId === t.shapeId));
  await page.keyboard.press("ArrowDown");
  await until(async () => (await editorState(page)).editedParts.length === 1, { what: "nudge written" });
  await page.waitForTimeout(800); // a stale editor would re-render its own deck here
  const texts = await page.evaluate(async () => (await window.__demo.pres.collectSlideRuns(0, 960)).map((r) => r.text).join("|"));
  assert.ok(texts.includes("pptx-007") && !texts.includes("pptx-008"), texts.slice(0, 120));
  assert.equal(await page.locator(".ooxml-selection").count(), 1, "one frame only");
  await page.close();
});

privateDecks().forEach((f, i) => {
  const label = `P${i + 1}`;
  const file = path.join(PRIVATE, f);
  const shots = path.join(PRIVATE, "evidence");

  test(`${label}: move, resize, nudge the title`, async () => {
    const page = await newPage(file);
    const original = await partText(page, SLIDE);
    const t = await titleShape(page);
    const s = (await shapes(page)).find((x) => x.shapeId === t.shapeId);
    await selectShape(page, s);
    await dragFrame(page, 30, 16);
    await changed(page, original);
    await selectedAgain(page, s.shapeId);
    let prev = await partText(page, SLIDE);
    if (await page.locator('.ooxml-handle[data-handle="se"]').count()) {
      await dragHandle(page, "se", 24, 12);
      await changed(page, prev);
      await selectedAgain(page, s.shapeId);
      prev = await partText(page, SLIDE);
    }
    await page.keyboard.press("ArrowRight");
    await page.keyboard.press("ArrowRight");
    await changed(page, prev);
    fs.mkdirSync(shots, { recursive: true });
    await page.screenshot({ path: path.join(shots, `${label}-a3-geometry.png`) });
    const { rules, declared } = await saveAndCheck(ctx, page, file, `${label}-a3-geometry`);
    assert.deepEqual(noOps(declared), [`${SLIDE}#p:spPr{xfrm}`]);
    assertHarness(rules);
    await page.close();
  });

  test(`${label}: add a text box and delete a shape`, async () => {
    const page = await newPage(file);
    const original = await partText(page, SLIDE);
    await rb(page).click("#textbox");
    await page.waitForSelector(".ooxml-edit-box");
    await page.keyboard.type("Added box");
    await page.keyboard.press("Escape");
    await page.waitForFunction(() => window.__demo.editor.state.selected);
    await page.keyboard.press("Escape");
    // Delete the first original shape that nothing refers to (not the box just added).
    let deleted = null;
    const added = (await editorState(page)).editedParts.length ? Math.max(...[...(await partText(page, SLIDE)).matchAll(/<p:cNvPr id="(\d+)"/g)].map((m) => +m[1])) : -1;
    for (const s of (await shapes(page)).filter((x) => +x.shapeId !== added && x.w > 4 && x.h > 4)) {
      await selectShape(page, s).catch(() => {});
      if ((await editorState(page)).selected?.shapeId !== s.shapeId) continue;
      const prev = await partText(page, SLIDE);
      await page.keyboard.press("Delete");
      // Either the part changes or the editor posts a refusal notice.
      await until(async () => (await partText(page, SLIDE)) !== prev || (await editorState(page)).notice, { what: "delete or refusal" });
      if ((await partText(page, SLIDE)) !== prev) {
        deleted = s.shapeId;
        break;
      }
      await page.keyboard.press("Escape");
    }
    assert.ok(deleted, "some shape on slide 1 could be deleted");
    assert.ok(!(await partText(page, SLIDE)).includes(`<p:cNvPr id="${deleted}"`));
    assert.notEqual(await partText(page, SLIDE), original);
    await page.screenshot({ path: path.join(shots, `${label}-a3-add-delete.png`) });
    const { rules, declared } = await saveAndCheck(ctx, page, file, `${label}-a3-add-delete`);
    ctx.results[ctx.results.length - 1].deleted = deleted;
    assert.match(noOps(declared).join(" "), /^ppt\/slides\/slide1\.xml#p:spTree\{shape:\d+[^ ]*\}$/);
    assertHarness(rules);
    await page.close();
  });
});
