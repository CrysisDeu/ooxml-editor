// PPTX table cell text (a14): click into a cell of a graphicFrame a:tbl, type,
// IME (CDP), select-all retype, a paragraph join inside one cell, Tab /
// Shift+Tab between cells, undo / redo. Every save is checked L1-L12 with the
// editor's own declaration. Public fixtures pptx-003 and pptx-020 only.
//
//   npm run build && node --test apps/demo/e2e/table.e2e.mjs
//
// Env: as demo.e2e.mjs (OOXML_CHROMIUM, OOXML_E2E_OUT).
import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import { FIX, useE2E, openDeck as open, editorState, partText, assertHarness, saveAndCheck, waitPart, canvasBox } from "./helpers.mjs";
// The input log rides with the declaration (input-recorder; roundtrip-harness input-ops.ts): keys are compared without it.
const noOps = (d) => d.filter((x) => !/^\[(ops|input)\]#/.test(x));

const ctx = useE2E("a14-table");
const openDeck = (page, file, mode) => open(ctx, page, file, mode);
const S1 = "ppt/slides/slide1.xml";
const T003 = path.join(FIX, "pptx-003-table-units.pptx");
const T020 = path.join(FIX, "pptx-020-table-row-growth.pptx");

/** Canvas px of the first text run of table cell (r, c) on slide 0. */
async function cellRun(page, r, c) {
  const run = await page.evaluate(async ([r, c]) => {
    const runs = await window.__demo.pres.collectSlideRuns(0, 960);
    const x = runs.find((u) => u.tableCell?.row === r && u.tableCell.column === c && u.text.trim());
    return x && { x: x.shapeX + x.inShapeX, y: x.shapeY + x.inShapeY, w: x.w, h: x.h, text: x.text, frame: x.shapeId };
  }, [r, c]);
  assert.ok(run, `a text run in cell ${r}:${c}`);
  return run;
}

/** Click into cell (r, c) at the end of its first run and wait for the edit box. */
async function editCell(page, r, c, { dbl = false } = {}) {
  const run = await cellRun(page, r, c);
  const box = await canvasBox(page);
  const x = box.x + run.x + run.w - 1, y = box.y + run.y + run.h / 2;
  if (dbl) await page.mouse.dblclick(x, y);
  else await page.mouse.click(x, y);
  await page.waitForFunction(([r, c]) => window.__demo.editor.state.editing?.cell?.r === r && window.__demo.editor.state.editing.cell.c === c, [r, c]);
  await page.waitForSelector(".ooxml-edit-box");
  return run;
}
const closeBox = async (page) => {
  await page.keyboard.press("Escape");
  await page.waitForFunction(() => !window.__demo.editor.state.editing);
};
/** The XML of cell (r, c), and its run texts joined by "|". */
function cellXml(xml, r, c) {
  const tbl = xml.slice(xml.indexOf("<a:tbl>"));
  const tr = tbl.split(/<a:tr\b/).slice(1)[r] ?? "";
  return tr.split(/<a:tc\b/).slice(1)[c] ?? "";
}
const cellText = (xml, r, c) => [...cellXml(xml, r, c).matchAll(/<a:t>([^<]*)<\/a:t>/g)].map((m) => m[1]).join("|");

test("click a cell, type, IME, save: only that cell's text changes", async () => {
  const page = await ctx.browser.newPage({ viewport: { width: 1100, height: 760 } });
  await openDeck(page, T003);
  const orig = await partText(page, S1);
  const run = await editCell(page, 1, 0);
  const label = await page.locator(".ooxml-edit-box").getAttribute("aria-label");
  assert.equal(label, "Table cell, row 2, column 1");
  await page.keyboard.press("End");
  await page.keyboard.type(" ok");
  const cdp = await page.context().newCDPSession(page);
  await cdp.send("Input.imeSetComposition", { text: "biao", selectionStart: 4, selectionEnd: 4 });
  assert.equal(cellText(await partText(page, S1), 1, 0), `${run.text} ok`, "nothing committed while composing");
  await cdp.send("Input.insertText", { text: "表" });
  await waitPart(page, S1, (x) => cellText(x, 1, 0) === `${run.text} ok表`, "IME text in the cell");
  assert.equal((await editorState(page)).editing.shapeId, run.frame);
  await closeBox(page);
  const xml = await partText(page, S1);
  assert.equal(xml.replace(`<a:t>${run.text} ok表</a:t>`, `<a:t>${run.text}</a:t>`), orig, "only the cell's text changed");
  const { rules, declared } = await saveAndCheck(ctx, page, T003, "a14-cell-type-ime-003");
  assert.deepEqual(noOps(declared), [`${S1}#a:tbl{tc:1:0/txBody,tc:1:0/p:0}`]);
  assertHarness(rules);
  await page.close();
});

test("Tab and Shift+Tab move between cells with the text selected; Tab in the last cell does nothing", async () => {
  const page = await ctx.browser.newPage({ viewport: { width: 1100, height: 760 } });
  await openDeck(page, T003);
  const orig = await partText(page, S1);
  await editCell(page, 1, 3);
  await page.keyboard.press("Tab");
  await page.waitForFunction(() => window.__demo.editor.state.editing?.cell?.r === 2 && window.__demo.editor.state.editing.cell.c === 0);
  const sel = await page.evaluate(() => document.getSelection()?.toString());
  assert.equal(sel, cellText(orig, 2, 0), "the next cell's text is selected");
  await page.keyboard.type("Pica");
  await page.keyboard.press("Shift+Tab");
  await page.waitForFunction(() => window.__demo.editor.state.editing?.cell?.r === 1 && window.__demo.editor.state.editing.cell.c === 3);
  // Typed at once after Tab, before the next box is open: the text still goes there.
  await page.keyboard.press("Shift+Tab");
  await page.keyboard.type("x");
  await page.waitForFunction(() => window.__demo.editor.state.editing?.cell?.c === 2);
  // Last cell: Tab does nothing, the box stays.
  const rows = (orig.match(/<a:tr\b/g) ?? []).length;
  await closeBox(page);
  await editCell(page, rows - 1, 3);
  await page.keyboard.press("Tab");
  await page.waitForTimeout(300); // a cell change, if any, would have started by now
  const st = await editorState(page);
  assert.deepEqual(st.editing.cell, { r: rows - 1, c: 3 });
  assert.equal(await page.locator(".ooxml-edit-box").count(), 1);
  await closeBox(page);
  const xml = await partText(page, S1);
  assert.equal(cellText(xml, 2, 0), "Pica");
  assert.equal(cellText(xml, 1, 2), "x");
  const { rules, declared } = await saveAndCheck(ctx, page, T003, "a14-cell-tab-003");
  assert.deepEqual(noOps(declared), [`${S1}#a:tbl{tc:2:0/txBody,tc:2:0/p:0,tc:1:2/txBody,tc:1:2/p:0}`]);
  assertHarness(rules);
  await page.close();
});

test("select-all retype keeps the run format; undo restores the bytes and the declaration; redo brings them back", async () => {
  const page = await ctx.browser.newPage({ viewport: { width: 1100, height: 760 } });
  await openDeck(page, T003);
  const orig = await partText(page, S1);
  await editCell(page, 0, 1, { dbl: true });
  await page.keyboard.press("Control+a");
  await page.keyboard.type("Size");
  await waitPart(page, S1, (x) => cellText(x, 0, 1) === "Size");
  const typed = await partText(page, S1);
  assert.ok(typed.includes('<a:rPr lang="en-GB" sz="1000" b="1"><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/></a:rPr><a:t>Size</a:t>'), "the run keeps its rPr");
  await page.keyboard.press("Control+z");
  await waitPart(page, S1, (x) => x === orig, "undo back to the original bytes");
  assert.deepEqual(await page.evaluate(() => window.__demo.editor.declaredEdits().filter((d) => !d.startsWith("[input]#"))), []);
  await page.keyboard.press("Control+Shift+z");
  await waitPart(page, S1, (x) => x === typed, "redo");
  await closeBox(page);
  const { rules, declared } = await saveAndCheck(ctx, page, T003, "a14-cell-retype-undo-redo-003");
  assert.deepEqual(noOps(declared), [`${S1}#a:tbl{tc:0:1/txBody,tc:0:1/p:0}`]);
  assertHarness(rules);
  await page.close();
});

test("Enter in a cell and a delete across that paragraph end stay inside the cell", async () => {
  const page = await ctx.browser.newPage({ viewport: { width: 1100, height: 760 } });
  await openDeck(page, T020);
  const orig = await partText(page, S1);
  await editCell(page, 3, 1);
  await page.keyboard.press("End");
  await page.keyboard.press("Enter");
  await page.keyboard.type("two");
  await waitPart(page, S1, (x) => (x.match(/<a:p>/g) ?? []).length > (orig.match(/<a:p>/g) ?? []).length);
  await closeBox(page);
  const mid = await saveAndCheck(ctx, page, T020, "a14-cell-enter-020");
  assert.deepEqual(noOps(mid.declared), [`${S1}#a:tbl{tc:3:1/txBody,tc:3:1/p:0,tc:3:1/p:+1}`]);
  assertHarness(mid.rules);
  // Select from inside the first paragraph to inside the second, Delete: one paragraph again.
  await editCell(page, 3, 1);
  await page.evaluate(() => {
    const box = document.querySelector(".ooxml-edit-box");
    const [p0, p1] = box.querySelectorAll("[data-p]");
    const t0 = p0.querySelector("span").firstChild, t1 = p1.querySelector("span").firstChild;
    document.getSelection().setBaseAndExtent(t0, 2, t1, 1);
  });
  await page.keyboard.press("Delete");
  await waitPart(page, S1, (x) => cellText(x, 3, 1).replace(/\|/g, "") === "Onwo", "the two paragraphs joined");
  assert.equal((cellXml(await partText(page, S1), 3, 1).match(/<a:p>/g) ?? []).length, 1);
  await closeBox(page);
  const { rules, declared } = await saveAndCheck(ctx, page, T020, "a14-cell-join-020");
  assert.deepEqual(noOps(declared), [`${S1}#a:tbl{tc:3:1/txBody,tc:3:1/p:0}`]);
  assertHarness(rules);
  await page.close();
});

test("text that makes a row grow: the rows below move, the save passes", async () => {
  const page = await ctx.browser.newPage({ viewport: { width: 1100, height: 760 } });
  await openDeck(page, T020);
  await editCell(page, 3, 1);
  await page.keyboard.press("End");
  await page.keyboard.type(" and now it is long enough to wrap onto a second line in the cell");
  await closeBox(page);
  const { rules } = await saveAndCheck(ctx, page, T020, "a14-cell-row-grows-020");
  assertHarness(rules);
  await page.close();
});

test("a table cell and a text shape on one slide declare under p:spTree", async () => {
  const page = await ctx.browser.newPage({ viewport: { width: 1100, height: 760 } });
  await openDeck(page, T003);
  await editCell(page, 1, 0);
  await page.keyboard.press("End");
  await page.keyboard.type("1");
  await closeBox(page);
  // The header text box (shape 2): select, then edit.
  const r = await page.evaluate(async () => (await window.__demo.pres.collectSlideRuns(0, 960)).find((u) => u.shapeId === "2"));
  const box = await canvasBox(page);
  const x = box.x + r.shapeX + r.inShapeX + 3, y = box.y + r.shapeY + r.inShapeY + r.h / 2;
  await page.mouse.click(x, y);
  await page.waitForSelector(".ooxml-selection");
  await page.mouse.click(x, y);
  await page.waitForSelector(".ooxml-edit-box");
  await page.keyboard.type("Z");
  await closeBox(page);
  const { rules, declared } = await saveAndCheck(ctx, page, T003, "a14-cell-and-shape-003");
  assert.equal(noOps(declared).length, 1);
  assert.match(declared[0], /#p:spTree\{.*shape:3\/tc:1:0\/txBody,shape:3\/tc:1:0\/p:0.*\}/);
  assert.match(declared[0], /shape:2\/txBody/);
  assertHarness(rules);
  await page.close();
});

test("view-only: a click on a table opens nothing", async () => {
  const page = await ctx.browser.newPage();
  const urls = [];
  page.on("request", (r) => urls.push(new URL(r.url()).pathname));
  await openDeck(page, T003, "view");
  const box = await canvasBox(page);
  const run = await page.evaluate(async () => (await window.__demo.pres.collectSlideRuns(0, 960)).find((u) => u.tableCell));
  await page.mouse.click(box.x + run.shapeX + run.inShapeX + 2, box.y + run.shapeY + run.inShapeY + 2);
  await page.waitForTimeout(300); // a click handler, if any were loaded, would have run
  assert.equal(await page.locator(".ooxml-edit-box, .ooxml-selection").count(), 0);
  assert.ok(!urls.some((u) => u.includes("editor") || u.startsWith("/chunks/")), urls.join(" "));
  fs.writeFileSync(path.join(ctx.OUT, "a14-view-only-requests.json"), JSON.stringify(urls, null, 1));
  await page.close();
});
