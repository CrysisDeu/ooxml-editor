import { test } from "node:test";
import assert from "node:assert/strict";
import { indexXml } from "@ooxml-editor/opc-patch";
import { applyBody, parseBody, plainText, replaceText } from "../src/txbody.js";
import { cellAt, cellBox, hitCell, originOf, rowEdges, slideTables, stepCell } from "../src/table.js";

const tc = (text: string, attrs = "") => `<a:tc${attrs}><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>${text}</a:t></a:r></a:p></a:txBody><a:tcPr marL="0"/></a:tc>`;
// 2 x 3 grid: B1:C1 merged (gridSpan 2 + hMerge), A2 has no text body.
const SLIDE = `<p:sld xmlns:a="a" xmlns:p="p"><p:cSld><p:spTree><p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="7" name="T"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="1000" y="2000"/><a:ext cx="600" cy="200"/></p:xfrm><a:graphic><a:graphicData uri="t"><a:tbl><a:tblPr/><a:tblGrid><a:gridCol w="100"/><a:gridCol w="200"/><a:gridCol w="300"/></a:tblGrid><a:tr h="100">${tc("A1")}${tc("B1", ' gridSpan="2"')}${tc("", ' hMerge="1"')}</a:tr><a:tr h="100"><a:tc><a:tcPr/></a:tc>${tc("B2")}${tc("C2")}</a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame></p:spTree></p:cSld></p:sld>`;

test("a table is read from its graphicFrame: grid, rows, merges", () => {
  const [t] = slideTables(indexXml(SLIDE));
  assert.ok(t);
  assert.equal(t.id, "7");
  assert.deepEqual([t.x, t.y, t.cx, t.cy], [1000, 2000, 600, 200]);
  assert.deepEqual(t.cols, [100, 200, 300]);
  assert.equal(t.rows.length, 2);
  assert.equal(originOf(t, { r: 0, c: 2 })?.c, 1, "a merged-away cell resolves to the cell that spans it");
  const rows = rowEdges(t, new Map([[1, { top: 2100, height: 250 }]]));
  assert.deepEqual(rows, [{ top: 2000, bottom: 2100 }, { top: 2100, bottom: 2350 }], "a row grows to its drawn height");
  assert.deepEqual(hitCell(t, rows, { x: 1450, y: 2050 }), { r: 0, c: 2 });
  assert.equal(hitCell(t, rows, { x: 900, y: 2050 }), null);
  assert.deepEqual(cellBox(t, rows, originOf(t, { r: 0, c: 2 })!), { x: 1100, y: 2000, cx: 500, cy: 100 });
});

test("Tab order skips merged-away cells and stops at both ends", () => {
  const [t] = slideTables(indexXml(SLIDE));
  const order: string[] = [];
  for (let c = cellAt(t!, { r: 0, c: 0 }); c; c = stepCell(t!, c, 1)) order.push(`${c.r}:${c.c}`);
  assert.deepEqual(order, ["0:0", "0:1", "1:0", "1:1", "1:2"]);
  assert.equal(stepCell(t!, { r: 0, c: 0 }, -1), null);
  assert.equal(stepCell(t!, { r: 1, c: 2 }, 1), null);
});

test("a cell's text body is edited in place; nothing outside it changes", () => {
  const idx = indexXml(SLIDE);
  const [t] = slideTables(idx);
  const body = parseBody(idx, cellAt(t!, { r: 1, c: 1 })!.el);
  assert.equal(plainText(body), "B2");
  replaceText(body, { p: 0, o: 2 }, { p: 0, o: 2 }, "x");
  const out = applyBody(SLIDE, body);
  assert.equal(out, SLIDE.replace("<a:t>B2</a:t>", "<a:t>B2x</a:t>"));
});

test("a cell with no a:txBody gets one before its a:tcPr", () => {
  const idx = indexXml(SLIDE);
  const [t] = slideTables(idx);
  const body = parseBody(idx, cellAt(t!, { r: 1, c: 0 })!.el);
  replaceText(body, { p: 0, o: 0 }, { p: 0, o: 0 }, "new");
  const out = applyBody(SLIDE, body);
  assert.ok(out.includes("<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>new</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>"), out);
  indexXml(out);
});
