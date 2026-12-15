// PPTX table cells (a14): keys tc:<r>:<c>, tc:<r>:<c>/txBody and tc:<r>:<c>/p:<n>,
// under a declared a:tbl or, scoped by the frame, under p:spTree. Built from the
// public fixture pptx-003 (a 7 x 4 table in graphicFrame 3).
import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { openPackage, type TextEdit } from "@ooxml-editor/opc-patch";
import { checkRoundtrip, parseEdit } from "../src/check.js";

const FIX = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../../../opc-patch/test/fixtures");
const S1 = "ppt/slides/slide1.xml";
const orig = () => new Uint8Array(fs.readFileSync(path.join(FIX, "pptx-003-table-units.pptx")));

/** Offsets of cell (r, c) of the first table: [start, end) of its a:tc. */
function cellSpan(t: string, r: number, c: number): [number, number] {
  let i = t.indexOf("<a:tbl>");
  for (let k = 0; k <= r; k++) i = t.indexOf("<a:tr ", i + 1);
  const tc = /<a:tc[\s>]/g;
  for (let k = 0; k <= c; k++) {
    tc.lastIndex = i + 1;
    i = tc.exec(t)!.index;
  }
  return [i, t.indexOf("</a:tc>", i) + "</a:tc>".length];
}
/** Replace the first `from` inside cell (r, c). */
function inCell(t: string, r: number, c: number, from: string | RegExp, to: string): TextEdit {
  const [s, e] = cellSpan(t, r, c);
  const cell = t.slice(s, e);
  const m = typeof from === "string" ? (cell.includes(from) ? { index: cell.indexOf(from), 0: from } : null) : from.exec(cell);
  if (!m) throw new Error(`not in cell ${r}:${c}: ${from}`);
  return { start: s + m.index!, end: s + m.index! + m[0].length, insert: to };
}
async function save(bytes: Uint8Array, edits: (t: string) => TextEdit[]): Promise<Uint8Array> {
  const pkg = await openPackage(bytes);
  const t = await pkg.readText(S1);
  await pkg.editPart(S1, edits(t).sort((a, b) => b.start - a.start));
  return pkg.save();
}
async function fails(o: Uint8Array, s: Uint8Array, decl: string): Promise<string[]> {
  const rows = await checkRoundtrip(o, s, { edits: [parseEdit(decl)], reopen: false });
  return rows.filter((r) => r.status === "FAIL").map((r) => `${r.id}: ${r.detail.slice(0, 300)}`);
}
const typed = (t: string) => inCell(t, 1, 0, /<a:t>([^<]*)<\/a:t>/, "<a:t>Inch typed</a:t>");
const D = `${S1}#a:tbl{tc:1:0/txBody,tc:1:0/p:0}`;

test("a typed cell, declared under a:tbl or p:spTree, passes", async () => {
  const o = orig();
  const s = await save(o, (t) => [typed(t)]);
  assert.deepEqual(await fails(o, s, D), []);
  assert.deepEqual(await fails(o, s, `${S1}#p:spTree{shape:3/tc:1:0/txBody,shape:3/tc:1:0/p:0}`), []);
});

const bad: [string, (t: string) => TextEdit[], string?][] = [
  ["another cell's text changed, undeclared", (t) => [typed(t), inCell(t, 1, 1, /<a:t>([^<]*)<\/a:t>/, "<a:t>9</a:t>")]],
  ["the declared cell's a:tcPr changed", (t) => [typed(t), inCell(t, 1, 0, /marR="\d+"/, 'marR="0"')]],
  ["a row height changed", (t) => [typed(t), (() => { const [s] = cellSpan(t, 1, 0); const i = t.lastIndexOf("<a:tr ", s); const m = /^<a:tr h="\d+"/.exec(t.slice(i))!; return { start: i, end: i + m[0].length, insert: '<a:tr h="999999"' }; })()]],
  ["the typed run's rPr is not copied", (t) => [inCell(t, 1, 0, /<a:r><a:rPr [^>]*?(\/>|>[\s\S]*?<\/a:rPr>)<a:t>[^<]*<\/a:t>/, '<a:r><a:rPr lang="en-US" sz="4400"/><a:t>Inch typed</a:t>')]],
  ["a new paragraph without p:+1", (t) => [typed(t), inCell(t, 1, 0, "</a:txBody>", "<a:p><a:r><a:t>more</a:t></a:r></a:p></a:txBody>")]],
  ["the cell's bodyPr changed", (t) => [typed(t), inCell(t, 1, 0, "<a:bodyPr/>", '<a:bodyPr vert="vert"/>')]],
  ["the text went into the next cell, declared as the first", (t) => [inCell(t, 1, 1, /<a:t>([^<]*)<\/a:t>/, "<a:t>moved</a:t>")]],
];
for (const [name, edits, decl] of bad)
  test(`table cell bad save: ${name}: FAILs`, async () => {
    const o = orig();
    const f = await fails(o, await save(o, edits), decl ?? D);
    assert.ok(f.length > 0, "every rule passed");
  });

test("table cell bad save: text typed into a cell hidden by a merge FAILs even when declared", async () => {
  // Make cells 1:0 and 1:1 one merged cell (gridSpan 2 + hMerge), then type into the hidden 1:1.
  const merged = await save(orig(), (t) => [inCell(t, 1, 0, /^<a:tc>/, '<a:tc gridSpan="2">'), inCell(t, 1, 1, /^<a:tc>/, '<a:tc hMerge="1">')]);
  const s = await save(merged, (t) => [inCell(t, 1, 1, /<a:t>([^<]*)<\/a:t>/, "<a:t>hidden</a:t>")]);
  const f = await fails(merged, s, `${S1}#a:tbl{tc:1:1/txBody,tc:1:1/p:0}`);
  assert.ok(f.some((x) => /hidden by a merge/.test(x)), f.join("\n"));
});

// Found by the sweep on pptx-021: Delete next to a line break removes the a:br. That is a
// text edit, as is Shift+Enter adding one; a line break moved (same count) still FAILs (review 5, P4).
test("a line break deleted or added in a declared cell passes", async () => {
  const o = new Uint8Array(fs.readFileSync(path.join(FIX, "pptx-020-table-row-growth.pptx")));
  const BR = /<a:br><a:rPr [^>]*>[\s\S]*?<\/a:rPr><\/a:br>/;
  const decl = `${S1}#a:tbl{tc:1:1/txBody,tc:1:1/p:0}`;
  const del = await save(o, (t) => [inCell(t, 1, 1, BR, "")]);
  assert.deepEqual(await fails(o, del, decl), []);
  const add = await save(o, (t) => {
    const [s, e] = cellSpan(t, 1, 1);
    const br = BR.exec(t.slice(s, e))![0];
    return [inCell(t, 1, 1, "<a:t>This cell holds four lines</a:t></a:r>", `<a:t>This cell holds</a:t></a:r>${br}<a:r><a:rPr lang="en-GB" sz="2000"><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/></a:rPr><a:t> four lines</a:t></a:r>`)];
  });
  assert.deepEqual(await fails(o, add, decl), []);
});
