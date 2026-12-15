import { test } from "node:test";
import assert from "node:assert/strict";
import { openPackage } from "@ooxml-editor/opc-patch";
import { checkRoundtrip, formatEdit } from "@ooxml-editor/roundtrip-harness/dist/src/check.js";
import { XlsxEditSession } from "../src/session.js";
import { InProcessEngine, CORPUS, read, exists } from "./helpers.js";

const xml = async (bytes: Uint8Array, part: string) => (await openPackage(bytes)).readText(part);
const REVIEW = process.env.OOXML_REVIEW ?? new URL("../../../../../ooxml-review-main/evidence/xlsx", import.meta.url).pathname;
const F012 = `${CORPUS}/xlsx-012-formulas-names.xlsx`;

async function rules(before: Uint8Array, after: Uint8Array, r: { editSet: { part: string; element: string }[]; addedParts?: string[]; removedParts?: string[] }) {
  return checkRoundtrip(before, after, { edits: r.editSet, added: r.addedParts ?? [], removed: r.removedParts ?? [], reopen: false });
}

test("declarations are narrow: cells by key, sst append-only, calcPr", { skip: !exists(F012) }, async () => {
  const orig = read(F012);
  const s = await XlsxEditSession.open(orig, new InProcessEngine());
  const r = await s.edit("xlsx-012", "C7", "1000");
  assert.deepEqual(r.editSet.map(formatEdit), ["xl/workbook.xml#workbook{calcPr}", "xl/worksheets/sheet1.xml#sheetData{cell:C7,cell:G11,cell:G9}"]);
  const r2 = await s.edit("xlsx-012", "J20", "new text");
  assert.deepEqual(r2.editSet.map(formatEdit), ["xl/sharedStrings.xml#sst+", "xl/worksheets/sheet1.xml#sheetData{cell:J20,rowTag:20}"]);
  for (const [a, b, x] of [[orig, r.bytes, r], [r.bytes, r2.bytes, r2]] as const) {
    const rows = await rules(a, b, x);
    assert.equal(rows.find((y) => y.id.startsWith("L11"))?.status, "PASS", JSON.stringify(rows, null, 1));
  }
});

test("L11 still catches an unintended change: a cell outside the declared keys", { skip: !exists(F012) }, async () => {
  const orig = read(F012);
  const s = await XlsxEditSession.open(orig, new InProcessEngine());
  const r = await s.edit("xlsx-012", "C7", "1000");
  const pkg = await openPackage(r.bytes);
  const t = await pkg.readText("xl/worksheets/sheet1.xml");
  const at = t.indexOf("<v>1189</v>");
  await pkg.editPart("xl/worksheets/sheet1.xml", [{ start: at, end: at + "<v>1189</v>".length, insert: "<v>1190</v>" }]);
  const bad = await pkg.save();
  const rows = await rules(orig, bad, r);
  assert.equal(rows.find((y) => y.id.startsWith("L11"))?.status, "FAIL");
});

test("review finding 4: deleting a sheet a name refers to writes #REF!, not a trusted #NAME?", { skip: !exists(`${REVIEW}/B-input.xlsx`) }, async () => {
  const orig = read(`${REVIEW}/B-input.xlsx`);
  const s = await XlsxEditSession.open(orig, new InProcessEngine());
  const r1 = await s.edit("xlsx-014", "A20", "=SUM(OnTab)");
  const r = await s.sheetAction({ kind: "delete", sheet: "Tab colour" });
  const t = await xml(r.bytes, "xl/worksheets/sheet1.xml");
  assert.match(t, /<c r="A20" t="e"><f>SUM\(OnTab\)<\/f><v>#REF!<\/v><\/c>/);
  assert.doesNotMatch(t, /#NAME\?/);
  assert.match(await xml(r.bytes, "xl/workbook.xml"), /<definedName name="OnTab">#REF!\$A\$1:\$B\$2<\/definedName>/);
  const rows = await rules(r1.bytes, r.bytes, r);
  assert.deepEqual(rows.filter((y) => y.status === "FAIL"), [], JSON.stringify(rows, null, 1));
});

test("review finding 5: a merge that shrinks to one cell is removed", { skip: !exists(`${CORPUS}/xlsx-003-merged-cells-widths.xlsx`) }, async () => {
  const orig = read(`${CORPUS}/xlsx-003-merged-cells-widths.xlsx`);
  const s = await XlsxEditSession.open(orig, new InProcessEngine());
  const r = await s.structural({ axis: "col", sheet: "xlsx-003", at: 2, count: 1, delete: true });
  const t = await xml(r.bytes, "xl/worksheets/sheet1.xml");
  assert.doesNotMatch(t, /ref="B10:B10"/);
  assert.match(t, /<mergeCells count="3">/);
  assert.match(t, /<mergeCell ref="B11:C11"\/>/);
});

test("column and style saves declare the H1-H3 keys; an undeclared change still fails L11", { skip: !exists(F012) }, async () => {
  const { knownGap } = await import("./gaps.js");
  const orig = read(F012);
  const s = await XlsxEditSession.open(orig, new InProcessEngine());
  const col = await s.structural({ axis: "col", sheet: "xlsx-012", at: 2, count: 1, delete: false });
  const rows = await rules(orig, col.bytes, col);
  assert.deepEqual(rows.filter((y) => y.status === "FAIL"), [], JSON.stringify(rows, null, 1));
  const bold = await s.setStyle("xlsx-012", { top: 7, left: 3, bottom: 7, right: 3 }, { bold: true });
  const rows2 = await rules(col.bytes, bold.bytes, bold);
  assert.deepEqual(rows2.filter((y) => y.status === "FAIL"), [], JSON.stringify(rows2, null, 1));
  // The same column save with pageMargins changed too is NOT a known gap.
  const pkg = await openPackage(col.bytes);
  const t = await pkg.readText("xl/worksheets/sheet1.xml");
  const i = t.indexOf("<pageMargins");
  if (i >= 0) {
    await pkg.editPart("xl/worksheets/sheet1.xml", [{ start: i, end: i + "<pageMargins".length, insert: '<pageMargins footer="9"' }]);
  } else {
    const j = t.indexOf("</worksheet>");
    await pkg.editPart("xl/worksheets/sheet1.xml", [{ start: j, end: j, insert: '<pageMargins left="1" right="1" top="1" bottom="1" header="0" footer="0"/>' }]);
  }
  const bad = await pkg.save();
  const rows3 = await rules(orig, bad, col);
  assert.equal(rows3.find((y) => y.id.startsWith("L11"))?.status, "FAIL");
  assert.equal(await knownGap(orig, bad, rows3), null);
});

test("review 3, finding 10: row/column keys come from the plan; a stray edit stays undeclared", { skip: !exists(F012) }, async () => {
  const { planStructural } = await import("../src/structural.js");
  const { readWorkbook } = await import("../src/workbook.js");
  const pkg = await openPackage(read(F012));
  const wb = await readWorkbook(pkg);
  const plan = await planStructural(pkg, wb, { axis: "row", sheet: "xlsx-012", at: 8, count: 1, delete: false });
  const sh = wb.sheets.find((s) => s.name === "xlsx-012")!;
  const p = plan.parts.get(sh.part)!;
  // Every cell at or below row 8 moves one row down: its old and new key, and both row tags.
  for (const c of sh.cells.values()) {
    const m = /^([A-Z]+)(\d+)$/.exec(c.ref)!;
    const row = Number(m[2]);
    if (row >= 8) {
      assert.ok(p.keys!.includes(`cell:${c.ref}`), c.ref);
      assert.ok(p.keys!.includes(`cell:${m[1]}${row + 1}`), `${c.ref} -> ${m[1]}${row + 1}`);
    } else assert.ok(!p.keys!.includes(`cell:${c.ref}`), `${c.ref} does not move`);
  }
  // A stray edit (a patch bug writing B3) adds no key: the plan's keys are not read back from the edit list.
  const before = new Set(p.keys);
  const t = await pkg.readText(sh.part);
  const i = t.indexOf('<c r="B3"');
  p.edits.push({ start: i, end: i, insert: "" });
  assert.deepEqual(new Set(p.keys), before);
  assert.ok(!before.has("cell:B3"));
});
