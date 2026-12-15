import { test } from "node:test";
import assert from "node:assert/strict";
import { openPackage } from "@ooxml-editor/opc-patch";
import { checkRoundtrip } from "@ooxml-editor/roundtrip-harness/dist/src/check.js";
import { XlsxEditSession, RefusedEdit } from "../src/session.js";
import { readWorkbook, cachedValue, type CellValue } from "../src/workbook.js";
import { retargetSheet, sheetPrefix } from "../src/refs.js";
import { badSheetName } from "../src/sheets.js";
import { InProcessEngine, CORPUS, POI, read, exists } from "./helpers.js";

async function valueAt(bytes: Uint8Array, sheet: string, ref: string): Promise<CellValue> {
  const wb = await readWorkbook(await openPackage(bytes));
  const c = wb.sheets.find((s) => s.name === sheet)!.cells.get(ref);
  return c ? cachedValue(c, wb.sst) : { type: "empty", value: null };
}
const xml = async (bytes: Uint8Array, part: string) => (await openPackage(bytes)).readText(part);
/** Harness L1-L7. For add/delete, L1 must report exactly the declared added/removed entries. */
async function lossless(before: Uint8Array, after: Uint8Array, r: { editSet: { part: string; element: string }[]; addedParts?: string[]; removedParts?: string[] }) {
  // Added and removed sheet parts are declared, so L1 must pass (and fails on anything undeclared).
  const rows = await checkRoundtrip(before, after, { edits: r.editSet, added: r.addedParts ?? [], removed: r.removedParts ?? [], reopen: false });
  assert.deepEqual(rows.filter((x) => x.status === "FAIL"), [], JSON.stringify(rows, null, 1));
}

test("retargetSheet and sheet names", () => {
  assert.equal(retargetSheet("Sheet1!A1+'Sheet1'!B2+A3+Other!A1", "Sheet1", "Data 2026"), "'Data 2026'!A1+'Data 2026'!B2+A3+Other!A1");
  assert.equal(retargetSheet("SUM(Sheet1!A1:B2)", "sheet1", null), "SUM(#REF!A1:B2)");
  assert.equal(sheetPrefix("Q1"), "'Q1'!", "a name that looks like a cell is quoted");
  assert.equal(sheetPrefix("It's"), "'It''s'!");
  assert.equal(sheetPrefix("Data"), "Data!");
  assert.match(badSheetName("a/b", []) ?? "", /cannot contain/);
  assert.match(badSheetName("Sheet1", ["sheet1"]) ?? "", /already/);
  assert.equal(badSheetName("Sheet1", ["sheet1"], "SHEET1"), null);
});

const FS = `${POI}/ForShifting.xlsx`;

test("POI ForShifting: rename Sheet1 updates formulas, names and app.xml", { skip: !exists(FS) }, async () => {
  const orig = read(FS);
  const s = await XlsxEditSession.open(orig, new InProcessEngine());
  const r = await s.sheetAction({ kind: "rename", sheet: "Sheet1", to: "Data 2026" });
  const w = await xml(r.bytes, "xl/workbook.xml");
  assert.match(w, /<sheet name="Data 2026" sheetId="1" r:id="rId1"\/>/);
  assert.match(w, /<definedName name="NR_1_2">'Data 2026'!\$I\$1:\$I\$2<\/definedName>/);
  assert.match(await xml(r.bytes, "xl/worksheets/sheet2.xml"), /<f ca="1">300\+'Data 2026'!B2<\/f>/);
  assert.match(await xml(r.bytes, "docProps/app.xml"), /<vt:lpstr>Data 2026<\/vt:lpstr><vt:lpstr>Sheet2<\/vt:lpstr>/);
  assert.deepEqual(r.recalculated, []);
  await lossless(orig, r.bytes, r);
  // The engine knows the new name.
  const r2 = await s.edit("Data 2026", "B2", "5");
  assert.deepEqual(await valueAt(r2.bytes, "Sheet2", "A2"), { type: "number", value: 305 });
  await lossless(r.bytes, r2.bytes, r2);
  assert.equal(await s.undo(), r.bytes);
  assert.equal(await s.undo(), orig);
});

test("POI ForShifting: move Sheet3 first reorders <sheets> and app.xml, renumbers nothing else", { skip: !exists(FS) }, async () => {
  const orig = read(FS);
  const s = await XlsxEditSession.open(orig, new InProcessEngine());
  const r = await s.sheetAction({ kind: "move", sheet: "Sheet3", to: 0 });
  assert.match(await xml(r.bytes, "xl/workbook.xml"), /<sheets><sheet name="Sheet3" sheetId="3" r:id="rId3"\/><sheet name="Sheet1"/);
  assert.match(await xml(r.bytes, "docProps/app.xml"), /<vt:lpstr>Sheet3<\/vt:lpstr><vt:lpstr>Sheet1<\/vt:lpstr><vt:lpstr>Sheet2<\/vt:lpstr><vt:lpstr>NR_1_2/);
  assert.deepEqual(r.sheetOrder, ["Sheet3", "Sheet1", "Sheet2"]);
  await lossless(orig, r.bytes, r);
  const r2 = await s.edit("Sheet1", "B2", "7");
  assert.deepEqual(await valueAt(r2.bytes, "Sheet2", "A2"), { type: "number", value: 307 });
});

test("POI ForShifting: add a sheet (new part, rel, content type, app.xml), then use it", { skip: !exists(FS) }, async () => {
  const orig = read(FS);
  const s = await XlsxEditSession.open(orig, new InProcessEngine());
  const r = await s.sheetAction({ kind: "add" });
  assert.deepEqual(r.addedParts, ["xl/worksheets/sheet4.xml"]);
  assert.match(await xml(r.bytes, "xl/workbook.xml"), /<sheet name="Sheet4" sheetId="4" r:id="rId\d+"\/><\/sheets>/);
  assert.match(await xml(r.bytes, "[Content_Types].xml"), /<Override PartName="\/xl\/worksheets\/sheet4.xml" ContentType="application\/vnd.openxmlformats-officedocument.spreadsheetml.worksheet\+xml"\/><\/Types>$/);
  assert.match(await xml(r.bytes, "xl/_rels/workbook.xml.rels"), /Target="worksheets\/sheet4.xml"\/><\/Relationships>$/);
  assert.match(await xml(r.bytes, "docProps/app.xml"), /<vt:i4>4<\/vt:i4>[\s\S]*size="8"[\s\S]*<vt:lpstr>Sheet4<\/vt:lpstr><vt:lpstr>NR_1_2/);
  await lossless(orig, r.bytes, r);
  const r2 = await s.edit("Sheet4", "A1", "=Sheet1!B2*2");
  assert.match(await xml(r2.bytes, "xl/worksheets/sheet4.xml"), /<row r="1"><c r="A1"><f>Sheet1!B2\*2<\/f><v>\d+<\/v><\/c><\/row>/);
  await lossless(r.bytes, r2.bytes, r2);
  assert.equal(await s.undo(), r.bytes);
  assert.equal(await s.undo(), orig);
});

test("POI ForShifting: delete Sheet1 turns references into #REF! and cleans every list", { skip: !exists(FS) }, async () => {
  const orig = read(FS);
  const s = await XlsxEditSession.open(orig, new InProcessEngine());
  const r = await s.sheetAction({ kind: "delete", sheet: "Sheet1" });
  assert.deepEqual(r.removedParts, ["xl/worksheets/sheet1.xml"]);
  const w = await xml(r.bytes, "xl/workbook.xml");
  assert.doesNotMatch(w, /name="Sheet1"/);
  assert.match(w, /<definedName name="NR_1_2">#REF!\$I\$1:\$I\$2<\/definedName>/);
  assert.match(await xml(r.bytes, "xl/worksheets/sheet2.xml"), /<c r="A2" t="e"><f ca="1">300\+#REF!B2<\/f><v>#REF!<\/v>/);
  assert.doesNotMatch(await xml(r.bytes, "xl/_rels/workbook.xml.rels"), /sheet1.xml/);
  assert.doesNotMatch(await xml(r.bytes, "[Content_Types].xml"), /sheet1.xml/);
  assert.match(await xml(r.bytes, "docProps/app.xml"), /<vt:i4>2<\/vt:i4>[\s\S]*size="6"[\s\S]*<vt:lpstr>Sheet2<\/vt:lpstr><vt:lpstr>Sheet3<\/vt:lpstr><vt:lpstr>NR_1_2/);
  const cc = await xml(r.bytes, "xl/calcChain.xml");
  assert.doesNotMatch(cc, /i="1"/);
  await lossless(orig, r.bytes, r);
  assert.equal(await s.undo(), orig);
});

test("sheet refusals: last visible sheet, bad name, move with 3-D refs", async () => {
  if (exists(`${CORPUS}/xlsx-012-formulas-names.xlsx`)) {
    const s = await XlsxEditSession.open(read(`${CORPUS}/xlsx-012-formulas-names.xlsx`), new InProcessEngine());
    await assert.rejects(s.sheetAction({ kind: "delete", sheet: "xlsx-012" }), (e: Error) => e instanceof RefusedEdit && /at least one visible/.test(e.message));
    await assert.rejects(s.sheetAction({ kind: "rename", sheet: "xlsx-012", to: "a:b" }), RefusedEdit);
  }
  if (exists(`${POI}/55906-MultiSheetRefs.xlsx`)) {
    const s = await XlsxEditSession.open(read(`${POI}/55906-MultiSheetRefs.xlsx`), new InProcessEngine());
    await assert.rejects(s.sheetAction({ kind: "move", sheet: "Sheet2", to: 2 }), (e: Error) => /3-D/.test(e.message));
    await assert.rejects(s.sheetAction({ kind: "rename", sheet: "Sheet3", to: "Z" }), (e: Error) => /3-D/.test(e.message));
  }
});

const F012 = `${CORPUS}/xlsx-012-formulas-names.xlsx`;
test("xlsx-012: fill down copies values, styles and shifts formulas; one undo step", { skip: !exists(F012) }, async () => {
  const orig = read(F012);
  const s = await XlsxEditSession.open(orig, new InProcessEngine());
  const r = await s.fill("xlsx-012", { top: 11, left: 7, bottom: 12, right: 7 }, "down");
  assert.match(await xml(r.bytes, "xl/worksheets/sheet1.xml"), /<c r="G12" s="5"><f>C8\*D8\/10\^6<\/f><v>0.499554<\/v><\/c>/);
  await lossless(orig, r.bytes, r);
  assert.equal(await s.undo(), orig);
  // One selected row: copy the row above (G10 = 10*Inch is untrusted, G11 gets C7*D7 shifted).
  const r2 = await s.fill("xlsx-012", { top: 8, left: 2, bottom: 8, right: 4 }, "down");
  assert.deepEqual(await valueAt(r2.bytes, "xlsx-012", "B8"), { type: "text", value: "A0" });
  assert.deepEqual(await valueAt(r2.bytes, "xlsx-012", "C8"), { type: "number", value: 841 });
  assert.deepEqual(await valueAt(r2.bytes, "xlsx-012", "G9"), { type: "number", value: 2609 }, "SUM(Widths) picks up C8 = 841");
  await lossless(orig, r2.bytes, r2);
  const r3 = await s.fill("xlsx-012", { top: 7, left: 2, bottom: 7, right: 4 }, "right");
  assert.deepEqual(await valueAt(r3.bytes, "xlsx-012", "D7"), { type: "text", value: "A0" });
  await lossless(r2.bytes, r3.bytes, r3);
});

test("xlsx-012: find and replace in values (not formulas unless asked), one undo step", { skip: !exists(F012) }, async () => {
  const orig = read(F012);
  const s = await XlsxEditSession.open(orig, new InProcessEngine());
  const found = await s.findAll("mm");
  assert.deepEqual(found.map((f) => f.ref), ["C6", "D6"]);
  assert.deepEqual((await s.findAll("SUM")).map((f) => f.ref), ["F9"], "the label, not the formula G9");
  assert.deepEqual((await s.findAll("SUM", { inFormulas: true })).map((f) => f.ref), ["F9", "G9"]);
  const r = await s.replaceAll("xlsx-012", "mm", "MM", { matchCase: true });
  assert.equal(r.replaced, 2);
  assert.deepEqual(await valueAt(r.bytes, "xlsx-012", "C6"), { type: "text", value: "Width MM" });
  await lossless(orig, r.bytes, r);
  const r2 = await s.replaceAll("xlsx-012", "10^6", "1000000", { inFormulas: true });
  assert.match(await xml(r2.bytes, "xl/worksheets/sheet1.xml"), /<c r="G11" s="5"><f>C7\*D7\/1000000<\/f><v>0.999949<\/v><\/c>/);
  assert.deepEqual(await valueAt(r2.bytes, "xlsx-012", "F11"), { type: "text", value: "=C7*D7/1000000 (A0, m²)" }, "the label text matched too");
  await lossless(r.bytes, r2.bytes, r2);
  await assert.rejects(s.replaceAll("xlsx-012", "zzz", "y"), RefusedEdit);
  assert.equal(await s.undo(), r.bytes);
  assert.equal(await s.undo(), orig);
});
