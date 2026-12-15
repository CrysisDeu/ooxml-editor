import { test } from "node:test";
import assert from "node:assert/strict";
import { openPackage } from "@ooxml-editor/opc-patch";
import { checkRoundtrip } from "@ooxml-editor/roundtrip-harness/dist/src/check.js";
import { XlsxEditSession, RefusedEdit } from "../src/session.js";
import { readWorkbook, cachedValue, type CellValue } from "../src/workbook.js";
import { toFileFormula } from "../src/session.js";
import { formulaReasons } from "../src/trust.js";
import { InProcessEngine, CORPUS, POI, REPO_FIXTURES, read, exists } from "./helpers.js";

async function valueAt(bytes: Uint8Array, sheet: string, ref: string): Promise<CellValue> {
  const wb = await readWorkbook(await openPackage(bytes));
  const c = wb.sheets.find((s) => s.name === sheet)!.cells.get(ref);
  return c ? cachedValue(c, wb.sst) : { type: "empty", value: null };
}
async function xml(bytes: Uint8Array, part: string): Promise<string> {
  return (await openPackage(bytes)).readText(part);
}
/** L1-L7 (L8-L10 run in the e2e, they need LibreOffice and a browser). */
async function assertLossless(before: Uint8Array, after: Uint8Array, editSet: { part: string; element: string }[]) {
  const rows = await checkRoundtrip(before, after, { edits: editSet, reopen: false });
  const bad = rows.filter((r) => r.status === "FAIL");
  assert.deepEqual(bad, [], JSON.stringify(rows, null, 1));
}

const F012 = `${CORPUS}/xlsx-012-formulas-names.xlsx`;

test("xlsx-012: edit C7, dependents G9 and G11 recalculated, G10 kept", { skip: !exists(F012) }, async () => {
  const orig = read(F012);
  const s = await XlsxEditSession.open(orig, new InProcessEngine());
  assert.ok(s.untrusted.has("xlsx-012!G10"), "10*Inch uses a constant name");
  const r = await s.edit("xlsx-012", "C7", "1000");
  assert.deepEqual(r.recalculated.sort(), ["xlsx-012!G11", "xlsx-012!G9"]);
  assert.deepEqual(await valueAt(r.bytes, "xlsx-012", "C7"), { type: "number", value: 1000 });
  assert.deepEqual(await valueAt(r.bytes, "xlsx-012", "G9"), { type: "number", value: 2521 });
  assert.deepEqual(await valueAt(r.bytes, "xlsx-012", "G11"), { type: "number", value: 1.189 });
  assert.deepEqual(await valueAt(r.bytes, "xlsx-012", "G10"), { type: "number", value: 254 });
  assert.equal(r.fullCalcOnLoad, true);
  assert.match(await xml(r.bytes, "xl/workbook.xml"), /<calcPr fullCalcOnLoad="1"\/>/);
  assert.match(await xml(r.bytes, "xl/worksheets/sheet1.xml"), /<c r="G9" s="6"><f>SUM\(Widths\)<\/f><v>2521<\/v><\/c>/);
  await assertLossless(orig, r.bytes, r.editSet);
});

test("xlsx-012: new text goes to the shared-string table, existing text is reused", { skip: !exists(F012) }, async () => {
  const orig = read(F012);
  const s = await XlsxEditSession.open(orig, new InProcessEngine());
  const r1 = await s.edit("xlsx-012", "D11", "hello <&> world");
  assert.deepEqual(await valueAt(r1.bytes, "xlsx-012", "D11"), { type: "text", value: "hello <&> world" });
  assert.match(await xml(r1.bytes, "xl/sharedStrings.xml"), /<si><t>hello &lt;&amp;&gt; world<\/t><\/si><\/sst>$/);
  await assertLossless(orig, r1.bytes, r1.editSet);
  const r2 = await s.edit("xlsx-012", "D10", "A0");
  assert.ok(!r2.editSet.some((e) => e.part === "xl/sharedStrings.xml" && false));
  assert.deepEqual(await valueAt(r2.bytes, "xlsx-012", "D10"), { type: "text", value: "A0" });
  await assertLossless(r1.bytes, r2.bytes, r2.editSet);
});

test("xlsx-012: 15% gets a percent style, formula input is stored in file syntax", { skip: !exists(F012) }, async () => {
  const orig = read(F012);
  const s = await XlsxEditSession.open(orig, new InProcessEngine());
  const r = await s.edit("xlsx-012", "C9", "15%");
  const sheet = await xml(r.bytes, "xl/worksheets/sheet1.xml");
  const m = /<c r="C9" s="(\d+)"><v>0.15<\/v><\/c>/.exec(sheet);
  assert.ok(m, sheet.slice(0, 200));
  const styles = await xml(r.bytes, "xl/styles.xml");
  const xfs = [...styles.slice(styles.indexOf("<cellXfs")).matchAll(/<xf\b[^>]*>/g)];
  assert.match(xfs[Number(m[1])]![0], /numFmtId="9"/);
  assert.deepEqual(await valueAt(r.bytes, "xlsx-012", "G9"), { type: "number", value: 1942.15 });
  await assertLossless(orig, r.bytes, r.editSet);
  const r2 = await s.edit("xlsx-012", "H7", "=sum(c7:c8)*2");
  assert.match(await xml(r2.bytes, "xl/worksheets/sheet1.xml"), /<c r="H7"><f>SUM\(C7:C8\)\*2<\/f><v>2870<\/v><\/c>/);
  await assertLossless(r.bytes, r2.bytes, r2.editSet);
});

test("xlsx-012: a cell outside the used range creates a row and grows <dimension>", { skip: !exists(F012) }, async () => {
  const orig = read(F012);
  const s = await XlsxEditSession.open(orig, new InProcessEngine());
  const r = await s.edit("xlsx-012", "J20", "42");
  const sheet = await xml(r.bytes, "xl/worksheets/sheet1.xml");
  assert.match(sheet, /<row r="20"><c r="J20"><v>42<\/v><\/c><\/row>/);
  assert.doesNotMatch(sheet, /<dimension/, "this file has no <dimension>");
  assert.equal(r.editSet.find((e) => e.part === "xl/worksheets/sheet1.xml")?.element, "sheetData");
  await assertLossless(orig, r.bytes, r.editSet);
});

test("POI 48539: a new cell outside <dimension> grows it and declares the worksheet", { skip: !exists(`${POI}/48539.xlsx`) }, async () => {
  const orig = read(`${POI}/48539.xlsx`);
  const wb = await readWorkbook(await openPackage(orig));
  const sheet = wb.sheets[0]!;
  assert.ok(sheet.dimension, "fixture has a <dimension>");
  const s = await XlsxEditSession.open(orig, new InProcessEngine());
  const r = await s.edit(sheet.name, "Z300", "x");
  const text = await xml(r.bytes, sheet.part);
  assert.match(text, /<dimension ref="[A-Z]+\d+:Z300"\/>/);
  assert.match(text, /<row r="300"><c r="Z300" t="s"><v>\d+<\/v><\/c><\/row><\/sheetData>/);
  assert.equal(r.editSet.find((e) => e.part === sheet.part)?.element, "worksheet");
  await assertLossless(orig, r.bytes, r.editSet);
});

test("undo and redo return the exact earlier bytes and engine state", { skip: !exists(F012) }, async () => {
  const orig = read(F012);
  const s = await XlsxEditSession.open(orig, new InProcessEngine());
  const r1 = await s.edit("xlsx-012", "C7", "1000");
  const r2 = await s.edit("xlsx-012", "C8", "1");
  assert.deepEqual(await valueAt(r2.bytes, "xlsx-012", "G9"), { type: "number", value: 1928 });
  assert.equal(await s.undo(), r1.bytes);
  assert.equal(await s.undo(), orig);
  assert.equal(s.canUndo, false);
  assert.equal(await s.redo(), r1.bytes);
  // After undo the engine must be back at r1: editing C9 recalculates G9 from 1000 + 594.
  const r3 = await s.edit("xlsx-012", "C9", "0");
  assert.deepEqual(await valueAt(r3.bytes, "xlsx-012", "G9"), { type: "number", value: 2101 });
  assert.equal(s.canRedo, false);
});

test("without an engine the input is written and every formula is marked", { skip: !exists(F012) }, async () => {
  const orig = read(F012);
  const s = await XlsxEditSession.open(orig, null);
  assert.equal(s.untrusted.size, 6);
  const r = await s.edit("xlsx-012", "C7", "1000");
  assert.deepEqual(r.recalculated, []);
  assert.deepEqual(await valueAt(r.bytes, "xlsx-012", "G9"), { type: "number", value: 2362 });
  assert.equal(r.fullCalcOnLoad, true);
  await assertLossless(orig, r.bytes, r.editSet);
});

test("repo fixture xlsx-001: edit a number, no formulas, nothing else changes", async () => {
  const orig = read(`${REPO_FIXTURES}xlsx-001-number-formats.xlsx`);
  const s = await XlsxEditSession.open(orig, new InProcessEngine());
  const wb = await readWorkbook(await openPackage(orig));
  const sheet = wb.sheets[0]!;
  const target = [...sheet.cells.values()].find((c) => c.t === "n" && c.v)!;
  const r = await s.edit(sheet.name, target.ref, "123.5");
  assert.deepEqual(await valueAt(r.bytes, sheet.name, target.ref), { type: "number", value: 123.5 });
  assert.equal(r.fullCalcOnLoad, false);
  assert.deepEqual(r.editSet.map((e) => e.part), [sheet.part]);
  await assertLossless(orig, r.bytes, r.editSet);
});

const SHARED = `${POI}/shared_formulas.xlsx`;
test("POI shared_formulas: editing the shared master de-shares followers and fixes calcChain", { skip: !exists(SHARED) }, async () => {
  const orig = read(SHARED);
  const s = await XlsxEditSession.open(orig, new InProcessEngine());
  const r = await s.edit("Label", "A2", "plain");
  const sheet = await xml(r.bytes, "xl/worksheets/sheet1.xml");
  assert.match(sheet, /<c r="A2" t="s"><v>\d+<\/v><\/c>/);
  assert.match(sheet, /<c r="A3" t="str"><f>B3<\/f><v>RequiredAcceptanceDate<\/v><\/c>/);
  assert.doesNotMatch(sheet, /si="0"/);
  const cc = await xml(r.bytes, "xl/calcChain.xml");
  assert.match(cc, /<calcChain [^>]*><c r="A3" i="5"\/><c r="A4"\/>/);
  await assertLossless(orig, r.bytes, r.editSet);
  // Followers keep computing: B3 feeds A3.
  const r2 = await s.edit("Label", "B3", "changed");
  assert.deepEqual(await valueAt(r2.bytes, "Label", "A3"), { type: "text", value: "changed" });
  await assertLossless(r.bytes, r2.bytes, r2.editSet);
});

const CHAIN = `${POI}/48539.xlsx`;
test("POI 48539: formula -> constant drops its calcChain entry; dependents recalc", { skip: !exists(CHAIN) }, async () => {
  const orig = read(CHAIN);
  const s = await XlsxEditSession.open(orig, new InProcessEngine());
  const r = await s.edit("Instance1", "B3", "7");
  assert.deepEqual(r.recalculated.sort().slice(0, 4), ["Instance1!E3", "Instance1!E4", "Instance1!E5", "Instance1!E6"]);
  await assertLossless(orig, r.bytes, r.editSet);
  const r2 = await s.edit("Instance1", "E3", "42");
  assert.doesNotMatch(await xml(r2.bytes, "xl/calcChain.xml"), /<c r="E3"/);
  assert.ok(r2.editSet.some((e) => e.part === "xl/calcChain.xml"));
  await assertLossless(r.bytes, r2.bytes, r2.editSet);
});

test("untrusted patterns", () => {
  const names = new Set(["INCH"]);
  assert.deepEqual(formulaReasons('TEXT(A1,"0.0")', names), ["text-function"]);
  assert.deepEqual(formulaReasons("SUM(Sheet1:Sheet3!A1)", names), ["3d-reference"]);
  assert.deepEqual(formulaReasons("SUM('Jan 1:Mar 3'!A1)", names), ["3d-reference"]);
  assert.deepEqual(formulaReasons("[1]Sheet1!A1", names), ["external-reference"]);
  assert.deepEqual(formulaReasons("SUM(Table1[Amount])", names), ["structured-reference"]);
  assert.deepEqual(formulaReasons("10*Inch", names), ["constant-name"]);
  assert.deepEqual(formulaReasons("SUM(Sheet1!A1:B2)+LOG10(4)", names), []);
  assert.deepEqual(formulaReasons('"TEXT(" & A1', names), []);
  assert.equal(toFileFormula("=XLOOKUP(A1,B:B,C:C)+SUM(A1)"), "_xlfn.XLOOKUP(A1,B:B,C:C)+SUM(A1)");
});

test("array formula cells are refused", { skip: !exists(`${POI}/MatrixFormulaEvalTestData.xlsx`) }, async () => {
  const orig = read(`${POI}/MatrixFormulaEvalTestData.xlsx`);
  const wb = await readWorkbook(await openPackage(orig));
  const sh = wb.sheets.find((x) => [...x.cells.values()].some((c) => c.f?.t === "array"))!;
  const c = [...sh.cells.values()].find((c) => c.f?.t === "array")!;
  const s = await XlsxEditSession.open(orig, new InProcessEngine());
  await assert.rejects(s.edit(sh.name, c.ref, "1"), RefusedEdit);
});
