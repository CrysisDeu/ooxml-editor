import { test } from "node:test";
import assert from "node:assert/strict";
import { openPackage } from "@ooxml-editor/opc-patch";
import { checkRoundtrip } from "@ooxml-editor/roundtrip-harness/dist/src/check.js";
import { XlsxEditSession, RefusedEdit, parseTsv } from "../src/session.js";
import { readWorkbook, cachedValue, type CellValue } from "../src/workbook.js";
import { shiftFormula, translateFormula, shiftRefList, CannotMove, type StructOp } from "../src/refs.js";
import { InProcessEngine, CORPUS, POI, read, exists } from "./helpers.js";

const ctx = { formulaSheet: "S", sheetOrder: ["A", "S", "Z"] };
const ins = (axis: "row" | "col", at: number, count = 1): StructOp => ({ axis, sheet: "S", at, count, delete: false });
const del = (axis: "row" | "col", at: number, count = 1): StructOp => ({ axis, sheet: "S", at, count, delete: true });

test("shiftFormula: Excel rules for insert and delete", () => {
  assert.equal(shiftFormula("A1+A5+$B$7", ins("row", 5, 2), ctx), "A1+A7+$B$9");
  assert.equal(shiftFormula("SUM(A2:A9)", ins("row", 5), ctx), "SUM(A2:A10)", "insert inside a range grows it");
  assert.equal(shiftFormula("SUM(A2:A4)", ins("row", 5), ctx), "SUM(A2:A4)", "insert right below a range leaves it");
  assert.equal(shiftFormula("SUM(A2:A9)", del("row", 3, 2), ctx), "SUM(A2:A7)");
  assert.equal(shiftFormula("SUM(A3:A4)", del("row", 3, 2), ctx), "SUM(#REF!)");
  assert.equal(shiftFormula("A3*2", del("row", 3), ctx), "#REF!*2");
  assert.equal(shiftFormula("SUM(A2:A3)", del("row", 2), ctx), "SUM(A2:A2)", "delete clips a range (IronCalc writes #REF! here)");
  assert.equal(shiftFormula("SUM(B:B)+SUM(3:5)", ins("row", 4), ctx), "SUM(B:B)+SUM(3:6)");
  assert.equal(shiftFormula("SUM(B:D)+C1", ins("col", 3), ctx), "SUM(B:E)+D1");
  assert.equal(shiftFormula("Z!A5+'S'!A5+S!A5+'A b'!A5", ins("row", 2), ctx), "Z!A5+'S'!A6+S!A6+'A b'!A5");
  assert.equal(shiftFormula('"A5"&A5', ins("row", 2), ctx), '"A5"&A6', "strings are not references");
  assert.equal(shiftFormula("LOG10(A5)+[1]S!A5", ins("row", 2), ctx), "LOG10(A6)+[1]S!A5");
  assert.equal(shiftFormula("S!C1", del("col", 3), { ...ctx, formulaSheet: "A" }), "S!#REF!");
  assert.equal(shiftFormula("RANK(A1,(B1,B2,B3),1)", ins("row", 3, 2), ctx), "RANK(A1,(B1,B2,B5),1)");
  assert.throws(() => shiftFormula("SUM(A:Z!B1)", ins("row", 1), ctx), CannotMove);
  assert.equal(shiftFormula("SUM(Z:Z!B1)", ins("row", 1), { ...ctx, sheetOrder: ["S", "Z"] }), "SUM(Z:Z!B1)", "3-D span not covering S");
  assert.throws(() => shiftFormula("A1048576", ins("row", 2), ctx), CannotMove);
  assert.equal(translateFormula("A1+$A1+A$1+$A$1", 2, 1), "B3+$A3+B$1+$A$1");
  assert.equal(shiftRefList("A1:B2 D4 F9", del("row", 4)), "A1:B2 F8");
  assert.equal(shiftRefList("D4", del("row", 4)), null);
});

test("parseTsv: Excel/Sheets clipboard text", () => {
  assert.deepEqual(parseTsv("a\tb\r\n1\t2\r\n"), [["a", "b"], ["1", "2"]]);
  assert.deepEqual(parseTsv('"x\ty"\t"he said ""hi"""\n"line1\nline2"\t'), [["x\ty", 'he said "hi"'], ["line1\nline2", ""]]);
  assert.deepEqual(parseTsv("5"), [["5"]]);
});

async function valueAt(bytes: Uint8Array, sheet: string, ref: string): Promise<CellValue> {
  const wb = await readWorkbook(await openPackage(bytes));
  const c = wb.sheets.find((s) => s.name === sheet)!.cells.get(ref);
  return c ? cachedValue(c, wb.sst) : { type: "empty", value: null };
}
const xml = async (bytes: Uint8Array, part: string) => (await openPackage(bytes)).readText(part);
async function lossless(before: Uint8Array, after: Uint8Array, editSet: { part: string; element: string }[]) {
  const rows = await checkRoundtrip(before, after, { edits: editSet, reopen: false });
  assert.deepEqual(rows.filter((r) => r.status === "FAIL"), [], JSON.stringify(rows, null, 1));
}

const F012 = `${CORPUS}/xlsx-012-formulas-names.xlsx`;

test("xlsx-012: insert 2 rows at 8 moves cells, the name Widths and keeps values", { skip: !exists(F012) }, async () => {
  const orig = read(F012);
  const s = await XlsxEditSession.open(orig, new InProcessEngine());
  const r = await s.structural({ axis: "row", sheet: "xlsx-012", at: 8, count: 2, delete: false });
  assert.deepEqual(await valueAt(r.bytes, "xlsx-012", "C10"), { type: "number", value: 594 });
  assert.deepEqual(await valueAt(r.bytes, "xlsx-012", "G11"), { type: "number", value: 2362 });
  const w = await xml(r.bytes, "xl/workbook.xml");
  assert.match(w, /<definedName name="Widths">'xlsx-012'!\$C\$7:\$C\$13<\/definedName>/);
  assert.match(await xml(r.bytes, "xl/worksheets/sheet1.xml"), /<c r="G13" s="5"><f>C7\*D7\/10\^6<\/f>/);
  assert.deepEqual(r.recalculated, []);
  await lossless(orig, r.bytes, r.editSet);
  // The engine follows: C7 -> 1000 still recalculates the moved SUM.
  const r2 = await s.edit("xlsx-012", "C7", "1000");
  assert.deepEqual(await valueAt(r2.bytes, "xlsx-012", "G11"), { type: "number", value: 2521 });
  await lossless(r.bytes, r2.bytes, r2.editSet);
  assert.equal(await s.undo(), r.bytes);
  assert.equal(await s.undo(), orig);
});

test("xlsx-012: delete row 8 recalculates the SUM that moved to G8", { skip: !exists(F012) }, async () => {
  const orig = read(F012);
  const s = await XlsxEditSession.open(orig, new InProcessEngine());
  const r = await s.structural({ axis: "row", sheet: "xlsx-012", at: 8, count: 1, delete: true });
  assert.match(await xml(r.bytes, "xl/workbook.xml"), /'xlsx-012'!\$C\$7:\$C\$10</);
  assert.deepEqual(await valueAt(r.bytes, "xlsx-012", "G8"), { type: "number", value: 1768 });
  assert.ok(r.recalculated.includes("xlsx-012!G8"), r.recalculated.join());
  assert.equal(s.untrusted.has("xlsx-012!G9"), true, "the G10 mark moved to G9");
  await lossless(orig, r.bytes, r.editSet);
});

test("xlsx-012: insert a column at B shifts refs, <cols> and the name", { skip: !exists(F012) }, async () => {
  const orig = read(F012);
  const s = await XlsxEditSession.open(orig, new InProcessEngine());
  const r = await s.structural({ axis: "col", sheet: "xlsx-012", at: 2, count: 1, delete: false });
  const sheet = await xml(r.bytes, "xl/worksheets/sheet1.xml");
  assert.match(sheet, /<c r="H12" s="6"><f>D7\*E7\/10\^6<\/f>|<c r="H11" s="5"><f>D7\*E7\/10\^6<\/f>/);
  assert.match(sheet, /<col min="3" max="3" width="12" customWidth="1"\/>/);
  assert.match(sheet, /<col min="1" max="1" width="2" customWidth="1"\/><col min="3" max="3"/, "column 2 settings moved to 3");
  assert.match(await xml(r.bytes, "xl/workbook.xml"), /'xlsx-012'!\$D\$7:\$D\$11</);
  await lossless(orig, r.bytes, r.editSet);
});

const F003 = `${CORPUS}/xlsx-003-merged-cells-widths.xlsx`;
test("xlsx-003: merges grow on insert inside, go away when fully deleted", { skip: !exists(F003) }, async () => {
  const orig = read(F003);
  const s = await XlsxEditSession.open(orig, new InProcessEngine());
  const r = await s.structural({ axis: "row", sheet: "xlsx-003", at: 16, count: 1, delete: false });
  assert.match(await xml(r.bytes, "xl/worksheets/sheet1.xml"), /<mergeCell ref="C15:D18"\/>/);
  await lossless(orig, r.bytes, r.editSet);
  const r2 = await s.structural({ axis: "row", sheet: "xlsx-003", at: 15, count: 4, delete: true });
  const t = await xml(r2.bytes, "xl/worksheets/sheet1.xml");
  assert.doesNotMatch(t, /C15:D/);
  assert.match(t, /<mergeCells count="3">/);
  await lossless(r.bytes, r2.bytes, r2.editSet);
});

const F006 = `${CORPUS}/xlsx-006-conditional-formatting.xlsx`;
test("xlsx-006: conditional formatting ranges move", { skip: !exists(F006) }, async () => {
  const orig = read(F006);
  const before = await xml(orig, "xl/worksheets/sheet1.xml");
  const sq = [...before.matchAll(/sqref="([^"]+)"/g)].map((m) => m[1]);
  const s = await XlsxEditSession.open(orig, new InProcessEngine());
  const r = await s.structural({ axis: "row", sheet: "xlsx-006", at: 1, count: 3, delete: false });
  const after = await xml(r.bytes, "xl/worksheets/sheet1.xml");
  const sq2 = [...after.matchAll(/sqref="([^"]+)"/g)].map((m) => m[1]);
  assert.equal(sq2.length, sq.length);
  assert.ok(sq.some((x, i) => x !== sq2[i]), `${sq} -> ${sq2}`);
  await lossless(orig, r.bytes, r.editSet);
});

const P61652 = `${POI}/61652.xlsx`;
test("POI 61652: data validation, conditional format formulas and other-sheet formulas move", { skip: !exists(P61652) }, async () => {
  const orig = read(P61652);
  const s = await XlsxEditSession.open(orig, new InProcessEngine());
  const r = await s.structural({ axis: "row", sheet: "IRPPCalc", at: 1, count: 1, delete: false });
  await lossless(orig, r.bytes, r.editSet);
  assert.match(await xml(r.bytes, "xl/worksheets/sheet2.xml").catch(() => xml(r.bytes, "xl/worksheets/sheet1.xml")), /IRPPCalc!D7|IRPPCalc!\$?D\$?7/);
});

const CHART = `${CORPUS}/xlsx-009-chart.xlsx`;
test("xlsx-009: a sheet with a chart: the chart and its data references move with the rows (p-xlsx)", { skip: !exists(CHART) }, async () => {
  const orig = read(CHART);
  const s = await XlsxEditSession.open(orig, new InProcessEngine());
  const r = await s.structural({ axis: "row", sheet: "xlsx-009", at: 2, count: 1, delete: false });
  assert.ok(r.editSet.some((e) => e.changed?.some((k) => /^(anchors|chartrefs):row:2:1/.test(k))), r.editSet.map((e) => e.part).join(" "));
  await lossless(orig, r.bytes, r.editSet);
  assert.equal(await s.undo(), orig);
});

test("xlsx-012: paste a 2x3 block is one undo step", { skip: !exists(F012) }, async () => {
  const orig = read(F012);
  const s = await XlsxEditSession.open(orig, new InProcessEngine());
  const r = await s.paste("xlsx-012", "I2", "a\t1\t=J2*2\r\nb\t2.5\t=SUM(J2:J3)\r\n");
  assert.deepEqual(await valueAt(r.bytes, "xlsx-012", "I2"), { type: "text", value: "a" });
  assert.deepEqual(await valueAt(r.bytes, "xlsx-012", "J3"), { type: "number", value: 2.5 });
  assert.deepEqual(await valueAt(r.bytes, "xlsx-012", "K2"), { type: "number", value: 2 });
  assert.deepEqual(await valueAt(r.bytes, "xlsx-012", "K3"), { type: "number", value: 3.5 });
  assert.match(await xml(r.bytes, "xl/worksheets/sheet1.xml"), /<row r="2"><c r="B2" s="1" t="s"><v>0<\/v><\/c><c r="I2" t="s"><v>\d+<\/v><\/c><c r="J2"><v>1<\/v><\/c><c r="K2"><f>J2\*2<\/f><v>2<\/v><\/c><\/row>/);
  await lossless(orig, r.bytes, r.editSet);
  assert.equal(await s.undo(), orig);
  // Paste over C7 (an input of SUM) recalculates.
  const r2 = await s.paste("xlsx-012", "C7", "1000\n1");
  assert.deepEqual(await valueAt(r2.bytes, "xlsx-012", "G9"), { type: "number", value: 1928 });
  await lossless(orig, r2.bytes, r2.editSet);
});

test("xlsx-012: bold, italic and number formats append styles and never rewrite existing ones", { skip: !exists(F012) }, async () => {
  const orig = read(F012);
  const stylesBefore = await xml(orig, "xl/styles.xml");
  const s = await XlsxEditSession.open(orig, new InProcessEngine());
  const r = await s.setStyle("xlsx-012", { top: 7, left: 2, bottom: 8, right: 3 }, { bold: true });
  const st = await xml(r.bytes, "xl/styles.xml");
  // Every existing <font> and <xf> is still there, byte for byte, at the same index.
  for (const tag of ["font", "xf"]) {
    const old = [...stylesBefore.matchAll(new RegExp(`<${tag}\\b[\\s\\S]*?(?:/>|</${tag}>)`, "g"))].map((m) => m[0]);
    const now = [...st.matchAll(new RegExp(`<${tag}\\b[\\s\\S]*?(?:/>|</${tag}>)`, "g"))].map((m) => m[0]);
    assert.deepEqual(now.slice(0, old.length), old);
    assert.ok(now.length > old.length);
  }
  assert.deepEqual(await s.fontFlags("xlsx-012", "C7"), { bold: true, italic: false });
  await lossless(orig, r.bytes, r.editSet);
  const r2 = await s.setStyle("xlsx-012", { top: 7, left: 3, bottom: 7, right: 3 }, { italic: true });
  assert.deepEqual(await s.fontFlags("xlsx-012", "C7"), { bold: true, italic: true });
  await lossless(r.bytes, r2.bytes, r2.editSet);
  for (const [fmt, id] of [["number2", 2], ["percent", 9], ["date", 14], ["general", 0]] as const) {
    const before = s.bytes;
    const rr = await s.setStyle("xlsx-012", { top: 9, left: 3, bottom: 9, right: 3 }, { format: fmt });
    const t = await xml(rr.bytes, "xl/worksheets/sheet1.xml");
    const sIdx = Number(/<c r="C9" s="(\d+)"/.exec(t)?.[1] ?? 0);
    const xfs = [...(await xml(rr.bytes, "xl/styles.xml")).slice((await xml(rr.bytes, "xl/styles.xml")).indexOf("<cellXfs")).matchAll(/<xf\b[^>]*>/g)];
    assert.match(xfs[sIdx]![0], new RegExp(`numFmtId="${id}"`), fmt);
    await lossless(before, rr.bytes, rr.editSet);
  }
  // A new empty cell gets a style without a value.
  const r3 = await s.setStyle("xlsx-012", { top: 30, left: 2, bottom: 30, right: 2 }, { bold: true });
  assert.match(await xml(r3.bytes, "xl/worksheets/sheet1.xml"), /<row r="30"><c r="B30" s="\d+"\/><\/row>/);
  for (let k = 0; k < 7; k++) await s.undo();
  assert.equal(s.bytes, orig);
});

test("POI shared_formulas: delete rows moves calcChain and de-shares; deleting every formula takes the calcChain out", { skip: !exists(`${POI}/shared_formulas.xlsx`) }, async () => {
  const orig = read(`${POI}/shared_formulas.xlsx`);
  const s = await XlsxEditSession.open(orig, new InProcessEngine());
  // p-xlsx: the last formula goes, and the calcChain part with it (calc-chain.ts).
  const all = await s.structural({ axis: "row", sheet: "Label", at: 1, count: 100, delete: true });
  assert.deepEqual(all.removedParts, ["xl/calcChain.xml"]);
  const rows = await checkRoundtrip(orig, all.bytes, { edits: all.editSet, removed: all.removedParts, reopen: false });
  assert.deepEqual(rows.filter((x) => x.status === "FAIL"), []);
  assert.equal(await s.undo(), orig);
  const r = await s.structural({ axis: "row", sheet: "Label", at: 3, count: 1, delete: true });
  const cc = await xml(r.bytes, "xl/calcChain.xml");
  assert.match(cc, /<c r="A2" i="5"\/><c r="A3"\/><c r="A4"\/>/);
  assert.doesNotMatch(cc, /<c r="A41"/);
  const t = await xml(r.bytes, "xl/worksheets/sheet1.xml");
  assert.match(t, /<c r="A3" t="str"><f>B3<\/f><v>Header<\/v><\/c>/);
  assert.doesNotMatch(t, /si="0"/);
  await lossless(orig, r.bytes, r.editSet);
});
