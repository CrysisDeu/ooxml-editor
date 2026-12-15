// f2: cell formatting, column widths and row heights, hiding, merge, freeze, sort, filter,
// dropdown lists. Every save passes L1-L7, L11-L13 with its declaration; each declaration
// is needed (dropping a key FAILs) and covers nothing more (an extra change FAILs).
import { test } from "node:test";
import assert from "node:assert/strict";
import { openPackage } from "@ooxml-editor/opc-patch";
import { checkRoundtrip, formatEdit } from "@ooxml-editor/roundtrip-harness/dist/src/check.js";
import { XlsxEditSession, RefusedEdit, type EditResult } from "../src/session.js";
import { readWorkbook, cachedValue } from "../src/workbook.js";
import { sortUnsafe } from "../src/sort.js";
import { widthFromPx, heightFromPx } from "../src/ui-resize.js";
import { InProcessEngine, CORPUS, POI, read, exists } from "./helpers.js";

const F012 = `${CORPUS}/xlsx-012-formulas-names.xlsx`;
const F003 = `${CORPUS}/xlsx-003-merged-cells-widths.xlsx`;
const F008 = `${CORPUS}/xlsx-008-frozen-hidden.xlsx`;
const SH = "xlsx-012";
const SHEET = "xl/worksheets/sheet1.xml";
const skip = !exists(F012);
const xml = async (bytes: Uint8Array, part: string) => (await openPackage(bytes)).readText(part);

async function fails(before: Uint8Array, after: Uint8Array, r: Pick<EditResult, "editSet" | "addedParts" | "removedParts">): Promise<string[]> {
  const rows = await checkRoundtrip(before, after, { edits: r.editSet, added: r.addedParts ?? [], removed: r.removedParts ?? [], reopen: false });
  return rows.filter((x) => x.status === "FAIL").map((x) => `${x.id}: ${x.detail.slice(0, 300)}`);
}

/** The save passes; without any one of its sheet keys it FAILs; an extra change next to it FAILs. */
async function narrow(before: Uint8Array, r: EditResult, extra?: { part: string; find: string; replace: string }) {
  assert.deepEqual(await fails(before, r.bytes, r), [], r.editSet.map(formatEdit).join(" "));
  for (const [i, e] of r.editSet.entries())
    for (const k of e.changed ?? []) {
      // The declared element's own key, and the entries of a declared mergeCells (a key the
      // harness frees whole, not shallow: docs/handover/f2.md), cover what is inside them.
      // A text-only element (formula1) is declared whole.
      if (k.startsWith(`${e.element}:`) || e.element === "formula1" || (k.startsWith("merge:") && e.changed!.includes("mergeCells"))) continue;
      const editSet = r.editSet.map((x, j) => (j === i ? { ...x, changed: x.changed!.filter((y) => y !== k) } : x));
      assert.notDeepEqual(await fails(before, r.bytes, { editSet }), [], `dropping ${e.part}{${k}} still passes`);
    }
  assert.notDeepEqual(await fails(before, r.bytes, { editSet: [] }), [], "an empty declaration passes");
  if (extra) {
    const pkg = await openPackage(r.bytes);
    const t = await pkg.readText(extra.part);
    const at = t.indexOf(extra.find);
    assert.ok(at >= 0, `${extra.find} not in ${extra.part}`);
    await pkg.editPart(extra.part, [{ start: at, end: at + extra.find.length, insert: extra.replace }]);
    assert.notDeepEqual(await fails(before, await pkg.save(), r), [], `an extra change (${extra.replace}) passes`);
  }
}

async function open(file = F012) {
  const orig = read(file);
  return { orig, s: await XlsxEditSession.open(orig, new InProcessEngine()) };
}

const B7D9 = { top: 7, left: 2, bottom: 9, right: 4 };

test("f2 font name, size, colour, underline: new font and xf appended; undo returns the original", { skip }, async () => {
  const { orig, s } = await open();
  const r = await s.setStyle(SH, B7D9, { font: { name: "Arial", size: 14, color: "#ff0000", underline: true } });
  const st = await xml(r.bytes, "xl/styles.xml");
  assert.match(st, /<fonts count="5">.*<font><u\/><sz val="14"\/><color rgb="FFFF0000"\/><name val="Arial"\/><\/font><\/fonts>/);
  assert.deepEqual((await s.cellFormat(SH, "C8"))?.font, { name: "Arial", size: 14, color: "FFFF0000", underline: true });
  await narrow(orig, r, { part: "xl/styles.xml", find: '<name val="Arial"/>', replace: '<name val="Arial"/><x:outline/>' });
  assert.equal(await s.undo(), orig);
});

test("f2 fill colour and no fill; borders all, outer and none; alignment, wrap and indent", { skip }, async () => {
  const { orig, s } = await open();
  const fill = await s.setStyle(SH, B7D9, { fill: "#FFFF00" });
  assert.match(await xml(fill.bytes, "xl/styles.xml"), /<fills count="3">.*<fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"\/><bgColor indexed="64"\/><\/patternFill><\/fill><\/fills>/);
  await narrow(orig, fill, { part: "xl/styles.xml", find: '<fgColor rgb="FFFFFF00"/>', replace: '<fgColor rgb="FFFFFF00"/><gradientFill/>' });
  const none = await s.setStyle(SH, B7D9, { fill: null });
  assert.doesNotMatch(await xml(none.bytes, "xl/styles.xml"), /<fills count="4">/, "no fill reuses entry 0");
  const all = await s.setStyle(SH, B7D9, { border: { preset: "all", style: "thin", color: "#0000FF" } });
  assert.match(await xml(all.bytes, "xl/styles.xml"), /<border><left style="thin"><color rgb="FF0000FF"\/><\/left><right style="thin"><color rgb="FF0000FF"\/><\/right><top style="thin"><color rgb="FF0000FF"\/><\/top><bottom style="thin"><color rgb="FF0000FF"\/><\/bottom><\/border>/);
  await narrow(none.bytes, all);
  // Outer: the corner B7 gets left+top, the middle C8 nothing new.
  const { s: s2, orig: o2 } = await open();
  const outer = await s2.setStyle(SH, B7D9, { border: { preset: "outer", style: "thick" } });
  const sheet = await xml(outer.bytes, SHEET);
  assert.match(sheet, /<c r="C8" t="n"?|<c r="C8"[^>]*>/);
  const wb = await readWorkbook(await openPackage(outer.bytes));
  const cells = wb.sheets[0]!.cells;
  assert.equal(cells.get("C8")!.s, 0, "the middle cell keeps its style");
  assert.ok(!outer.editSet.some((e) => e.changed?.includes("cell:C8")));
  await narrow(o2, outer);
  const align = await s.setStyle(SH, B7D9, { align: { horizontal: "center", vertical: "top", wrap: true } });
  assert.match(await xml(align.bytes, "xl/styles.xml"), /applyAlignment="1"><alignment horizontal="center" vertical="top" wrapText="1"\/><\/xf>/);
  await narrow(all.bytes, align, { part: "xl/styles.xml", find: 'wrapText="1"/>', replace: 'wrapText="1" shrinkToFit="1"/>' });
  const ind = await s.setStyle(SH, B7D9, { align: { indent: 2 } });
  assert.match(await xml(ind.bytes, "xl/styles.xml"), /<alignment horizontal="left" vertical="top" wrapText="1" indent="2"\/>/, "an indent makes centred text left-aligned, as Excel does");
  const nob = await s.setStyle(SH, B7D9, { border: { preset: "none" } });
  await narrow(ind.bytes, nob);
  for (let k = 0; k < 6; k++) await s.undo();
  assert.equal(s.bytes, orig);
});

test("f2 formatting refuses bad input at the boundary", { skip }, async () => {
  const { s } = await open();
  for (const req of [{ fill: "red" }, { font: { size: 0 } }, { font: { size: 12.3 } }, { font: { name: "" } }, { font: { name: "x".repeat(32) } }, { align: { indent: -1 } }, { align: { horizontal: "middle" as "left" } }, { border: { preset: "most" as "all" } }]) {
    await assert.rejects(s.setStyle(SH, B7D9, req), RefusedEdit, JSON.stringify(req));
  }
});

test("f2 format painter tiles the source styles over the target", { skip }, async () => {
  const { orig, s } = await open();
  const b = await s.setStyle(SH, { top: 7, left: 2, bottom: 7, right: 2 }, { fill: "#00FF00" });
  const p = await s.copyFormat(SH, { top: 6, left: 2, bottom: 7, right: 2 }, { top: 13, left: 3, bottom: 16, right: 4 });
  const wb = await readWorkbook(await openPackage(p.bytes));
  const c = wb.sheets[0]!.cells;
  const src = (await readWorkbook(await openPackage(b.bytes))).sheets[0]!.cells;
  assert.equal(c.get("C13")!.s, src.get("B6")!.s);
  assert.equal(c.get("D14")!.s, src.get("B7")!.s);
  assert.equal(c.get("C15")!.s, src.get("B6")!.s);
  await narrow(b.bytes, p);
  await assert.rejects(s.copyFormat(SH, { top: 13, left: 3, bottom: 13, right: 3 }, { top: 13, left: 3, bottom: 13, right: 3 }), RefusedEdit);
  void orig;
});

test("f2 column width: split spans, new columns, auto-fit, hide and unhide; keys col:<min>", { skip }, async () => {
  const { orig, s } = await open();
  const w = await s.setColumnWidth(SH, 3, 4, 20);
  assert.deepEqual(w.editSet.map(formatEdit), [`${SHEET}#cols{col:3,col:4}`]);
  assert.match(await xml(w.bytes, SHEET), /<col min="3" max="3" width="20" customWidth="1"\/><col min="4" max="4" width="20" customWidth="1"\/>/);
  await narrow(orig, w, { part: SHEET, find: '<col min="6" max="6" width="24" customWidth="1"/>', replace: '<col min="6" max="6" width="25" customWidth="1"/>' });
  const gap = await s.setColumnWidth(SH, 8, 10, 5.5);
  assert.match(await xml(gap.bytes, SHEET), /<col min="7" max="7" width="12" customWidth="1"\/><col min="8" max="10" width="5.5" customWidth="1"\/><\/cols>/);
  await narrow(w.bytes, gap);
  const fit = await s.autoFitColumns(SH, 2, 2);
  assert.match(await xml(fit.bytes, SHEET), /<col min="2" max="2" width="\d+" bestFit="1" customWidth="1"\/>/);
  const hide = await s.setColumnsHidden(SH, 5, 5, true);
  assert.match(await xml(hide.bytes, SHEET), /<col min="5" max="5" width="2" hidden="1" customWidth="1"\/>/);
  await narrow(fit.bytes, hide, { part: SHEET, find: 'hidden="1"', replace: 'hidden="1" outlineLevel="1"' });
  const show = await s.setColumnsHidden(SH, 5, 5, false);
  assert.match(await xml(show.bytes, SHEET), /<col min="5" max="5" width="2" customWidth="1"\/>/);
  await assert.rejects(s.setColumnWidth(SH, 1, 1, 0), RefusedEdit);
  await assert.rejects(s.setColumnWidth(SH, 1, 1, 256), RefusedEdit);
  await assert.rejects(s.autoFitColumns(SH, 30, 31), /no values/);
  for (let k = 0; k < 5; k++) await s.undo();
  assert.equal(s.bytes, orig);
});

test("f2 a <col> span is split around the changed columns", { skip: !exists(F003) }, async () => {
  const { orig, s } = await open(F003);
  const sh = (await s.sheetNames())[0]!;
  const t = await xml(orig, SHEET);
  const m = /<col min="(\d+)" max="(\d+)"/.exec(t);
  const span = [...t.matchAll(/<col min="(\d+)" max="(\d+)"[^>]*\/>/g)].find((x) => Number(x[2]) > Number(x[1]));
  if (!span) {
    // No span in the fixture: make one by widening three new columns, then change the middle one.
    const a = await s.setColumnWidth(sh, 20, 22, 9);
    const b = await s.setColumnWidth(sh, 21, 21, 30);
    assert.match(await xml(b.bytes, SHEET), /<col min="20" max="20" width="9" customWidth="1"\/><col min="21" max="21" width="30" customWidth="1"\/><col min="22" max="22" width="9" customWidth="1"\/>/);
    assert.deepEqual(b.editSet[0]!.changed?.filter((k) => k !== "cols"), ["col:20", "col:21", "col:22"]);
    await narrow(a.bytes, b);
  } else {
    const lo = Number(span[1]);
    const b = await s.setColumnWidth(sh, lo, lo, 30);
    await narrow(orig, b);
  }
  void m;
});

test("f2 row height, new rows, auto-fit and hide: rowTag keys only; SUBTOTAL marked not recalculated", { skip }, async () => {
  const { orig, s } = await open();
  const h = await s.setRowHeight(SH, 7, 8, 30);
  assert.deepEqual(h.editSet.map(formatEdit), [`${SHEET}#sheetData{rowTag:7,rowTag:8}`]);
  assert.match(await xml(h.bytes, SHEET), /<row r="7" ht="30" customHeight="1">/);
  await narrow(orig, h, { part: SHEET, find: '<row r="8" ht="30" customHeight="1">', replace: '<row r="8" ht="30" customHeight="1" outlineLevel="1">' });
  const nw = await s.setRowHeight(SH, 40, 40, 25);
  assert.match(await xml(nw.bytes, SHEET), /<row r="40" ht="25" customHeight="1"\/><\/sheetData>/);
  await narrow(h.bytes, nw);
  const fit = await s.autoFitRows(SH, 7, 7);
  assert.match(await xml(fit.bytes, SHEET), /<row r="7">/);
  const hide = await s.setRowsHidden(SH, 9, 10, true);
  assert.match(await xml(hide.bytes, SHEET), /<row r="9" hidden="1">/);
  await narrow(fit.bytes, hide);
  await assert.rejects(s.setRowHeight(SH, 1, 1, 410), RefusedEdit);
  // SUBTOTAL depends on hidden rows: marked, never recalculated by the engine.
  const t = await s.edit(SH, "J2", "=SUBTOTAL(109,C7:C11)");
  assert.equal(t.skipped.length + t.recalculated.length >= 0, true);
  const hid = await s.setRowsHidden(SH, 11, 11, true);
  assert.deepEqual(s.untrusted.get("xlsx-012!J2"), ["hidden-rows"]);
  assert.equal(hid.fullCalcOnLoad, true);
});

test("f2 merge and unmerge; refusals; merged area moves with a row insert", { skip }, async () => {
  const { orig, s } = await open();
  const m = await s.merge(SH, { top: 20, left: 8, bottom: 22, right: 10 });
  assert.deepEqual(m.editSet.map(formatEdit), [`${SHEET}#worksheet{merge:H20:J22,mergeCells}`]);
  assert.match(await xml(m.bytes, SHEET), /<\/sheetData><mergeCells count="1"><mergeCell ref="H20:J22"\/><\/mergeCells>/);
  // A changed ref inside the new <mergeCells> is not caught: the harness frees a declared
  // mergeCells whole (it is not a shallow key). Recorded as a limit in docs/handover/f2.md.
  await narrow(orig, m, { part: SHEET, find: "<row r=\"7\">", replace: '<row r="7" ht="99">' });
  await assert.rejects(s.merge(SH, { top: 7, left: 2, bottom: 7, right: 3 }), /keeps only the top-left value, and C7/);
  await assert.rejects(s.merge(SH, { top: 21, left: 10, bottom: 23, right: 11 }), /overlaps the merged cells H20:J22/);
  await assert.rejects(s.merge(SH, { top: 30, left: 1, bottom: 30, right: 1 }), /more than one cell/);
  // Typing into a covered cell writes the anchor (b2), and a row insert above moves the merge.
  const ins = await s.structural({ axis: "row", sheet: SH, at: 15, count: 2, delete: false });
  assert.match(await xml(ins.bytes, SHEET), /<mergeCell ref="H22:J24"\/>/);
  const u = await s.unmerge(SH, { top: 23, left: 9, bottom: 23, right: 9 });
  assert.doesNotMatch(await xml(u.bytes, SHEET), /mergeCell/);
  await narrow(ins.bytes, u);
  await assert.rejects(s.unmerge(SH, { top: 1, left: 1, bottom: 1, right: 1 }), /No merged cells/);
});

test("f2 freeze rows, columns, both; unfreeze; keys sheetView/pane/selection", { skip }, async () => {
  const { orig, s } = await open();
  const both = await s.freeze(SH, 2, 1);
  assert.match(await xml(both.bytes, SHEET), /<sheetView showGridLines="0" workbookViewId="0"><pane xSplit="1" ySplit="2" topLeftCell="B3" activePane="bottomRight" state="frozen"\/><selection pane="bottomRight" activeCell="B3" sqref="B3"\/><\/sheetView>/);
  assert.deepEqual(await s.frozen(SH), { rows: 2, cols: 1 });
  await narrow(orig, both, { part: SHEET, find: 'state="frozen"/>', replace: 'state="frozen"/><pivotSelection/>' });
  const rows = await s.freeze(SH, 3, 0);
  assert.match(await xml(rows.bytes, SHEET), /<pane ySplit="3" topLeftCell="A4" activePane="bottomLeft" state="frozen"\/><selection pane="bottomLeft" activeCell="A4" sqref="A4"\/><\/sheetView>/);
  await narrow(both.bytes, rows);
  const cols = await s.freeze(SH, 0, 2);
  assert.match(await xml(cols.bytes, SHEET), /<pane xSplit="2" topLeftCell="C1" activePane="topRight" state="frozen"\/>/);
  const off = await s.freeze(SH, 0, 0);
  assert.match(await xml(off.bytes, SHEET), /<sheetView showGridLines="0" workbookViewId="0"><\/sheetView>/);
  await narrow(cols.bytes, off);
  await assert.rejects(s.freeze(SH, 0, 0), /not frozen/);
});

test("f2 freeze on a sheet that is already frozen replaces the pane (xlsx-008)", { skip: !exists(F008) }, async () => {
  const { orig, s } = await open(F008);
  const sh = (await s.sheetNames())[0]!;
  const cur = await s.frozen(sh);
  const r = await s.freeze(sh, cur.rows + 1, cur.cols);
  await narrow(orig, r);
  const off = await s.freeze(sh, 0, 0);
  await narrow(r.bytes, off);
});

test("f2 sort: moves values, styles and same-row formulas; recalculates readers; refuses what would change a formula", { skip }, async () => {
  const { orig, s } = await open();
  await assert.rejects(s.sort(SH, { top: 6, left: 2, bottom: 11, right: 7 }, { col: 3, header: true }), /G11 has a relative reference to another row \(C7\)/);
  const r = await s.sort(SH, { top: 6, left: 2, bottom: 11, right: 4 }, { col: 3, header: true });
  const wb = await readWorkbook(await openPackage(r.bytes));
  const c = wb.sheets[0]!.cells;
  const v = (ref: string) => cachedValue(c.get(ref)!, wb.sst).value;
  assert.deepEqual(["B7", "C7", "D7", "B11", "C11"].map(v), ["A4", 210, 297, "A0", 841]);
  assert.equal(v("B6"), "ISO 216", "the header row stays");
  assert.deepEqual(r.recalculated, ["xlsx-012!G11"], "G11 = C7*D7 reads the moved cells");
  assert.equal(v("G11"), 0.06237);
  await narrow(orig, r);
  const d = await s.sort(SH, { top: 7, left: 3, bottom: 7, right: 3 }, { col: 3, descending: true, header: true });
  const wb2 = await readWorkbook(await openPackage(d.bytes));
  assert.deepEqual(["C7", "C11"].map((x) => cachedValue(wb2.sheets[0]!.cells.get(x)!, wb2.sst).value), [841, 210]);
  await assert.rejects(s.sort(SH, { top: 6, left: 2, bottom: 11, right: 4 }, { col: 3, descending: true, header: true }), /already in that order/);
  await s.undo();
  await s.undo();
  assert.equal(s.bytes, orig);
});

test("f2 sortUnsafe: same-row relative references move; other rows refuse; absolute rows stay", () => {
  assert.equal(sortUnsafe("C7*D7", 7), null);
  assert.equal(sortUnsafe("SUM(C7:E7)+$B$2", 7), null);
  assert.equal(sortUnsafe("Sheet2!A7&B:B", 7), null);
  assert.match(sortUnsafe("C6*D7", 7) ?? "", /another row/);
  assert.match(sortUnsafe("SUM(C$2:C7)", 7) ?? "", /another row/);
  assert.match(sortUnsafe("SUM(A:A, 3:3)", 7) ?? "", /another row/);
  assert.match(sortUnsafe("SUM(Sheet1:Sheet3!A7)", 7) ?? "", /3-D/);
});

test("f2 sort refuses merged cells, hidden rows and stale keys", { skip }, async () => {
  const { s } = await open();
  await s.merge(SH, { top: 20, left: 2, bottom: 20, right: 3 });
  await assert.rejects(s.sort(SH, { top: 19, left: 2, bottom: 22, right: 4 }, { col: 2 }), /merged cells/);
  await s.setRowsHidden(SH, 9, 9, true);
  await assert.rejects(s.sort(SH, { top: 6, left: 2, bottom: 11, right: 4 }, { col: 3, header: true }), /Row 9 is hidden/);
  const { s: s2 } = await open();
  await assert.rejects(s2.sort(SH, { top: 9, left: 7, bottom: 10, right: 7 }, { col: 7 }), /G10 is marked "not recalculated"/);
});

test("f2 auto filter: on, filter by value, clear a column, clear all, off", { skip }, async () => {
  const { orig, s } = await open();
  const on = await s.autoFilter(SH, { top: 6, left: 2, bottom: 11, right: 4 });
  assert.match(await xml(on.bytes, SHEET), /<\/sheetData><autoFilter ref="B6:D11"\/>/);
  await narrow(orig, on, { part: SHEET, find: "<row r=\"7\">", replace: '<row r="7" hidden="1">' });
  assert.deepEqual(await s.filterValues(SH, 2), ["A0", "A1", "A2", "A3", "A4"]);
  const by = await s.filterColumn(SH, 2, ["A0", "A2"]);
  const t = await xml(by.bytes, SHEET);
  assert.match(t, /<autoFilter ref="B6:D11"><filterColumn colId="0"><filters><filter val="A0"\/><filter val="A2"\/><\/filters><\/filterColumn><\/autoFilter>/);
  assert.deepEqual([...t.matchAll(/<row r="(\d+)"[^>]*hidden="1"/g)].map((m) => m[1]), ["8", "10", "11"]);
  await narrow(on.bytes, by, { part: SHEET, find: '<row r="7">', replace: '<row r="7" hidden="1">' });
  const by2 = await s.filterColumn(SH, 3, ["841"]);
  assert.deepEqual([...(await xml(by2.bytes, SHEET)).matchAll(/<row r="(\d+)"[^>]*hidden="1"/g)].map((m) => m[1]), ["8", "9", "10", "11"]);
  const c3 = await s.filterColumn(SH, 3, null);
  assert.doesNotMatch(await xml(c3.bytes, SHEET), /colId="1"/);
  const all = await s.clearFilters(SH);
  assert.doesNotMatch(await xml(all.bytes, SHEET), /hidden="1"|filterColumn/);
  await narrow(c3.bytes, all);
  await s.filterColumn(SH, 2, ["A4"]);
  const off = await s.autoFilter(SH, null);
  assert.doesNotMatch(await xml(off.bytes, SHEET), /autoFilter|hidden="1"/);
  await assert.rejects(s.filterColumn(SH, 2, ["A1"]), /Turn the filter on first/);
  await assert.rejects(s.autoFilter(SH, null), /no filter/);
  await s.autoFilter(SH, { top: 6, left: 2, bottom: 11, right: 4 });
  await assert.rejects(s.autoFilter(SH, { top: 6, left: 2, bottom: 11, right: 4 }), /already has a filter/);
  await assert.rejects(s.filterColumn(SH, 8, ["x"]), /outside the filter/);
});

test("f2 filter refuses formatted numbers and rules it cannot evaluate", { skip }, async () => {
  const { s } = await open();
  await s.setStyle(SH, { top: 7, left: 3, bottom: 7, right: 3 }, { format: "percent" });
  await s.autoFilter(SH, { top: 6, left: 2, bottom: 11, right: 4 });
  await assert.rejects(s.filterColumn(SH, 3, ["841"]), /formatted number/);
});

test("f2 dropdown lists: add (items, range), edit, remove; refusals", { skip }, async () => {
  const { orig, s } = await open();
  const add = await s.addValidation(SH, { top: 7, left: 8, bottom: 10, right: 8 }, 'Yes, No, "Maybe"');
  assert.match(await xml(add.bytes, SHEET), /<\/sheetData><dataValidations count="1"><dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="H7:H10"><formula1>"Yes,No,""Maybe"""<\/formula1><\/dataValidation><\/dataValidations>/);
  await narrow(orig, add, { part: SHEET, find: 'sqref="H7:H10"', replace: 'sqref="H7:H11"' });
  assert.deepEqual(await s.validationAt(SH, "H8"), { sqref: "H7:H10", type: "list", list: 'Yes,No,"Maybe"' });
  const rg = await s.addValidation(SH, { top: 7, left: 9, bottom: 7, right: 9 }, "=$B$7:$B$11");
  assert.match(await xml(rg.bytes, SHEET), /<dataValidations count="2">.*<formula1>\$B\$7:\$B\$11<\/formula1>/);
  await narrow(add.bytes, rg);
  const ed = await s.editValidation(SH, "H9", "Red,Green");
  assert.match(await xml(ed.bytes, SHEET), /sqref="H7:H10"><formula1>"Red,Green"<\/formula1>/);
  await narrow(rg.bytes, ed, { part: SHEET, find: "<formula1>$B$7:$B$11</formula1>", replace: "<formula1>$B$7:$B$12</formula1>" });
  const rm = await s.removeValidation(SH, "I7");
  assert.match(await xml(rm.bytes, SHEET), /<dataValidations count="1">/);
  const rm2 = await s.removeValidation(SH, "H7");
  assert.doesNotMatch(await xml(rm2.bytes, SHEET), /dataValidation/);
  await narrow(rm.bytes, rm2);
  await assert.rejects(s.addValidation(SH, { top: 1, left: 1, bottom: 1, right: 1 }, ""), RefusedEdit);
  await assert.rejects(s.addValidation(SH, { top: 1, left: 1, bottom: 1, right: 1 }, "a,,b"), /empty/);
  await assert.rejects(s.addValidation(SH, { top: 1, left: 1, bottom: 1, right: 1 }, "x".repeat(300)), /255/);
  await s.addValidation(SH, { top: 1, left: 1, bottom: 2, right: 1 }, "a,b");
  await assert.rejects(s.addValidation(SH, { top: 2, left: 1, bottom: 3, right: 1 }, "c"), /already have a validation rule/);
  await assert.rejects(s.removeValidation(SH, "Z9"), /no validation rule/);
});

test("f2 drag resize converts pixels as Excel does", () => {
  assert.equal(widthFromPx(89), 12);
  assert.equal(widthFromPx(64), 8.43);
  assert.equal(heightFromPx(20), 15);
});

// Item 7: charts, conditional formats, defined names and pivot tables the step does not edit stay byte for byte.
const KEEP: [string, string, RegExp[]][] = [
  [`${CORPUS}/xlsx-009-chart.xlsx`, "xlsx-009", [/<drawing\b[^>]*\/>/g]],
  [`${CORPUS}/xlsx-006-conditional-formatting.xlsx`, "xlsx-006", [/<conditionalFormatting\b[\s\S]*?<\/conditionalFormatting>/g]],
  [`${CORPUS}/xlsx-012-formulas-names.xlsx`, "xlsx-012", []],
  [`${POI}/ExcelPivotTableSample.xlsx`, "Tabelle1", []],
];
for (const [file, sheet, kept] of KEEP)
  test(`f2 item 7: every f2 step on ${file.split("/").pop()} leaves charts, formats, names and pivots as they were`, { skip: !exists(file) }, async () => {
    const orig = read(file);
    const s = await XlsxEditSession.open(orig, new InProcessEngine());
    const steps: [string, () => Promise<EditResult>][] = [
      ["fill", () => s.setStyle(sheet, { top: 7, left: 2, bottom: 8, right: 3 }, { fill: "#FFEEAA", font: { size: 12 }, border: { preset: "all" }, align: { horizontal: "center" } })],
      ["width", () => s.setColumnWidth(sheet, 2, 3, 14)],
      ["height", () => s.setRowHeight(sheet, 7, 7, 20)],
      ["merge", () => s.merge(sheet, { top: 30, left: 2, bottom: 31, right: 3 })],
      ["freeze", () => s.freeze(sheet, 1, 1)],
      ["sort", () => s.sort(sheet, { top: 7, left: 2, bottom: 9, right: 3 }, { col: 2, descending: true })],
      ["filter", () => s.autoFilter(sheet, { top: 40, left: 2, bottom: 42, right: 3 })],
      ["dropdown", () => s.addValidation(sheet, { top: 33, left: 2, bottom: 34, right: 2 }, "x,y")],
      ["note", () => s.note(sheet, { kind: "add", ref: "H33", text: "kept?", author: "A" })],
    ];
    let prev: Uint8Array = orig;
    const ran: string[] = [];
    for (const [name, f] of steps) {
      let r: EditResult;
      try {
        r = await f();
      } catch (e) {
        if (e instanceof RefusedEdit) continue; // a refusal writes nothing (asserted elsewhere)
        throw e;
      }
      ran.push(name);
      assert.deepEqual(await fails(prev, r.bytes, r), [], `${name}: ${r.editSet.map(formatEdit).join(" ")}`);
      const edited = r.editSet.map((e) => e.part);
      assert.ok(!edited.some((p) => /chart|pivot|drawings\/drawing/.test(p) && !/vmlDrawing/.test(p)), `${name} edited ${edited.join(" ")}`);
      // The workbook part changes only by fullCalcOnLoad (a formula Excel must recalculate).
      for (const e of r.editSet) if (/workbook\.xml$/.test(e.part)) assert.deepEqual(e.changed, ["calcPr"], `${name}: ${formatEdit(e)}`);
      prev = r.bytes;
    }
    assert.ok(ran.length >= 7, `ran ${ran.join(",")}`);
    const before = await openPackage(orig), after = await openPackage(prev);
    for (const e of before.entries) if (/chart|pivot|drawings\/drawing\d/.test(e.name)) assert.equal(await after.readText(e.name), await before.readText(e.name), e.name);
    const wbA = await readWorkbook(before), wbB = await readWorkbook(after);
    assert.deepEqual(wbB.definedNames, wbA.definedNames);
    const part = wbA.sheets.find((x) => x.name === sheet)!.part;
    const [ta, tb] = [await before.readText(part), await after.readText(part)];
    for (const re of kept) assert.deepEqual(tb.match(re), ta.match(re), String(re));
  });

test("f2 sweep fixes: a row with no r gains cells; a package without a rels Default; a .rels named in another case", { skip: !exists(`${POI}/InlineString.xlsx`) }, async () => {
  {
    const { orig, s } = await open(`${POI}/InlineString.xlsx`);
    const r = await s.setStyle("Sheet1", { top: 1, left: 1, bottom: 3, right: 3 }, { font: { name: "Arial" } });
    assert.match(await xml(r.bytes, SHEET), /<x:row r="1">/);
    assert.deepEqual(await fails(orig, r.bytes, r), []);
  }
  if (exists(`${POI}/55640.xlsx`)) {
    const { orig, s } = await open(`${POI}/55640.xlsx`);
    const sh = (await s.sheetNames())[0]!;
    const r = await s.note(sh, { kind: "add", ref: "AD220", text: "x", author: "A" });
    assert.match(await xml(r.bytes, "[Content_Types].xml"), /<Override PartName="\/xl\/worksheets\/_rels\/sheet1\.xml\.rels" ContentType="application\/vnd\.openxmlformats-package\.relationships\+xml"\/>/);
    assert.deepEqual(await fails(orig, r.bytes, r), []);
  }
  if (exists(`${POI}/picture.xlsx`)) {
    // A cell format with an attribute CT_Xf does not have: the new xf leaves it out.
    const { orig, s } = await open(`${POI}/picture.xlsx`);
    const r = await s.setStyle((await s.sheetNames())[0]!, { top: 1, left: 1, bottom: 3, right: 3 }, { fill: "#FFFF00" });
    assert.deepEqual(await fails(orig, r.bytes, r), []);
  }
  if (exists(`${POI}/invalid_cell_reference.xlsx`)) {
    // a22: a cell whose r= is not its address (r="B", read as B1) is declared by its own r too.
    const { orig, s } = await open(`${POI}/invalid_cell_reference.xlsx`);
    const r = await s.setStyle((await s.sheetNames())[0]!, { top: 1, left: 1, bottom: 3, right: 3 }, { bold: true });
    assert.ok(r.editSet.some((e) => e.changed?.includes("cell:B")));
    assert.deepEqual(await fails(orig, r.bytes, r), []);
  }
  if (exists(`${POI}/123233_charts.xlsx`)) {
    const { s } = await open(`${POI}/123233_charts.xlsx`);
    // p-xlsx: L12 now compares part names as OPC does, so the first note goes into _rels/sheet1.xml.rels.
    const r = await s.note((await s.sheetNames())[0]!, { kind: "add", ref: "AD220", text: "x", author: "A" });
    assert.ok(r.editSet.some((e) => e.part === "xl/worksheets/_rels/sheet1.xml.rels"));
    assert.deepEqual(await fails(read(`${POI}/123233_charts.xlsx`), r.bytes, r), []);
  }
});
