// The XLSX cases of the fifth independent review (docs/reviews/r5.md): the
// editor's own save, then mutated as evidence/new-bad-5.mjs does, checked with
// the editor's own declaration. Bad saves and controls must FAIL, the editor's
// own saves must PASS, and the ordinary edits the review found false alarms on
// must PASS. K1 and K2 are documented limits (docs/lossless.md): they PASS, and
// the tests say so, so a fix shows up as a test to update.
import { test } from "node:test";
import assert from "node:assert/strict";
import { openPackage, type TextEdit } from "@ooxml-editor/opc-patch";
import { checkRoundtrip, formatEdit, parseEdit } from "@ooxml-editor/roundtrip-harness/dist/src/check.js";
import { RefusedEdit, XlsxEditSession, type EditResult } from "../src/session.js";
import { addRemoveEntries } from "../src/package-io.js";
import { Uint8ArrayReader, Uint8ArrayWriter, ZipReader, ZipWriter, type FileEntry } from "@zip.js/zip.js";
import { InProcessEngine, POI, REPO_FIXTURES, exists, read } from "./helpers.js";

const S1 = "xl/worksheets/sheet1.xml";
const WB = "xl/workbook.xml";
type Step = (s: XlsxEditSession, sh: string) => Promise<EditResult>;
const rep = (t: string, from: string, to: string): TextEdit => {
  const i = t.indexOf(from);
  if (i < 0) throw new Error("not found: " + from.slice(0, 80));
  return { start: i, end: i + from.length, insert: to };
};
const at = (t: string, re: RegExp) => {
  const m = re.exec(t);
  if (!m) throw new Error("no match " + re);
  return m;
};
const swap = (m: RegExpExecArray, to: string): TextEdit[] => [{ start: m.index, end: m.index + m[0].length, insert: to }];
async function sess(bytes: Uint8Array, step: Step) {
  const s = await XlsxEditSession.open(bytes, new InProcessEngine());
  try {
    return await step(s, (await s.sheetNames())[0]!);
  } finally {
    s.dispose();
  }
}
async function mutate(bytes: Uint8Array, part: string, fn: (t: string) => TextEdit[]): Promise<Uint8Array> {
  const pkg = await openPackage(bytes);
  await pkg.editPart(part, fn(await pkg.readText(part)));
  return pkg.save();
}
async function fails(orig: Uint8Array, saved: Uint8Array, r: EditResult): Promise<string[]> {
  const rows = await checkRoundtrip(orig, saved, { edits: r.editSet.map(formatEdit).map(parseEdit), added: r.addedParts ?? [], removed: r.removedParts ?? [], reopen: false });
  return rows.filter((x) => x.status === "FAIL").map((x) => `${x.id}: ${x.detail.slice(0, 240)}`);
}
const fx = (f: string) => () => read(REPO_FIXTURES + f);
const x12 = fx("xlsx-012-formulas-names.xlsx");
const spans = fx("xlsx-012-spans.xlsx");
const row = (at: number, del = false): Step => (s, sh) => s.structural({ axis: "row", sheet: sh, at, count: 1, delete: del });
const col = (at: number, del = false): Step => (s, sh) => s.structural({ axis: "col", sheet: sh, at, count: 1, delete: del });
const edit = (ref: string, v: string): Step => (s, sh) => s.edit(sh, ref, v);
const add: Step = (s) => s.sheetAction({ kind: "add" });
const shared = () =>
  mutate(x12(), S1, (t) => [
    rep(t, '<c r="G7" s="5"><f>SQRT(2)</f><v>1.4142135623730951</v></c>', '<c r="G7" s="5"><f t="shared" ref="G7:G8" si="0">C7*2</f><v>1682</v></c>'),
    rep(t, '<c r="G8" s="5"><f>PI()</f><v>3.141592653589793</v></c>', '<c r="G8" s="5"><f t="shared" si="0"/><v>1188</v></c>'),
  ]);
const lastSheet = (t: string) => [...t.matchAll(/<sheet [^>]*\/>/g)].pop()!;

const cases: { id: string; kind: "bad" | "control" | "limit"; orig: () => Promise<Uint8Array> | Uint8Array; step: Step; part?: string; bad: (t: string) => TextEdit[] }[] = [
  { id: "Y1 row insert: a cell nobody typed in the new row", kind: "bad", orig: x12, step: row(8), bad: (t) => { const m = /<row r="8"[^>]*>/.exec(t); return m ? [{ start: m.index + m[0].length, end: m.index + m[0].length, insert: '<c r="C8"><v>777</v></c>' }] : [rep(t, '<row r="9"', '<row r="8"><c r="C8"><v>777</v></c></row><row r="9"')]; } },
  { id: "Y2 row insert: a moved cell inside the wrong row element", kind: "bad", orig: x12, step: row(8), bad: (t) => { const c = at(t, /<c r="C10"[^>]*>[\s\S]*?<\/c>/)[0]; const u = t.replace(c, ""); const j = u.indexOf('<c r="D11"'); return [{ start: 0, end: t.length, insert: u.slice(0, j) + c + u.slice(j) }]; } },
  { id: "Y3 col insert on rows with spans: a row also hidden", kind: "bad", orig: spans, step: col(2), bad: (t) => { const m = at(t, /<row r="3"[^>]*>/); return swap(m, m[0].replace("<row ", '<row hidden="1" ')); } },
  { id: "Y4 row insert: the moved conditional format's dxfId changed", kind: "bad", orig: fx("xlsx-006-conditional-formatting.xlsx"), step: row(3), bad: (t) => [rep(t, 'dxfId="0" priority="1"', 'dxfId="2" priority="1"')] },
  { id: "Y5 row insert: the moved rule's operator flipped", kind: "bad", orig: fx("xlsx-006-conditional-formatting.xlsx"), step: row(3), bad: (t) => [rep(t, 'operator="greaterThan"', 'operator="lessThan"')] },
  { id: "Y6 row insert: a moved merge gets another range", kind: "control", orig: fx("xlsx-003-merged-cells-widths.xlsx"), step: row(9), bad: (t) => swap(at(t, /<mergeCell ref="B12:D12"\/>/), '<mergeCell ref="B12:F12"/>') },
  { id: "Y7 shared formula: the master's ref shrunk", kind: "bad", orig: shared, step: edit("C7", "842"), bad: (t) => [rep(t, 'ref="G7:G8" si="0"', 'ref="G7" si="0"')] },
  { id: "Y8 shared formula: a second master for the same si", kind: "bad", orig: shared, step: edit("C7", "842"), bad: (t) => swap(at(t, /<c r="G11"[^>]*>[\s\S]*?<\/c>/), '<c r="G11" s="5"><f t="shared" ref="G11:G12" si="0">C11*2</f><v>420</v></c>') },
  { id: "Y9 col insert: the dimension set to a bogus range", kind: "bad", orig: () => mutate(x12(), S1, (t) => [rep(t, "<sheetViews>", '<dimension ref="B2:G12"/><sheetViews>')]), step: col(4), bad: (t) => swap(at(t, /<dimension ref="[^"]*"\/>/), '<dimension ref="A1:XFD1048576"/>') },
  { id: "Y10 sheet add: the new sheetId duplicates sheet 1's", kind: "bad", orig: fx("xlsx-014-sheets-tabs.xlsx"), step: add, part: WB, bad: (t) => { const m = lastSheet(t); return [{ start: m.index!, end: m.index! + m[0].length, insert: m[0].replace(/sheetId="\d+"/, 'sheetId="1"') }]; } },
  { id: "Y11 sheet add: the new name duplicates one ignoring case", kind: "bad", orig: fx("xlsx-014-sheets-tabs.xlsx"), step: add, part: WB, bad: (t) => { const m = lastSheet(t); return [{ start: m.index!, end: m.index! + m[0].length, insert: m[0].replace(/name="[^"]*"/, 'name="TAB COLOUR"') }]; } },
  { id: "Y12 row insert: a moved cell's style changed", kind: "control", orig: x12, step: row(8), bad: (t) => swap(at(t, /<c r="G9" s="5">/), '<c r="G9" s="6">') },
  // Review 16, finding 9 (r17): no longer a limit; an insert keeps the moved formulas' cached values (oracle-xlsx.ts).
  { id: "K1 row insert: a moved formula's cached value", kind: "bad", orig: x12, step: row(8), bad: (t) => { const m = at(t, /(<c r="G10"[^>]*><f>[^<]*<\/f><v>)([^<]*)(<\/v>)/); return swap(m, m[1] + "12345" + m[3]); } },
  // Review 15, finding 4: no longer a limit; the row op's own shifter predicts the moved formula (oracle-xlsx.ts).
  { id: "K2 row insert: a moved formula's text", kind: "bad", orig: x12, step: row(8), bad: (t) => [rep(t, "<f>SUM(Widths)</f>", "<f>SUM(C1:C2)</f>")] },
];

for (const c of cases)
  test(`review 5 ${c.kind} ${c.id}: ${c.kind === "limit" ? "passes (known limit)" : "FAILs"}`, async () => {
    const orig = await c.orig();
    const r = await sess(orig, c.step);
    assert.deepEqual(await fails(orig, r.bytes, r), [], "the editor's own save passes");
    const f = await fails(orig, await mutate(r.bytes, c.part ?? S1, c.bad), r);
    if (c.kind === "limit") assert.deepEqual(f, [], "a known limit: if this now fails, update docs/lossless.md and this test");
    else assert.ok(f.length > 0, `${r.editSet.map(formatEdit).join(" ")}: every rule passed`);
  });

// Findings 1 and 9-11, 13: ordinary edits the review found false alarms on.
const emptySst = () =>
  mutate(x12(), S1, (t) => [{ start: 0, end: t.length, insert: t.replace(/<c r="[A-Z]+\d+"(?: s="\d+")? t="s"><v>\d+<\/v><\/c>/g, "") }]).then((b) =>
    mutate(b, "xl/sharedStrings.xml", (t) => [{ start: 0, end: t.length, insert: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="0" uniqueCount="0"/>' }]),
  );
const moveLast: Step = async (s) => { const n = await s.sheetNames(); return s.sheetAction({ kind: "move", sheet: n[0]!, to: n.length - 1 }); };
const deleteLast: Step = async (s) => { const n = await s.sheetNames(); return s.sheetAction({ kind: "delete", sheet: n[n.length - 1]! }); };
const rename: Step = (s, sh) => s.sheetAction({ kind: "rename", sheet: sh, to: sh + " r" });
const passing: [string, () => Promise<Uint8Array> | Uint8Array, Step][] = [
  ["spans: new cell H7 past the spans", spans, edit("H7", "5")],
  ["spans: new cell E7 inside the spans", spans, edit("E7", "5")],
  ["spans: bold A2:I2", spans, (s, sh) => s.setStyle(sh, { top: 2, left: 1, bottom: 2, right: 9 }, { bold: true })],
  ["spans: edit C7", spans, edit("C7", "842")],
  ["spans: insert col 2", spans, col(2)],
  ["spans: delete col 1", spans, col(1, true)],
  ["spans: insert row 3", spans, row(3)],
  ["xlsx-014: move the first sheet last (workbookView)", fx("xlsx-014-sheets-tabs.xlsx"), moveLast],
  ["xlsx-014: delete the last sheet (workbookView)", fx("xlsx-014-sheets-tabs.xlsx"), deleteLast],
  ["xlsx-009: rename the sheet a chart reads (c:f)", fx("xlsx-009-chart.xlsx"), rename],
  ["xlsx-018: rename the sheet a chart reads (c:f)", fx("xlsx-018-category-labels.xlsx"), rename],
  ["xlsx-020: rename the sheet a chart reads (c:f)", fx("xlsx-020-line-secondary-category-axis.xlsx"), rename],
  ["empty <sst/>: the first string", emptySst, edit("A1", "Head")],
];
for (const [name, orig, step] of passing)
  test(`review 5 false alarm: ${name} passes`, async () => {
    const o = await orig();
    const r = await sess(o, step);
    assert.ok(r.editSet.length, "something was declared");
    assert.deepEqual(await fails(o, r.bytes, r), []);
  });

test("review 5 false alarm: rename keeps chart c:f keyed (chartRef:)", async () => {
  const r = await sess(fx("xlsx-009-chart.xlsx")(), rename);
  assert.ok(r.editSet.some((e) => e.changed?.some((k) => k.startsWith("chartRef:"))), r.editSet.map(formatEdit).join(" "));
});

// Finding 15: POI 60255 has ZIP directory entries (xl/chartsheets/); the chart scan read the directory as a part
// and threw "no part xl/chartsheets/". Directories are skipped now; a "no part" error left anywhere in a
// row/column or sheet op still becomes a RefusedEdit with a reason (session.ts).
async function withDir(bytes: Uint8Array, dir: string): Promise<Uint8Array> {
  const entries = await new ZipReader(new Uint8ArrayReader(bytes)).getEntries();
  const w = new ZipWriter(new Uint8ArrayWriter(), { zip64: false, dataDescriptor: false, extendedTimestamp: false });
  await w.add(dir, undefined, { directory: true });
  for (const e of entries) if (!e.directory) await w.add(e.filename, new Uint8ArrayReader(await (e as FileEntry).getData(new Uint8ArrayWriter())));
  return w.close();
}
test("review 5 finding 15: a ZIP directory entry is not read as a part", async () => {
  const o = await withDir(x12(), "xl/chartsheets/");
  const r = await sess(o, row(8));
  assert.deepEqual(await fails(o, r.bytes, r), []);
});
test("review 5 finding 15: POI 60255 row and column ops do not throw", { skip: !exists(POI + "/60255_extra_drawingparts.xlsx") }, async () => {
  const b = read(POI + "/60255_extra_drawingparts.xlsx");
  for (const step of [row(2), row(2, true), col(2), col(1, true)])
    await sess(b, step).catch((e: Error) => assert.ok(e instanceof RefusedEdit || e.name === "CannotMove", String(e)));
});

// Found by the permanent sweep (scripts/sweep.mjs) on POI 123233_charts.xlsx: the package names its first sheet
// xl/worksheets/Sheet1.xml, and adding a sheet wrote xl/worksheets/sheet1.xml next to it. OPC part names ignore
// case, so the viewer refused the file. The new part must be new ignoring case.
test("sweep: a new sheet's part name is unique ignoring case", async () => {
  const base = fx("xlsx-014-sheets-tabs.xlsx")();
  const o = await addRemoveEntries(base, [{ name: "xl/worksheets/SHEET4.xml", text: "<x/>" }], []);
  const r = await sess(o, add);
  const added = r.addedParts ?? [];
  assert.ok(added.length, "a part was added");
  for (const a of added) assert.ok(!/^xl\/worksheets\/sheet4\.xml$/i.test(a), a);
  await assert.rejects(addRemoveEntries(base, [{ name: "XL/WORKSHEETS/SHEET1.XML", text: "<x/>" }], []), /exists/);
});
