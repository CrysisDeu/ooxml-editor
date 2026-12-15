import { test } from "node:test";
import assert from "node:assert/strict";
import { openPackage } from "@ooxml-editor/opc-patch";
import { clipWholeRanges } from "../src/clip.js";
import { XlsxEditSession } from "../src/session.js";
import { cachedValue, readWorkbook } from "../src/workbook.js";
import { InProcessEngine, POI, read, exists } from "./helpers.js";

test("clip: whole-column and whole-row arguments of lookups and aggregates are cut", () => {
  const cut = (f: string) => clipWholeRanges(f, 312, 8);
  assert.equal(cut("=VLOOKUP(A4,$D:$E,2,0)"), "=VLOOKUP(A4,$D$1:$E$312,2,0)");
  assert.equal(cut("=VLOOKUP(A4,D:E,2,0)"), "=VLOOKUP(A4,D$1:E$312,2,0)");
  assert.equal(cut("=IFERROR(VLOOKUP(A4, 'My Sheet'!$D:$E ,2,FALSE),\"D:E\")"), "=IFERROR(VLOOKUP(A4, 'My Sheet'!$D$1:$E$312 ,2,FALSE),\"D:E\")");
  assert.equal(cut("=MATCH(A1,Query!A:A,0)+COUNTA(B:B)"), "=MATCH(A1,Query!A$1:A$312,0)+COUNTA(B$1:B$312)");
  assert.equal(cut("=HLOOKUP(A1,$1:$2,2,0)"), "=HLOOKUP(A1,$A$1:$H$2,2,0)");
  assert.equal(cut("=SUMPRODUCT(D:D,E:E)"), "=SUMPRODUCT(D$1:D$312,E$1:E$312)");
  assert.equal(cut("=_xlfn.XLOOKUP(A1,D:D,E:E)"), "=_xlfn.XLOOKUP(A1,D:D,E:E)");
});

test("clip: ranges whose size or empty cells matter are left alone", () => {
  const same = (f: string) => assert.equal(clipWholeRanges(f, 312, 8), f);
  same("=ROWS(D:D)");
  same("=INDEX(E:E,5000)");
  same("=COUNTBLANK(D:D)");
  same("=VLOOKUP(D:D,X1:Y9,2,0)"); // the first argument (it spills) is never cut
  same("=SUMPRODUCT((D:D>1)*E:E)"); // not a whole argument
  same("=MAX(INDEX(D:D,1):D9)");
  same('="VLOOKUP(A1,D:E,2,0)"');
  same("=SUM(D:D)"); // IronCalc is already fast here
});

const VL = `${POI}/VLookupFullColumn.xlsx`;
const b5 = async (bytes: Uint8Array) => {
  const wb = await readWorkbook(await openPackage(bytes));
  return cachedValue(wb.sheets[0]!.cells.get("B5")!, wb.sst);
};

test("POI VLookupFullColumn: whole-column VLOOKUP opens, edits and undoes fast and stays right", { skip: !exists(VL) }, async () => {
  const orig = read(VL);
  const s = await XlsxEditSession.open(orig, new InProcessEngine());
  assert.equal(s.engineProblem, null);
  // Was 60-102 s (IronCalc walked 1,048,576 rows per formula); generous bound against a slow host.
  assert.ok(s.engineOpenMs < 10000, `open took ${s.engineOpenMs} ms`);
  assert.equal(s.untrusted.size, 0);
  const sheet = (await s.sheetNames())[0]!;
  // The edit box and the file keep the whole-column text.
  assert.equal(await s.contentFor(sheet, "B5"), "=VLOOKUP(A5,$D:$E,2,0)");
  // Data past the used area (row 311): the cut grows, B5 finds the new key.
  await s.edit(sheet, "E500", "late");
  const t0 = performance.now();
  const r = await s.edit(sheet, "D500", "KeyNotFound");
  assert.ok(performance.now() - t0 < 5000);
  assert.ok(r.recalculated.includes(`${sheet}!B5`), JSON.stringify(r.recalculated.slice(0, 5)));
  assert.deepEqual(await b5(r.bytes), { type: "text", value: "late" });
  assert.equal(await s.contentFor(sheet, "B5"), "=VLOOKUP(A5,$D:$E,2,0)");
  // A typed whole-column formula is stored as typed.
  const t = await s.edit(sheet, "G2", "=countA(d:d)");
  // D1:D3 and D500.
  const g2 = /<c r="G2"[^>]*>.*?<\/c>/.exec(await (await openPackage(t.bytes)).readText("xl/worksheets/sheet1.xml"))?.[0];
  assert.equal(g2, '<c r="G2"><f>COUNTA(D:D)</f><v>4</v></c>');
  // Undo replays from the file; the third undo returns the original bytes.
  await s.undo();
  await s.undo();
  assert.deepEqual(await b5(s.bytes), { type: "error", value: "#N/A" });
  await s.undo();
  assert.deepEqual(s.bytes, orig);
  // A row insert moves the formulas; they are still whole-column in the engine's readback.
  const ins = await s.structural({ axis: "row", sheet, at: 1, count: 2, delete: false });
  assert.ok(ins.bytes.length > 0);
  assert.equal(await s.contentFor(sheet, "B7"), "=VLOOKUP(A7,$D:$E,2,0)");
});
