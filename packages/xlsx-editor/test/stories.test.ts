// s1: tests for user stories in docs/stories/xlsx.md that the editor supports and no other test
// checked. Each test is named by its story id.
import { test } from "node:test";
import assert from "node:assert/strict";
import { openPackage } from "@ooxml-editor/opc-patch";
import { checkRoundtrip } from "@ooxml-editor/roundtrip-harness/dist/src/check.js";
import { XlsxEditSession } from "../src/session.js";
import { readWorkbook, cachedValue } from "../src/workbook.js";
import { InProcessEngine, CORPUS, read, exists } from "./helpers.js";

const F012 = `${CORPUS}/xlsx-012-formulas-names.xlsx`;

test("X-05 Delete clears C7: value gone, style kept, SUM recalculated, lossless", { skip: !exists(F012) }, async () => {
  const orig = read(F012);
  const s = await XlsxEditSession.open(orig, new InProcessEngine());
  const wb0 = await readWorkbook(await openPackage(orig));
  const c0 = wb0.sheets[0]!.cells.get("C7")!;
  assert.equal(cachedValue(c0, wb0.sst).type, "number");
  const g9 = cachedValue(wb0.sheets[0]!.cells.get("G9")!, wb0.sst).value as number;
  // The grid's Delete key commits "" (ui.ts); the session is the same call.
  const r = await s.edit("xlsx-012", "C7", "");
  const wb = await readWorkbook(await openPackage(r.bytes));
  const c = wb.sheets[0]!.cells.get("C7");
  assert.equal(c ? cachedValue(c, wb.sst).type : "empty", "empty", "the value is gone");
  const sheet = await (await openPackage(r.bytes)).readText("xl/worksheets/sheet1.xml");
  const s0 = /<c r="C7"( s="\d+")?/.exec(await (await openPackage(orig)).readText("xl/worksheets/sheet1.xml"))![1] ?? "";
  assert.match(sheet, new RegExp(`<c r="C7"${s0}(/>|></c>)`), "the cell keeps its format, no value");
  assert.ok(r.recalculated.includes("xlsx-012!G9"), r.recalculated.join(" "));
  const g9now = cachedValue(wb.sheets[0]!.cells.get("G9")!, wb.sst).value as number;
  assert.equal(g9now, g9 - (cachedValue(c0, wb0.sst).value as number), "SUM(Widths) lost C7's value");
  const rows = await checkRoundtrip(orig, r.bytes, { edits: r.editSet, reopen: false });
  assert.deepEqual(rows.filter((x) => x.status === "FAIL"), []);
  assert.deepEqual(await s.undo(), orig);
  s.dispose();
});
