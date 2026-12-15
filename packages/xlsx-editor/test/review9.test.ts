// XLSX editor changes of the ninth review round (docs/reviews/r9.md, handover a18):
// a defined name already broken on a sheet ('Sheet'!#REF!, POI 51963) follows that sheet's
// rename like any other reference, and so does an unquoted name with non-ASCII punctuation
// (both found by review 9's finding 5 rule in the a18 sweep).
import { test } from "node:test";
import assert from "node:assert/strict";
import { openPackage, type TextEdit } from "@ooxml-editor/opc-patch";
import { checkRoundtrip, formatEdit, parseEdit } from "@ooxml-editor/roundtrip-harness/dist/src/check.js";
import { XlsxEditSession } from "../src/session.js";
import { retargetSheet } from "../src/refs.js";
import { InProcessEngine, REPO_FIXTURES, read } from "./helpers.js";

test("a18: retargetSheet renames a sheet in front of #REF!, not inside strings or other sheets", () => {
  assert.equal(retargetSheet("'xlsx-012'!#REF!,'xlsx-012'!$3:$3", "xlsx-012", "Data r"), "'Data r'!#REF!,'Data r'!$3:$3");
  assert.equal(retargetSheet('Other!#REF!&"xlsx012!#REF!"', "xlsx012", "New"), 'Other!#REF!&"xlsx012!#REF!"');
  assert.equal(retargetSheet("Sheet1!#REF!", "Sheet1", null), "#REF!");
  // POI unicodeSheetName.xlsx: an unquoted name with U+30FB (found by the a18 sweep).
  assert.equal(retargetSheet("Sheet\u30fb1!$A$1:$A$9", "Sheet\u30fb1", "Sheet\u30fb1 r"), "'Sheet\u30fb1 r'!$A$1:$A$9");
});

test("a18: a rename keeps a broken defined name on its sheet, and the save passes", async () => {
  const pkg = await openPackage(read(REPO_FIXTURES + "xlsx-012-formulas-names.xlsx"));
  const t = await pkg.readText("xl/workbook.xml");
  const at = t.indexOf("</definedNames>");
  await pkg.editPart("xl/workbook.xml", [{ start: at, end: at, insert: "<definedName name=\"Broken\">'xlsx-012'!#REF!</definedName>" }] as TextEdit[]);
  const orig = await pkg.save();
  const s = await XlsxEditSession.open(orig, new InProcessEngine());
  try {
    const r = await s.sheetAction({ kind: "rename", sheet: "xlsx-012", to: "Data r" });
    assert.match(await (await openPackage(r.bytes)).readText("xl/workbook.xml"), /<definedName name="Broken">'Data r'!#REF!<\/definedName>/);
    const rows = await checkRoundtrip(orig, r.bytes, { edits: r.editSet.map(formatEdit).map(parseEdit), reopen: false });
    assert.deepEqual(rows.filter((x) => x.status === "FAIL").map((x) => `${x.id}: ${x.detail}`), []);
  } finally {
    s.dispose();
  }
});
