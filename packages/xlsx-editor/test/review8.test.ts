// The XLSX editor bug of the eighth independent review (docs/reviews/r8.md), finding 13:
// a sheet with a cell past XFD (LibreOffice's too-many-cols-rows.xlsx has XFE1) refuses
// row and column inserts and deletes with a reason, instead of writing a wrong address.
import { test } from "node:test";
import assert from "node:assert/strict";
import { openPackage, type TextEdit } from "@ooxml-editor/opc-patch";
import { RefusedEdit, XlsxEditSession } from "../src/session.js";
import { InProcessEngine, REPO_FIXTURES, read } from "./helpers.js";

test("review 8 finding 13: a cell past XFD refuses row and column operations; editing still works", async () => {
  const pkg = await openPackage(read(REPO_FIXTURES + "xlsx-001-number-formats.xlsx"));
  const ws = "xl/worksheets/sheet1.xml";
  const t = await pkg.readText(ws);
  const row = /<row\b[^>]*\br="2"[^>]*>/.exec(t)!;
  const end = t.indexOf("</row>", row.index);
  await pkg.editPart(ws, [{ start: end, end, insert: '<c r="XFE2"><v>1</v></c>' }] as TextEdit[]);
  const s = await XlsxEditSession.open(await pkg.save(), new InProcessEngine());
  try {
    const sh = (await s.sheetNames())[0]!;
    for (const op of [{ axis: "col", at: 1, count: 1, delete: true }, { axis: "row", at: 2, count: 1, delete: false }] as const)
      await assert.rejects(s.structural({ ...op, sheet: sh }), (e: unknown) => e instanceof RefusedEdit && /past the last column or row \(XFE2\)/.test((e as Error).message));
    assert.ok((await s.edit(sh, "B2", "42")).bytes.length > 0);
  } finally {
    s.dispose();
  }
});
