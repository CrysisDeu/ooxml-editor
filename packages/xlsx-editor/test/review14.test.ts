// XLSX editor checks of the fourteenth review round (docs/reviews/r14.md): finding 2, the review's
// false alarms on a filtered sheet (Excel does not filter again after an edit or a row insert, so
// a shown row may stop matching the filter), and the controls that must stay PASS (another column,
// a row delete, a scrolled frozen pane); findings 5 and 6, a new note is the declared text and
// author on the declared cell, and a row insert moves the merges. Real session edits on
// xlsx-012, checked with the editor's own declaration, as evidence/fa14.mjs does them.
import { test } from "node:test";
import assert from "node:assert/strict";
import { openPackage } from "@ooxml-editor/opc-patch";
import { checkRoundtrip } from "@ooxml-editor/roundtrip-harness/dist/src/check.js";
import { XlsxEditSession, type EditResult } from "../src/session.js";
import { InProcessEngine, REPO_FIXTURES, read } from "./helpers.js";

const SH = "xlsx-012", SHEET = "xl/worksheets/sheet1.xml";
const F012 = read(REPO_FIXTURES + "xlsx-012-formulas-names.xlsx");
const session = (b: Uint8Array) => XlsxEditSession.open(b, new InProcessEngine());
async function fails(o: Uint8Array, r: EditResult): Promise<string[]> {
  const rows = await checkRoundtrip(o, r.bytes, { edits: r.editSet, added: r.addedParts ?? [], removed: r.removedParts ?? [], reopen: false, scratch: process.env.TMPDIR ?? "/tmp" });
  return rows.filter((x) => x.status === "FAIL").map((x) => `${x.id}: ${x.detail.slice(0, 300)}`);
}

/** xlsx-012 with an autoFilter on B6:D11, column B filtered to its first two values; and the rows it shows. */
async function filtered(): Promise<{ bytes: Uint8Array; shown: number[] }> {
  const s = await session(F012);
  await s.autoFilter(SH, { top: 6, left: 2, bottom: 11, right: 4 });
  const vals = await s.filterValues(SH, 2);
  const bytes = (await s.filterColumn(SH, 2, vals.slice(0, 2))).bytes;
  s.dispose();
  const t = await (await openPackage(bytes)).readText(SHEET);
  const shown = [...t.matchAll(/<row r="(\d+)"(?![^>]*hidden)[^>]*>/g)].map((m) => Number(m[1])).filter((n) => n >= 7 && n <= 11);
  assert.ok(/hidden="1"/.test(t) && shown.length, "the filter hides some rows and shows some");
  return { bytes, shown };
}

test("review 14, finding 2: edits on a filtered sheet are not held to the filter (FA1-FA4)", { timeout: 120_000 }, async () => {
  const f = await filtered();
  const cases: [string, (s: XlsxEditSession) => Promise<EditResult>][] = [
    ["FA1 a new value in the filtered column", (s) => s.edit(SH, `B${f.shown[0]}`, "zz")],
    ["FA2 a value in another column", (s) => s.edit(SH, `D${f.shown[0]}`, "zz")],
    ["FA3 a row inserted in the range", (s) => s.structural({ axis: "row", sheet: SH, at: 8, count: 1, delete: false })],
    ["FA4 a shown row deleted", (s) => s.structural({ axis: "row", sheet: SH, at: f.shown[0]!, count: 1, delete: true })],
  ];
  for (const [what, op] of cases) {
    const s = await session(f.bytes);
    try {
      assert.deepEqual(await fails(f.bytes, await op(s)), [], what);
    } finally {
      s.dispose();
    }
  }
});

test("review 14, findings 5 and 6: a note and a row insert under a merge PASS with the editor's declaration", { timeout: 120_000 }, async () => {
  const s = await session(F012);
  try {
    const n = await s.note(SH, { kind: "add", ref: "H5", text: "check the 2026 totals", author: "Ann" });
    assert.deepEqual(await fails(F012, n), [], "new note");
    assert.ok(n.editSet.some((e) => JSON.stringify(e).includes("note:H5")), "the note's text and author are declared");
    const m = await s.merge(SH, { top: 30, left: 2, bottom: 31, right: 3 });
    const r = await s.structural({ axis: "row", sheet: SH, at: 2, count: 1, delete: false });
    assert.deepEqual(await fails(m.bytes, r), [], "row insert above a merge");
    assert.match(await (await openPackage(r.bytes)).readText(SHEET), /<mergeCell ref="B31:C32"\/>/, "the merge moved down one row");
  } finally {
    s.dispose();
  }
});
