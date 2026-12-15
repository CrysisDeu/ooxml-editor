// The XLSX editor bugs of the seventh independent review (docs/reviews/r7.md):
// - finding 10: a styles part with no <fonts> (calamine) refuses bold with a reason,
//   instead of throwing a TypeError;
// - finding 5: renaming a sheet rewrites the pivot cache that reads it, wherever the
//   writer put the cache (ClosedXML: /pivotCache/ at the package root), and the save
//   passes; the a15 save that did not (evidence/fa7, read in place and skipped when
//   it is missing) FAILs L12.
import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import { openPackage, type TextEdit } from "@ooxml-editor/opc-patch";
import { checkRoundtrip, formatEdit, parseEdit } from "@ooxml-editor/roundtrip-harness/dist/src/check.js";
import { RefusedEdit, XlsxEditSession } from "../src/session.js";
import { InProcessEngine, REPO_FIXTURES, read } from "./helpers.js";

async function mutate(bytes: Uint8Array, part: string, to: (t: string) => string): Promise<Uint8Array> {
  const pkg = await openPackage(bytes);
  const t = await pkg.readText(part);
  await pkg.editPart(part, [{ start: 0, end: t.length, insert: to(t) }] as TextEdit[]);
  return pkg.save();
}

test("review 7 finding 10: no <fonts> refuses bold and italic with a reason; a number format still works", async () => {
  const bytes = await mutate(read(REPO_FIXTURES + "xlsx-001-number-formats.xlsx"), "xl/styles.xml", (t) => t.replace(/<fonts\b[\s\S]*?<\/fonts>/, "").replace(/\sfontId="\d+"/g, ""));
  const s = await XlsxEditSession.open(bytes, new InProcessEngine());
  try {
    const sh = (await s.sheetNames())[0]!;
    await assert.rejects(s.setStyle(sh, { top: 1, left: 1, bottom: 1, right: 1 }, { bold: true }), (e: unknown) => e instanceof RefusedEdit && /no fonts/.test((e as Error).message));
    await assert.rejects(s.setStyle(sh, { top: 1, left: 1, bottom: 1, right: 1 }, { italic: true }), RefusedEdit);
    const r = await s.setStyle(sh, { top: 1, left: 1, bottom: 1, right: 1 }, { format: "percent" });
    assert.ok(r.bytes.length > 0);
  } finally {
    s.dispose();
  }
});

const E = process.env.OOXML_R7_EVIDENCE ?? new URL("../../../../../ooxml-review-main-7/evidence", import.meta.url).pathname;
const SAMPLE = `${E}/fa7/closedxml__Add_one_column_and_two_values.xlsx-sheet-rename`;
const skip = fs.existsSync(`${SAMPLE}.before.xlsx`) ? false : "review 7 evidence not found (OOXML_R7_EVIDENCE)";

test("review 7 finding 5: a rename rewrites a root-level pivot cache's sheet name and passes", { skip }, async () => {
  const orig = read(`${SAMPLE}.before.xlsx`);
  const s = await XlsxEditSession.open(orig, new InProcessEngine());
  try {
    const sh = (await s.sheetNames())[0]!;
    const r = await s.sheetAction({ kind: "rename", sheet: sh, to: `${sh} r` });
    const pc = await (await openPackage(r.bytes)).readText("pivotCache/pivotCacheDefinition1.xml");
    assert.match(pc, new RegExp(`sheet="${sh} r"`));
    const rows = await checkRoundtrip(orig, r.bytes, { edits: r.editSet.map(formatEdit).map(parseEdit), added: r.addedParts ?? [], removed: r.removedParts ?? [], reopen: false });
    assert.deepEqual(rows.filter((x) => x.status === "FAIL").map((x) => `${x.id}: ${x.detail}`), []);
  } finally {
    s.dispose();
  }
});

test("review 7 finding 5: the a15 rename that left the pivot cache on the old name FAILs L12", { skip }, async () => {
  const rows = await checkRoundtrip(read(`${SAMPLE}.before.xlsx`), read(`${SAMPLE}.after.xlsx`), { edits: ["xl/workbook.xml#x:sheet{sheet:rId2}", "docProps/app.xml#ap:TitlesOfParts{TitlesOfParts}"].map(parseEdit), reopen: false });
  const l12 = rows.find((x) => x.id.startsWith("L12"))!;
  assert.equal(l12.status, "FAIL", l12.detail);
  assert.match(l12.detail, /pivot cache reads a sheet the workbook does not have/);
});
