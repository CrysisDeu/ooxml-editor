// XLSX editor changes of the tenth review round (docs/reviews/r10.md, handover a19):
// a column delete that removes the only <col> removes the emptied <cols> too (the schema wants
// one; found by L13 in the a19 sweep, roo numeric-link.xlsx);
// finding 12, a sheet add picks a part name no relationship already points at (tealeg's
// badfile_noWorksheets.xlsx names parts it does not have), and the harness FAILs the save that
// made two sheets share one part; findings 9 and 10, the review's false alarms on its own
// files (evidence/fa10, read in place; skipped when missing, OOXML_R10_EVIDENCE).
import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import { BlobWriter, Uint8ArrayReader, Uint8ArrayWriter, ZipReader, ZipWriter, type FileEntry } from "@zip.js/zip.js";
import { openPackage, type TextEdit } from "@ooxml-editor/opc-patch";
import { checkRoundtrip } from "@ooxml-editor/roundtrip-harness/dist/src/check.js";
import { XlsxEditSession } from "../src/session.js";
import { InProcessEngine, REPO_FIXTURES, read } from "./helpers.js";

async function fails(o: Uint8Array, r: { bytes: Uint8Array; editSet: Parameters<typeof checkRoundtrip>[2]["edits"]; addedParts?: string[]; removedParts?: string[] }): Promise<string[]> {
  const rows = await checkRoundtrip(o, r.bytes, { edits: r.editSet, added: r.addedParts ?? [], removed: r.removedParts ?? [], reopen: false });
  return rows.filter((x) => x.status === "FAIL").map((x) => `${x.id}: ${x.detail}`);
}

/** xlsx-014 with a fourth sheet whose relationship points at a part the package does not have. */
async function dangling(): Promise<Uint8Array> {
  const pkg = await openPackage(read(REPO_FIXTURES + "xlsx-014-sheets-tabs.xlsx"));
  const rels = "xl/_rels/workbook.xml.rels", wb = "xl/workbook.xml";
  const rt = await pkg.readText(rels), at = rt.indexOf("</Relationships>");
  await pkg.editPart(rels, [{ start: at, end: at, insert: '<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet4.xml"/>' }] as TextEdit[]);
  const wt = await pkg.readText(wb), w = wt.indexOf("</sheets>");
  await pkg.editPart(wb, [{ start: w, end: w, insert: '<sheet name="Ghost" sheetId="9" r:id="rId99"/>' }] as TextEdit[]);
  return pkg.save();
}

/** The package with one entry renamed (what the a18 editor wrote: the new sheet on the dangling name). */
async function renamed(bytes: Uint8Array, from: string, to: string): Promise<Uint8Array> {
  const entries = (await new ZipReader(new Uint8ArrayReader(bytes)).getEntries()).filter((e): e is FileEntry => !e.directory);
  const w = new ZipWriter(new BlobWriter());
  for (const e of entries) await w.add(e.filename === from ? to : e.filename, new Uint8ArrayReader(await e.getData(new Uint8ArrayWriter())));
  return new Uint8Array(await (await w.close()).arrayBuffer());
}

test("review 10 finding 12: a sheet add skips a part name a relationship already points at", async () => {
  const orig = await dangling();
  const s = await XlsxEditSession.open(orig, new InProcessEngine());
  try {
    const r = await s.sheetAction({ kind: "add" });
    assert.deepEqual(r.addedParts, ["xl/worksheets/sheet5.xml"]);
    assert.deepEqual(await fails(orig, r), []);
    // The a18 save: the same add on xl/worksheets/sheet4.xml, which Ghost already names.
    const pkg = await openPackage(r.bytes);
    for (const p of ["xl/_rels/workbook.xml.rels", "[Content_Types].xml"]) {
      const t = await pkg.readText(p), i = t.lastIndexOf("sheet5.xml");
      await pkg.editPart(p, [{ start: i, end: i + "sheet5.xml".length, insert: "sheet4.xml" }] as TextEdit[]);
    }
    const bad = await renamed(await pkg.save(), "xl/worksheets/sheet5.xml", "xl/worksheets/sheet4.xml");
    const got = await fails(orig, { ...r, bytes: bad, addedParts: ["xl/worksheets/sheet4.xml"] });
    assert.ok(got.some((x) => /^L12 .*two sheets name one part, xl\/worksheets\/sheet4\.xml/.test(x)), got.join("\n"));
  } finally {
    s.dispose();
  }
});

test("a19 sweep: deleting the only column with a <col> removes the emptied <cols>, and the save passes L13", async () => {
  const pkg = await openPackage(read(REPO_FIXTURES + "xlsx-001-number-formats.xlsx"));
  const t = await pkg.readText("xl/worksheets/sheet1.xml"), a = t.indexOf("<cols>"), b = t.indexOf("</cols>") + "</cols>".length;
  await pkg.editPart("xl/worksheets/sheet1.xml", [{ start: a, end: b, insert: '<cols><col min="1" max="1" width="2" customWidth="1"/></cols>' }] as TextEdit[]);
  const orig = await pkg.save();
  const s = await XlsxEditSession.open(orig, new InProcessEngine());
  try {
    const sh = (await s.sheetNames())[0]!;
    const r = await s.structural({ axis: "col", sheet: sh, at: 1, count: 1, delete: true });
    assert.doesNotMatch(await (await openPackage(r.bytes)).readText("xl/worksheets/sheet1.xml"), /<cols/);
    assert.deepEqual(await fails(orig, r), []);
  } finally {
    s.dispose();
  }
});

const E = process.env.OOXML_R10_EVIDENCE ?? new URL("../../../../../ooxml-review-main-10/evidence", import.meta.url).pathname;
const skip = fs.existsSync(`${E}/fa10`) ? false : "review 10 evidence not found (OOXML_R10_EVIDENCE)";
const fa = (n: string) => new Uint8Array(fs.readFileSync(`${E}/fa10/${n}`));

test("review 10 finding 9: a sheet add to a workbook with no sheets (xmlns:r declared, unused) passes", { skip }, async () => {
  const orig = fa("qax-os_excelize__a1901b-BadWorkbook.xlsx-sheet-add.before.xlsx");
  const s = await XlsxEditSession.open(orig, new InProcessEngine());
  try {
    assert.deepEqual(await fails(orig, await s.sheetAction({ kind: "add" })), []);
  } finally {
    s.dispose();
  }
});

test("review 10 finding 10: a column delete that turns a formula into #REF! (its value had xml:space) passes", { skip }, async () => {
  const orig = fa("ironcalc_IronCalc__08bb0b-CHAR_issue_1663.xlsx-delete-col-1.before.xlsx");
  const s = await XlsxEditSession.open(orig, new InProcessEngine());
  try {
    const sh = (await s.sheetNames())[0]!;
    assert.deepEqual(await fails(orig, await s.structural({ axis: "col", sheet: sh, at: 1, count: 1, delete: true })), []);
  } finally {
    s.dispose();
  }
});
