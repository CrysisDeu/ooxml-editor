// The eleventh independent review (docs/reviews/r11.md).
//
// Findings 1 and 2 are one class: an old error hides a new one. L13 now validates each changed
// block on its own, against its own complex type (schema-units.ts), and counts its errors by
// path and message with the digits kept; L12 counts its problems too (finding 3) and checks the
// values the schemas leave to strings (finding 4), the mc:Choice copy (finding 5) and shapes on
// the slide (finding 6).
//
// Self-contained: an error at the start of w:body no longer hides one in a later paragraph, the
// mc:Choice copy of a text box is checked, a text node over 10 MB is read. On the review's own
// files (evidence/bad11, evidence/fa11, read in place; skipped when missing, OOXML_R11_EVIDENCE):
// every bad save FAILs, every good save PASSes, the false alarms PASS.
import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import { openPackage } from "@ooxml-editor/opc-patch";
import { checkRoundtrip, parseEdit } from "../src/check.js";
import { partProblems } from "../src/schema-units.js";
import { openViewer, type Viewer } from "../src/viewer.js";
import os from "node:os";

const rd = (p: string) => new Uint8Array(fs.readFileSync(p));
async function fails(o: Uint8Array, s: Uint8Array, declared: string[], viewer?: Viewer): Promise<string[]> {
  const on = new Set((await openPackage(o)).entries.map((e) => e.name)), sn = (await openPackage(s)).entries.map((e) => e.name);
  const rows = await checkRoundtrip(o, s, {
    edits: declared.map(parseEdit), added: sn.filter((x) => !on.has(x)), removed: [...on].filter((x) => !sn.includes(x)),
    reopen: !!viewer, viewer, scratch: viewer ? fs.mkdtempSync((process.env.TMPDIR ?? "/tmp") + "/r11-") : undefined,
  });
  return rows.filter((r) => r.status === "FAIL").map((r) => `${r.id}: ${r.detail.slice(0, 300)}`);
}

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const doc = (body: string, ns = "") => `<w:document ${W}${ns}><w:body>${body}</w:body></w:document>`;
const P = (t: string, rPr = "<w:rPr><w:b/></w:rPr>") => `<w:p><w:r>${rPr}<w:t>${t}</w:t></w:r></w:p>`;
const PBAD = (t: string) => `<w:p><w:r><w:t>${t}</w:t><w:rPr><w:b/></w:rPr></w:r></w:p>`;

test("review 11 finding 1: an error at the start of w:body does not hide one in a later paragraph", () => {
  const old = "<w:sectPr/>"; // w:sectPr belongs at the end: libxml2 stops checking w:body here
  assert.deepEqual(partProblems(doc(old + P("a") + P("b")), doc(old + P("a") + P("b2")), os.tmpdir()), []);
  const got = partProblems(doc(old + P("a") + P("b")), doc(old + P("a") + PBAD("b2")), os.tmpdir())!;
  assert.equal(got.length, 1);
  assert.match(got[0]!, /^r\/rPr: .*not expected/);
});

test("review 11 finding 2: the same message again elsewhere is new; a byte-for-byte copy of an invalid element is not", () => {
  // An old pPr-after-run error in paragraph 0; a new paragraph with the same error is new.
  const PPRLATE = (t: string) => `<w:p><w:r><w:t>${t}</w:t></w:r><w:pPr><w:jc w:val="center"/></w:pPr></w:p>`;
  assert.equal(partProblems(doc(PPRLATE("a") + P("b")), doc(PPRLATE("a") + P("b") + PPRLATE("c")), os.tmpdir())!.length, 1);
  // A run with a bogus underline copied byte for byte into a new paragraph (the editors copy formats): not new.
  const U = '<w:rPr><w:u w:val="wavyheavyish"/></w:rPr>';
  assert.deepEqual(partProblems(doc(P("a", U)), doc(P("a", U) + P("new", U)), os.tmpdir()), []);
  // ... but with another bad value it is.
  assert.ok(partProblems(doc(P("a", U)), doc(P("a", U) + P("new", '<w:rPr><w:u w:val="wavy2"/></w:rPr>')), os.tmpdir())!.length > 0);
});

test("review 11 finding 5: the mc:Choice copy of a text box is checked, not only the mc:Fallback", () => {
  const MC = ' xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"';
  const box = (choice: string, fallback: string) =>
    `<w:p><w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wps:txbx><w:txbxContent>${choice}</w:txbxContent></wps:txbx></w:drawing></mc:Choice><mc:Fallback><w:pict/></mc:Fallback></mc:AlternateContent></w:r></w:p>${fallback}`;
  assert.deepEqual(partProblems(doc(box(P("x"), P("x")), MC), doc(box(P("y"), P("x")), MC), os.tmpdir()), []);
  const got = partProblems(doc(box(P("x"), P("x")), MC), doc(box(PBAD("y"), P("x")), MC), os.tmpdir())!;
  assert.ok(got.some((x) => x.startsWith("(mc:Choice) r/rPr")), got.join("\n"));
});

test("review 11 finding 13: a text node over 10 MB is read (xmllint --huge)", () => {
  const big = "x".repeat(11 * 1024 * 1024);
  assert.deepEqual(partProblems(doc(P(big) + P("a")), doc(P(big) + P("b")), os.tmpdir()), []);
});

const E = process.env.OOXML_R11_EVIDENCE ?? new URL("../../../../../ooxml-review-main-11/evidence", import.meta.url).pathname;
const here = fs.existsSync(`${E}/bad11`) && fs.existsSync(`${E}/fa11`);
const skip = here ? false : "review 11 evidence not found (OOXML_R11_EVIDENCE)";

interface Case { id: string; declared?: string[] }
const cases: Case[] = here
  ? ["new-bad-11-xlsx.json", "new-bad-11-docx.json", "new-bad-11-pptx.json"].flatMap((f) => JSON.parse(fs.readFileSync(`${E}/${f}`, "utf8")) as Case[]).filter((c) => c.declared?.length)
  : [];
/** V1, V2: the review moved the cell and its declaration together, so their good saves do not match the declaration. */
const NO_GOOD = new Set(["V1", "V2"]);
for (const c of cases) {
  const short = c.id.split("-")[0]!, f = c.id.split("-")[1]!;
  test(`review 11 bad save ${c.id}: FAILs; the good save passes`, { skip }, async () => {
    const o = rd(`${E}/bad11/${c.id}.orig.${f}`);
    if (!NO_GOOD.has(short)) assert.deepEqual(await fails(o, rd(`${E}/bad11/${c.id}.good.${f}`), c.declared!), [], "the good save");
    assert.ok((await fails(o, rd(`${E}/bad11/${c.id}.${f}`), c.declared!)).length > 0, "every rule passed");
  });
}
test("review 11: the bad saves are all here", { skip }, () => assert.equal(cases.length, 30));

const fa = (n: string) => rd(`${E}/fa11/${n}`);
test("review 11 finding 7: a line break's own a:rPr is an original property", { skip }, async () => {
  assert.deepEqual(await fails(fa("br-rpr.orig.pptx"), fa("br-rpr.type-end.pptx"), ["ppt/slides/slide1.xml#p:txBody{p:0}"]), []);
});
test("review 11 finding 8: text-box hosts joined, or one split by Enter, pass", { skip }, async () => {
  assert.deepEqual(await fails(fa("host.orig.docx"), fa("host.delete-at-end-join.docx"), ["word/document.xml#w:body{host:0,host:1}"]), []);
  assert.deepEqual(await fails(fa("host.orig.docx"), fa("host.enter-mid-type.docx"), ["word/document.xml#w:body{host:0,p:+1}"]), []);
});
test("review 11 finding 12: a field with an empty result is zero-width, so text typed at it may land on either side", { skip }, async () => {
  // The DOCX editor now types after it at the end of the paragraph (docx-editor para.test.ts);
  // where a caret at that offset is, before or after the field, the save does not say.
  assert.deepEqual(await fails(fa("dropdown.orig.docx"), fa("dropdown.type-end.docx"), ["word/document.xml#w:body{p:4}"]), []);
});

const noViewer = !process.env.OOXML_CHROMIUM || !fs.existsSync("/usr/local/bin/soffice") ? "needs OOXML_CHROMIUM and LibreOffice" : false;
test("review 11 findings 9-11: the viewer false alarms pass with LibreOffice and the viewer", { skip: skip || noViewer, timeout: 900_000 }, async () => {
  const viewer = await openViewer();
  try {
    const X = "docling-project_docling__9186b4-xlsx_07_gap_tolerance_.xlsx-paste-formulas";
    assert.deepEqual(await fails(fa(`${X}.before.xlsx`), fa(`${X}.after.xlsx`), ["xl/worksheets/sheet1.xml#sheetData{cell:F3,cell:F4,cell:G3,cell:G4}"], viewer), [], "#9 centerContinuous");
    assert.deepEqual(await fails(fa("longtable.orig.docx"), fa("longtable.type-start.docx"), ["word/document.xml#w:body{p:586}"], viewer), [], "#10 auto-width table");
    assert.deepEqual(await fails(fa("pagebreaks.orig.docx"), fa("pagebreaks.shift-tab.docx"), ["word/document.xml#w:body{p:3}"], viewer), [], "#11 section break paragraph");
  } finally {
    await viewer.close();
  }
});
