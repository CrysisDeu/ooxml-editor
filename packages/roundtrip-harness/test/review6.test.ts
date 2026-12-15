// The sixth independent review (docs/reviews/r6.md), on its own evidence files
// (evidence/bad6, evidence/fa6), read in place from the review folder; skipped
// when it is missing (OOXML_R6_EVIDENCE). Its corpus stays out of the repo.
//
// - bad6: every bad save that is not a documented limit FAILs, the control FAILs,
//   the editor's own save PASSes; B8, Z3, Z4 and Z5 are documented limits
//   (lossless.md, "the edit itself") and PASS, so a fix shows up here.
// - fa6: the review's false-alarm saves PASS with the editor's declarations
//   (L1-L11 here; the L9/L10 ones also with the viewer when OOXML_CHROMIUM is set).
import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import { openPackage } from "@ooxml-editor/opc-patch";
import { checkRoundtrip, parseEdit } from "../src/check.js";
import { openViewer, type Viewer } from "../src/viewer.js";

const E = process.env.OOXML_R6_EVIDENCE ?? new URL("../../../../../ooxml-review-main-6/evidence", import.meta.url).pathname;
const here = fs.existsSync(`${E}/bad6`) && fs.existsSync(`${E}/fa6`);
const skip = here ? false : "review 6 evidence not found (OOXML_R6_EVIDENCE)";
const rd = (p: string) => new Uint8Array(fs.readFileSync(p));

async function fails(o: Uint8Array, s: Uint8Array, declared: string[], viewer?: Viewer): Promise<string[]> {
  const on = new Set((await openPackage(o)).entries.map((e) => e.name)), sn = (await openPackage(s)).entries.map((e) => e.name);
  const rows = await checkRoundtrip(o, s, {
    edits: declared.map(parseEdit), added: sn.filter((x) => !on.has(x)), removed: [...on].filter((x) => !sn.includes(x)),
    reopen: !!viewer, viewer, scratch: viewer ? fs.mkdtempSync((process.env.TMPDIR ?? "/tmp") + "/r6-") : undefined,
  });
  return rows.filter((r) => r.status === "FAIL").map((r) => `${r.id}: ${r.detail.slice(0, 300)}`);
}

// Review 15, finding 4: Z4 (a defined name a row insert does not move) is no longer a limit (oracle-xlsx.ts).
const LIMITS = new Set(["B8", "Z3", "Z5"]);
// The a15 editor declares a paragraph that was only formatted by its rpr: key alone (finding 12).
const NOW: Record<string, string[]> = { B2: ["word/document.xml#w:body{rpr:p:4}"], B3: ["word/document.xml#w:body{rpr:p:4}"] };
interface Case { id: string; expect: string; declared: string[] }
const cases: [string, Case][] = here
  ? (["docx", "pptx", "xlsx"] as const).flatMap((f) => (JSON.parse(fs.readFileSync(`${E}/new-bad-6-${f}.json`, "utf8")) as Case[]).filter((c) => c.declared?.length && fs.existsSync(`${E}/bad6/${c.id}.orig.${f}`)).map((c) => [f, c] as [string, Case]))
  : [];
for (const [f, c] of cases) {
  const short = c.id.split("-")[0]!;
  const decl = NOW[short] ?? c.declared;
  const kind = LIMITS.has(short) ? "limit" : c.expect;
  test(`review 6 ${kind} ${c.id}: ${kind === "limit" ? "passes (documented limit)" : "FAILs"}; the editor's save passes`, { skip }, async () => {
    const o = rd(`${E}/bad6/${c.id}.orig.${f}`);
    if (fs.existsSync(`${E}/bad6/${c.id}.editor.${f}`)) assert.deepEqual(await fails(o, rd(`${E}/bad6/${c.id}.editor.${f}`), decl), [], "the editor's own save");
    const got = await fails(o, rd(`${E}/bad6/${c.id}.${f}`), decl);
    if (kind === "limit") assert.deepEqual(got, [], "a documented limit: if this fails now, update lossless.md and this test");
    else assert.ok(got.length > 0, "every rule passed");
  });
}
test("review 6: the bad saves are all here", { skip }, () => assert.equal(cases.length, 25));

// fa6: [sample, declaration, needs the viewer]
const FA: [string, string, string[], boolean][] = [
  ["docx-enter-in-hyperlink", "docx", ["word/document.xml#w:body{p:0,p:+1}"], false],
  ["docx-indented-join", "docx", ["word/document.xml#w:body{p:0,p:1}"], false],
  ["docx-nested-table-row", "docx", ["word/document.xml#w:body{p:+1,tbl:1/tr:+1}"], false],
  ["pptx-br-deleted-with-text", "pptx", ["ppt/slides/slide1.xml#p:txBody{p:0,p:1}"], false],
  ["pptx-indented-bodyPr", "pptx", ["ppt/slides/slide1.xml#p:txBody{p:0,p:1}"], false],
  ["pptx-repeated-empty-paras", "pptx", ["ppt/slides/slide1.xml#p:txBody{p:0,p:1,p:2}"], false],
  ["pptx-enter-spAutoFit", "pptx", ["ppt/slides/slide1.xml#p:txBody{p:0,p:+1}"], true],
  ["poi-ss__58760.xlsx-edit-a1", "xlsx", ["xl/sharedStrings.xml#sst+", "xl/worksheets/sheet1.xml#sheetData{cell:A1,rowTag:1}"], true],
  ["exceljs__test-issue-771.xlsx-insert-2-rows-at-1", "xlsx", ["xl/workbook.xml#calcPr{calcPr}", "xl/worksheets/sheet1.xml#dataValidation{dv:G1:H1,dv:G3:H3,shift:row:1:2}"], true],
  ["exceljs__1519293514-KRISHNAPATNAM_LINE_UP.xlsx-r6-fill-down", "xlsx", ["xl/worksheets/sheet1.xml#sheetData{cell:B4,cell:B5,cell:B6}"], true],
  ["poi-ss__57798.xlsx-insert-2-rows-at-1", "xlsx", ["xl/worksheets/sheet1.xml#worksheet{cell:A1,cell:A2,cell:A3,cell:A4,cell:B1,cell:B2,cell:B3,cell:B4,cell:D3,cell:D5,dimension,rowTag:1,rowTag:2,rowTag:3,rowTag:4,rowTag:5,shift:row:1:2}", "xl/calcChain.xml#calcChain{cell:B1@1,cell:B2@1,cell:B3@1,cell:B4@1}"], false],
  ["poi-ss__52348.xlsx-sheet-move-last", "xlsx", ["xl/workbook.xml#sheets{sheet:rId1,sheet:rId3}"], false],
];
const sample = (s: string, ext: string, side: "before" | "after") => `${E}/fa6/${s}.${side}.${ext}`;
for (const [s, ext, decl] of FA)
  test(`review 6 false alarm ${s}: passes L1-L11`, { skip }, async () => {
    assert.deepEqual(await fails(rd(sample(s, ext, "before")), rd(sample(s, ext, "after")), decl), []);
  });

const noViewer = !process.env.OOXML_CHROMIUM || !fs.existsSync("/usr/local/bin/soffice") ? "needs OOXML_CHROMIUM and LibreOffice" : false;
test("review 6 false alarms on the viewer rules (L9, L10) pass", { skip: skip || noViewer }, async () => {
  const viewer = await openViewer();
  try {
    for (const [s, ext, decl, view] of FA) if (view) assert.deepEqual(await fails(rd(sample(s, ext, "before")), rd(sample(s, ext, "after")), decl, viewer), [], s);
  } finally {
    await viewer.close();
  }
});

test("review 6 finding 15: the a14 save that copied a w:rPrChange id FAILs", { skip }, async () => {
  const f = await fails(rd(sample("docx-rPrChange-duplicated", "docx", "before")), rd(sample("docx-rPrChange-duplicated", "docx", "after")), ["word/document.xml#w:body{p:20,rpr:p:20}"]);
  assert.ok(f.some((x) => /revision ids used twice/.test(x)), f.join("\n"));
});

test("review 6 finding 2: the a14 sheet add with an undeclared r: prefix FAILs L5", { skip }, async () => {
  const f = await fails(rd(`${E}/fa6/poi-ss__59021.xlsx-sheet-add.before.xlsx`), rd(`${E}/fa6/poi-ss__59021.xlsx-sheet-add.after.xlsx`), ["xl/workbook.xml#x:workbook{sheet:rId2}", "xl/_rels/workbook.xml.rels#Relationships+", "[Content_Types].xml#Types+"]);
  assert.ok(f.some((x) => /^L5 .*undeclared namespace prefix r/.test(x)), f.join("\n"));
});
