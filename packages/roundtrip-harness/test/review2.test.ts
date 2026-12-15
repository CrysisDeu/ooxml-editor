// The 22 bad saves of the second independent review (docs/reviews/r2.md),
// rebuilt from the public fixtures. Each must FAIL, on the rule named.
// D5's original is docx-001 with one run wrapped in a w:ins (the review used a
// generated sample outside the repository).
import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { Uint8ArrayReader, Uint8ArrayWriter, ZipReader, ZipWriter } from "@zip.js/zip.js";
import { openPackage, type TextEdit } from "@ooxml-editor/opc-patch";
import { checkRoundtrip, parseEdit, type CheckOptions } from "../src/check.js";

const FIX = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../../../opc-patch/test/fixtures");
const read = (f: string) => new Uint8Array(fs.readFileSync(path.join(FIX, f)));

const rep = (t: string, from: string, to: string): TextEdit => {
  const i = t.indexOf(from);
  if (i < 0) throw new Error(`not found: ${from}`);
  return { start: i, end: i + from.length, insert: to };
};
const re = (t: string, r: RegExp, to: (m: string) => string): TextEdit => {
  const m = r.exec(t);
  if (!m) throw new Error(`not found: ${r}`);
  return { start: m.index, end: m.index + m[0].length, insert: to(m[0]) };
};
type PerPart = Record<string, (t: string) => TextEdit[]>;
async function apply(bytes: Uint8Array, perPart: PerPart): Promise<Uint8Array> {
  const pkg = await openPackage(bytes);
  for (const [part, fn] of Object.entries(perPart)) await pkg.editPart(part, fn(await pkg.readText(part)));
  return pkg.save();
}
async function drop(bytes: Uint8Array, names: string[]): Promise<Uint8Array> {
  const w = new ZipWriter(new Uint8ArrayWriter(), { dataDescriptor: false });
  for (const e of await new ZipReader(new Uint8ArrayReader(bytes)).getEntries()) {
    if (e.directory || names.includes(e.filename)) continue;
    const raw = await e.getData!(new Uint8ArrayWriter(), { passThrough: true });
    await w.add(e.filename, new Uint8ArrayReader(raw), { passThrough: true, entry: e, uncompressedSize: e.uncompressedSize, crc32: e.signature });
  }
  return w.close();
}

interface Case {
  id: string;
  file: string | (() => Promise<Uint8Array>);
  edit: PerPart;
  decl: string[];
  removed?: string[];
  rule: "L11" | "L12";
  detail?: RegExp;
}
const D66 = "docx-066-cell-clipping.docx", D1 = "docx-001-type-scale.docx", D8 = "docx-008-numbering.docx";
const X12 = "xlsx-012-formulas-names.xlsx", P8 = "pptx-008-placeholders.pptx";
const DOC = "word/document.xml", RELS = "word/_rels/document.xml.rels";
const dropImageRel = (t: string) => [re(t, /<Relationship Id="rId5"[^>]*\/>/, () => "")];
const withIns = async () => apply(read(D1), { [DOC]: (t) => [rep(t, "<w:r><w:t>Type scale</w:t></w:r>", '<w:ins w:id="90" w:author="review" w:date="2026-01-01T00:00:00Z"><w:r><w:t>Type scale</w:t></w:r></w:ins>')] });

const cases: Case[] = [
  // DOCX
  { id: "D1 rPr changed in a declared paragraph", file: D66, edit: { [DOC]: (t) => [rep(t, "A1 line 1 of 3", "A1 line 1 of 3X"), rep(t, '<w:r><w:t xml:space="preserve">A1 line 2, hidden', '<w:r><w:rPr><w:b/><w:color w:val="FF0000"/></w:rPr><w:t xml:space="preserve">A1 line 2, hidden')] }, decl: [`${DOC}#w:p`], rule: "L11", detail: /w:pPr\/w:rPr is not the one/ },
  { id: "D2 commentRangeEnd dropped in a declared paragraph", file: D66, edit: { [DOC]: (t) => [rep(t, "A1 line 3, hidden", "A1 line 3, hiddenX"), rep(t, '<w:commentRangeEnd w:id="0"/>', "")] }, decl: [`${DOC}#w:p`], rule: "L11", detail: /-w:commentRangeEnd w:id=0/ },
  {
    id: "D3 an unrelated paragraph changed, the typed one declared",
    file: D1,
    edit: { [DOC]: (t) => [rep(t, "<w:t>Type scale</w:t>", "<w:t>Type scaleX</w:t>"), rep(t, "Twenty-four point", "Deleted by a bug")] },
    decl: [`${DOC}#w:body{p:1}`],
    rule: "L11",
    detail: /undeclared paragraphs changed/,
  },
  { id: "D4 an existing numbering level rewritten", file: D8, edit: { "word/numbering.xml": (t) => [re(t, /<w:lvlText w:val="[^"]*"\/>/, () => '<w:lvlText w:val="BUG"/>')] }, decl: ["word/numbering.xml#w:numbering"], rule: "L11", detail: /abstractNum:/ },
  { id: "D5 a tracked insertion accepted in a declared paragraph", file: withIns, edit: { [DOC]: (t) => [re(t, /<w:ins [^>]*>/, () => ""), rep(t, "</w:ins>", "")] }, decl: [`${DOC}#w:p`], rule: "L11", detail: /-w:ins w:author=review/ },
  { id: "D6 a relationship to a missing part", file: D66, edit: { [RELS]: (t) => [rep(t, "</Relationships>", '<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/nothere.png"/></Relationships>')] }, decl: [`${RELS}#Relationships{rel:rId99}`], rule: "L12" },
  { id: "D7 image relationship and part removed, still referenced", file: D66, edit: { [RELS]: dropImageRel }, decl: [`${RELS}#Relationships{rel:rId5}`], removed: ["word/media/image1.png"], rule: "L12", detail: /r:embed="rId5"/ },
  {
    id: "D7b the same with a body edit",
    file: D66,
    edit: { [RELS]: dropImageRel, [DOC]: (t) => [re(t, /<w:t(?: [^>]*)?>[^<]{3,}/, (m) => m + "X")] },
    decl: [`${RELS}#Relationships{rel:rId5}`, `${DOC}#w:p`],
    removed: ["word/media/image1.png"],
    rule: "L12",
    detail: /r:embed="rId5"/,
  },
  { id: "D8 the whole document root declared", file: D1, edit: { [DOC]: (t) => [rep(t, "<w:body>", '<w:background w:color="FF0000"/><w:body>')] }, decl: [`${DOC}#w:document`], rule: "L11", detail: /no keys for its children/ },
  { id: "D9 a comment body deleted", file: D66, edit: { "word/comments.xml": (t) => [re(t, /<w:comment [\s\S]*?<\/w:comment>/, () => "")] }, decl: ["word/comments.xml#w:comments"], rule: "L11", detail: /undeclared children changed: -comment:0/ }, // f3: w:comment is keyed (comment:<id>), so the FAIL names it
  // XLSX
  { id: "X1 a neighbour cell changed", file: X12, edit: { "xl/worksheets/sheet1.xml": (t) => [rep(t, '<c r="C7"><v>841</v>', '<c r="C7"><v>842</v>'), rep(t, '<c r="D7"><v>1189</v>', '<c r="D7"><v>1</v>')] }, decl: ["xl/worksheets/sheet1.xml#sheetData{cell:C7}"], rule: "L11" },
  { id: "X2 a neighbour cell changed, the row declared", file: X12, edit: { "xl/worksheets/sheet1.xml": (t) => [rep(t, '<c r="C7"><v>841</v>', '<c r="C7"><v>842</v>'), rep(t, '<c r="D7"><v>1189</v>', '<c r="D7"><v>1</v>')] }, decl: ["xl/worksheets/sheet1.xml#sheetData{row:7}"], rule: "L11" },
  { id: "X2b the same with the row tag declared", file: X12, edit: { "xl/worksheets/sheet1.xml": (t) => [rep(t, '<c r="C7"><v>841</v>', '<c r="C7"><v>842</v>'), rep(t, '<c r="D7"><v>1189</v>', '<c r="D7"><v>1</v>')] }, decl: ["xl/worksheets/sheet1.xml#sheetData{rowTag:7,cell:C7}"], rule: "L11", detail: /cell:D7/ },
  { id: "X3 an old shared string edited, append-only", file: X12, edit: { "xl/sharedStrings.xml": (t) => [rep(t, "<si><t>ISO 216</t></si>", "<si><t>ISO 217</t></si>"), rep(t, "</sst>", "<si><t>new</t></si></sst>")] }, decl: ["xl/sharedStrings.xml#sst+"], rule: "L11" },
  { id: "X4 an old shared string edited, keyed", file: X12, edit: { "xl/sharedStrings.xml": (t) => [rep(t, "<si><t>ISO 216</t></si>", "<si><t>ISO 217</t></si>"), rep(t, "</sst>", "<si><t>new</t></si></sst>"), rep(t, 'count="19" uniqueCount="19"', 'count="20" uniqueCount="20"')] }, decl: ["xl/sharedStrings.xml#sst{si:19}"], rule: "L11" },
  { id: "X5 a relationship to a missing part", file: X12, edit: { "xl/_rels/workbook.xml.rels": (t) => [rep(t, "</Relationships>", '<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet9.xml"/></Relationships>')] }, decl: ["xl/_rels/workbook.xml.rels#Relationships{rel:rId99}"], rule: "L12" },
  { id: "X6 the row height changes with a declared cell", file: X12, edit: { "xl/worksheets/sheet1.xml": (t) => [rep(t, '<row r="3" ht="36" customHeight="1"><c r="B3" s="2" t="s"><v>1</v>', '<row r="3"><c r="B3" s="2" t="s"><v>2</v>')] }, decl: ["xl/worksheets/sheet1.xml#sheetData{cell:B3}"], rule: "L11", detail: /rowTag:3/ },
  { id: "X7 a defined name rewritten under the workbook root", file: X12, edit: { "xl/workbook.xml": (t) => [re(t, /<definedName name="Widths"[^>]*>[^<]*<\/definedName>/, (m) => m.replace(/\$C\$7:\$C\$11/, "$C$7:$C$8"))] }, decl: ["xl/workbook.xml#workbook{calcPr}"], rule: "L11" },
  // PPTX
  { id: "P1 a run's rPr swapped for another existing one", file: P8, edit: { "ppt/slides/slide1.xml": (t) => [rep(t, "<a:t>pptx-008</a:t>", "<a:t>pptx-008X</a:t>"), rep(t, '<a:rPr lang="en-GB" sz="1000"/><a:t>gives neither', '<a:rPr lang="en-GB" sz="4000" b="1"/><a:t>gives neither')] }, decl: ["ppt/slides/slide1.xml#p:txBody{p:0,p:3}"], rule: "L11", detail: /kept runs changed their rPr/ },
  {
    id: "P2 another paragraph deleted in the declared text body",
    file: P8,
    edit: {
      "ppt/slides/slide1.xml": (t) => {
        const s = t.indexOf('<a:p><a:pPr><a:lnSpc><a:spcPts val="1200"/></a:lnSpc></a:pPr><a:r><a:rPr lang="en-GB" sz="1000"/><a:t>gives');
        return [rep(t, "<a:t>pptx-008</a:t>", "<a:t>pptx-008X</a:t>"), { start: s, end: t.indexOf("</a:p>", s) + 6, insert: "" }];
      },
    },
    // What the PPTX editor declares for the typing: the typed paragraph only.
    decl: ["ppt/slides/slide1.xml#p:txBody{p:0}"],
    rule: "L11",
    detail: /undeclared paragraphs changed or gone: p:3/,
  },
  { id: "P3 another shape's text changed", file: P8, edit: { "ppt/slides/slide1.xml": (t) => [rep(t, "Title placeholder,", "Title placeholderX,"), rep(t, "Body placeholder idx 1.", "Body placeholder idx 9.")] }, decl: ["ppt/slides/slide1.xml#p:spTree{shape:3/txBody,shape:3/p:0}"], rule: "L11" },
  { id: "P4 a slide relationship to a missing part", file: P8, edit: { "ppt/slides/_rels/slide1.xml.rels": (t) => [rep(t, "</Relationships>", '<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/none.png"/></Relationships>')] }, decl: ["ppt/slides/_rels/slide1.xml.rels#Relationships{rel:rId9}"], rule: "L12" },
  { id: "P5 a hyperlink r:id with no relationship", file: P8, edit: { "ppt/slides/slide1.xml": (t) => [rep(t, '<a:rPr lang="en-GB"/><a:t>Title placeholder,', '<a:rPr lang="en-GB"><a:hlinkClick r:id="rId77"/></a:rPr><a:t>Title placeholderX,')] }, decl: ["ppt/slides/slide1.xml#p:spTree{shape:3/txBody,shape:3/p:0}"], rule: "L12", detail: /r:id="rId77"/ },
];

for (const c of cases)
  test(`review 2 bad save ${c.id}: ${c.rule} FAIL`, async () => {
    const orig = typeof c.file === "string" ? read(c.file) : await c.file();
    let saved = await apply(orig, c.edit);
    if (c.removed) saved = await drop(saved, c.removed);
    const rows = await checkRoundtrip(orig, saved, { edits: c.decl.map(parseEdit), removed: c.removed, reopen: false } as CheckOptions);
    const r = rows.find((x) => x.id.startsWith(c.rule + " "))!;
    assert.equal(r.status, "FAIL", `${c.rule}: ${r.detail}`);
    if (c.detail) assert.match(r.detail, c.detail);
  });

test("review 2 finding 8: keys with braces parse (ext:{GUID})", () => {
  const e = parseEdit("xl/worksheets/sheet1.xml#worksheet{cell:A14,ext:{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF},cf:S12:S13}");
  assert.equal(e.element, "worksheet");
  assert.deepEqual(e.changed, ["cell:A14", "ext:{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}", "cf:S12:S13"]);
});

test("review 2: the honest versions of those edits still pass L11 and L12", async () => {
  const ok = async (file: string, edit: PerPart, decl: string[]) => {
    const orig = read(file);
    const rows = await checkRoundtrip(orig, await apply(orig, edit), { edits: decl.map(parseEdit), reopen: false } as CheckOptions);
    for (const id of ["L11", "L12"]) {
      const r = rows.find((x) => x.id.startsWith(id + " "))!;
      assert.equal(r.status, "PASS", `${decl.join(" ")} ${id}: ${r.detail}`);
    }
  };
  // DOCX: typing next to a comment keeps its markers; a bold run needs rpr:p:<n>
  await ok(D66, { [DOC]: (t) => [rep(t, "A1 line 3, hidden", "A1 line 3, hiddenX")] }, [`${DOC}#w:p`]);
  const pkg = await openPackage(read(D1));
  const xml = await pkg.readText(DOC);
  const n = [...xml.matchAll(/<w:p>/g)].findIndex((m) => xml.indexOf("Type scale", m.index) < xml.indexOf("</w:p>", m.index));
  const bold = (t: string) => [rep(t, "<w:r><w:t>Type scale</w:t></w:r>", "<w:r><w:t xml:space=\"preserve\">Type </w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>scale</w:t></w:r>")]; // a trailing space needs xml:space (review 7, finding 3)
  await ok(D1, { [DOC]: bold }, [`${DOC}#w:body{p:${n},rpr:p:${n}}`]);
  // Enter: the split paragraph and a new one with copied properties
  await ok(D1, { [DOC]: (t) => [rep(t, "<w:r><w:t>Type scale</w:t></w:r></w:p>", '<w:r><w:t>Type</w:t></w:r></w:p><w:p><w:pPr><w:pStyle w:val="Title"/><w:ind w:right="2409"/></w:pPr><w:r><w:t xml:space="preserve"> scale</w:t></w:r></w:p>')] }, [`${DOC}#w:body{p:${n},p:+1}`]);
  // numbering: a new list definition, declared by its keys
  await ok(D8, { "word/numbering.xml": (t) => [rep(t, '<w:num w:numId="1">', '<w:abstractNum w:abstractNumId="9"><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/><w:lvlText w:val="*"/></w:lvl></w:abstractNum><w:num w:numId="1">'), rep(t, "</w:numbering>", '<w:num w:numId="9"><w:abstractNumId w:val="9"/></w:num></w:numbering>')] }, ["word/numbering.xml#w:numbering{abstractNum:9,num:9}"]);
  // XLSX: a new cell widens the row's spans: rowTag plus the cell
  await ok(X12, { "xl/worksheets/sheet1.xml": (t) => [rep(t, '<c r="C7"><v>841</v>', '<c r="C7"><v>842</v>')] }, ["xl/worksheets/sheet1.xml#sheetData{rowTag:7,cell:C7}"]);
  // PPTX: typing; and a new run that copies its neighbour's rPr
  await ok(P8, { "ppt/slides/slide1.xml": (t) => [rep(t, "<a:t>pptx-008</a:t>", "<a:t>pptx-008X</a:t>")] }, ["ppt/slides/slide1.xml#p:txBody{p:0}"]);
  await ok(P8, { "ppt/slides/slide1.xml": (t) => [rep(t, '<a:r><a:rPr lang="en-GB" sz="1000"/><a:t>gives neither', '<a:r><a:rPr lang="en-GB" sz="1000"/><a:t>new </a:t></a:r><a:r><a:rPr lang="en-GB" sz="1000"/><a:t>gives neither')] }, ["ppt/slides/slide1.xml#p:txBody{p:3}"]);
});

test("paragraph alignment is Myers' diff: a repeated paragraph does not shift the rest", async () => {
  const { align } = await import("../src/align.js");
  const r = align(["A", "E", "B", "E", "C"], ["A2", "E", "E", "B", "E", "C"]);
  // every original but A has a partner; one E and A2 are the only saved items without one
  assert.equal(r.pairs.length, 4);
  assert.deepEqual(r.hunks.flatMap((h) => h.o), [0]);
  assert.equal(r.hunks.flatMap((h) => h.s).length, 2);
});

test("c6 R7: tbl:<t>/tr:+<k> lets a table gain rows shaped like its last row", async () => {
  const f = "docx-003-table-iso-216.docx";
  const addRow = (change: (row: string) => string) => (t: string) => {
    const end = t.indexOf("</w:tbl>");
    const start = Math.max(t.lastIndexOf("<w:tr>", end), t.lastIndexOf("<w:tr ", end));
    const row = t.slice(start, end).replace(/<w:t>[^<]*<\/w:t>/g, "<w:t>x</w:t>");
    return [{ start: end, end, insert: change(row) }];
  };
  const run = async (edit: PerPart, decl: string) => {
    const orig = read(f);
    const rows = await checkRoundtrip(orig, await apply(orig, edit), { edits: [parseEdit(decl)], reopen: false } as CheckOptions);
    return rows.find((x) => x.id.startsWith("L11 "))!;
  };
  assert.equal((await run({ [DOC]: addRow((r) => r) }, `${DOC}#w:body{p:+4,tbl:0/tr:+1}`)).status, "PASS");
  assert.equal((await run({ [DOC]: addRow((r) => r) }, `${DOC}#w:body{p:+4}`)).status, "FAIL", "a row needs its key");
  const tall = await run({ [DOC]: addRow((r) => r.replace(/w:val="240"/, 'w:val="999"')) }, `${DOC}#w:body{p:+4,tbl:0/tr:+1}`);
  assert.equal(tall.status, "FAIL");
  assert.match(tall.detail, /not shaped like the last row/);
});

test("c6 R9: a declared list definition may only move its level indents; a declared w:num must be new", async () => {
  const check = async (edit: PerPart, decl: string) => {
    const orig = read(D8);
    const rows = await checkRoundtrip(orig, await apply(orig, edit), { edits: [parseEdit(decl)], reopen: false } as CheckOptions);
    return rows.find((x) => x.id.startsWith("L11 "))!;
  };
  const N = "word/numbering.xml";
  const moved = (t: string) => [rep(t, '<w:ind w:left="2409" w:hanging="2409"/>', '<w:ind w:left="2769" w:hanging="2409"/>')];
  assert.equal((await check({ [N]: moved }, `${N}#w:numbering{abstractNum:0}`)).status, "PASS");
  const glyph = (t: string) => [...moved(t), rep(t, '<w:lvlText w:val="%1."/>', '<w:lvlText w:val="BUG"/>')];
  assert.match((await check({ [N]: glyph }, `${N}#w:numbering{abstractNum:0}`)).detail, /abstractNum:0: changed more than its level indents/);
  const num = (t: string) => [rep(t, '<w:num w:numId="1"><w:abstractNumId w:val="0"/>', '<w:num w:numId="1"><w:abstractNumId w:val="1"/>')];
  assert.match((await check({ [N]: num }, `${N}#w:numbering{num:1}`)).detail, /num:1: an existing w:num changed/);
});
