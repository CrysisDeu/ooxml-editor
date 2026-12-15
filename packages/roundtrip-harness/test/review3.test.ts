// The 26 bad saves of the third independent review (docs/reviews/r3.md),
// rebuilt from the public fixtures exactly as the review built them
// (evidence/new-bad.mjs). 19 are bad saves, 6 are controls; every one must FAIL.
// Declarations are what the editors write for the user's intended edit.
import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { indexXml, openPackage, type TextEdit, type XmlElementSpan } from "@ooxml-editor/opc-patch";
import { checkRoundtrip, parseEdit, type CheckOptions } from "../src/check.js";

const FIX = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../../../opc-patch/test/fixtures");
const rd = (f: string) => new Uint8Array(fs.readFileSync(path.join(FIX, f)));
type Texts = Record<string, string>;
type PerPart = Record<string, (t: string) => TextEdit[]>;
const rep = (t: string, from: string, to: string, nth = 0): TextEdit => {
  let i = -1;
  for (let k = 0; k <= nth; k++) {
    i = t.indexOf(from, i + 1);
    if (i < 0) throw new Error("not found: " + from.slice(0, 80));
  }
  return { start: i, end: i + from.length, insert: to };
};
async function build(bytes: Uint8Array, perPart: PerPart): Promise<{ saved: Uint8Array; o: Texts }> {
  const pkg = await openPackage(bytes);
  const o: Texts = {};
  for (const [part, fn] of Object.entries(perPart)) {
    const t = await pkg.readText(part);
    o[part] = t;
    await pkg.editPart(part, fn(t));
  }
  return { saved: await pkg.save(), o };
}
/** Leaf w:p of a whole part, document order, as text. */
function leafParas(t: string): string[] {
  const idx = indexXml(t);
  const ps = idx.elements.filter((e) => e.name === "w:p");
  return ps.filter((p) => !ps.some((q) => q !== p && q.start > p.start && q.end < p.end)).map((p) => t.slice(p.start, p.end));
}
function paraOf(t: string, needle: string): number {
  const i = leafParas(t).findIndex((p) => p.includes(needle));
  if (i < 0) throw new Error("no paragraph with " + needle);
  return i;
}

interface Case {
  id: string;
  base: string;
  pre: PerPart | null;
  bad: PerPart;
  decl: (o: Texts) => string[];
}
const cases: Case[] = [];
const C = (id: string, base: string, pre: PerPart | null, bad: PerPart, decl: (o: Texts) => string[]) => cases.push({ id, base, pre, bad, decl });

const D1 = "docx-001-type-scale.docx", D3 = "docx-003-table-iso-216.docx", D8 = "docx-008-numbering.docx", D9 = "docx-009-headers-footers.docx";
const DOC = "word/document.xml", NUM = "word/numbering.xml";
const body = (keys: string[]) => `${DOC}#w:body{${keys.join(",")}}`;

// N1 rpr rule: typing in a bold paragraph while the run loses its w:rPr entirely (bold gone). Nothing to compare.
C("N1-docx-run-rPr-dropped", D1, null, { [DOC]: (t: string) => [rep(t, "<w:r><w:rPr><w:b/></w:rPr><w:t>Title: 24 pt", "<w:r><w:t>XTitle: 24 pt")] },
  (o: Texts) => [body([`p:${paraOf(o[DOC]!, "Title: 24 pt")}`])]);
// N2 ppr rule: typing while the paragraph loses its w:pPr (Title style gone).
C("N2-docx-paragraph-pPr-dropped", D1, null, { [DOC]: (t: string) => [rep(t, '<w:p><w:pPr><w:pStyle w:val="Title"/></w:pPr><w:r><w:t>Twenty-four point', "<w:p><w:r><w:t>XTwenty-four point")] },
  (o: Texts) => [body([`p:${paraOf(o[DOC]!, "Twenty-four point")}`])]);
// N3 rpr:p:<n> (B pressed) allows ANY rPr: the run gets w:vanish (hidden text) instead of w:b.
C("N3-docx-rpr-key-allows-hidden-text", D1, null, { [DOC]: (t: string) => [rep(t, "<w:r><w:t>Verify: sizes", "<w:r><w:rPr><w:vanish/></w:rPr><w:t>Verify: sizes")] },
  (o: Texts) => { const n = paraOf(o[DOC]!, "Verify: sizes"); return [body([`p:${n}`, `rpr:p:${n}`])]; });
// N4 rpr:p:<n> on one paragraph excuses the NEXT paragraph's rPr too (same Myers hunk): p:2 bold (declared),
// p:3 typing only (no rpr key), but p:3's bold run is made hidden.
C("N4-docx-rpr-key-leaks-to-adjacent-paragraph", D1, null, {
  [DOC]: (t: string) => [rep(t, "<w:r><w:t>Verify: sizes", "<w:r><w:rPr><w:b/></w:rPr><w:t>Verify: sizes"), rep(t, "<w:r><w:rPr><w:b/></w:rPr><w:t>Title: 24 pt", "<w:r><w:rPr><w:vanish/></w:rPr><w:t>XTitle: 24 pt")],
}, (o: Texts) => { const n = paraOf(o[DOC]!, "Verify: sizes"); return [body([`p:${n}`, `p:${n + 1}`, `rpr:p:${n}`])]; });
// N4c control: same, without the bold on p:2 and without the rpr key: must FAIL.
C("N4c-docx-control-hidden-text-no-rpr-key", D1, null, {
  [DOC]: (t: string) => [rep(t, "<w:r><w:rPr><w:b/></w:rPr><w:t>Title: 24 pt", "<w:r><w:rPr><w:vanish/></w:rPr><w:t>XTitle: 24 pt")],
}, (o: Texts) => [body([`p:${paraOf(o[DOC]!, "Title: 24 pt")}`])]);
// N5 ppr:p:<n> (Tab on a list item) allows ANY pPr: level change plus centred and a page break before.
C("N5-docx-ppr-key-allows-any-pPr", D8, null, {
  [DOC]: (t: string) => { const m = /<w:pPr>(<w:pStyle [^>]*\/>)?<w:numPr><w:ilvl w:val="0"\/>/.exec(t); return [{ start: m!.index, end: m!.index + m![0].length, insert: m![0].replace("<w:pPr>", "<w:pPr><w:pageBreakBefore/><w:jc w:val=\"center\"/>").replace('w:val="0"', 'w:val="1"') }]; },
}, (o: Texts) => { const t = o[DOC]!; const m = /<w:pPr>(<w:pStyle [^>]*\/>)?<w:numPr><w:ilvl w:val="0"\/>/.exec(t); const ps = leafParas(t); const n = ps.findIndex((p: string) => p.includes(m![0])); return [body([`p:${n}`, `ppr:p:${n}`])]; });
// N6 tracked formatting change silently rejected: w:rPr with w:rPrChange becomes its old inner w:rPr (a "copy").
C("N6-docx-rPrChange-rejected", D1,
  { [DOC]: (t: string) => [rep(t, "<w:rPr><w:b/></w:rPr><w:t>docx-001", '<w:rPr><w:b/><w:rPrChange w:id="90" w:author="R" w:date="2026-01-01T00:00:00Z"><w:rPr/></w:rPrChange></w:rPr><w:t>docx-001')] },
  { [DOC]: (t: string) => [rep(t, '<w:rPr><w:b/><w:rPrChange w:id="90" w:author="R" w:date="2026-01-01T00:00:00Z"><w:rPr/></w:rPrChange></w:rPr><w:t>docx-001', "<w:rPr/><w:t>docx-001X")] },
  (): string[] => [body(["p:0"])]);
// N7 footer: typing in the footer while the PAGE field (w:fldSimple) becomes static text "1".
C("N7-docx-fldSimple-flattened-in-footer", D9, null, { "word/footer1.xml": (t: string) => [rep(t, "Running foot:", "XRunning foot:"), rep(t, '<w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>', "<w:r><w:t>1</w:t></w:r>")] },
  (): string[] => ["word/footer1.xml#w:ftr{p:0}"]);
// N7b footer: NUMPAGES field instruction rewritten to PAGE (fldChar count unchanged).
C("N7b-docx-field-instruction-rewritten", D9, null, { "word/footer1.xml": (t: string) => [rep(t, "Running foot:", "XRunning foot:"), rep(t, " NUMPAGES ", " PAGE ")] },
  (): string[] => ["word/footer1.xml#w:ftr{p:0}"]);
// N8 hyperlink unwrapped in a declared paragraph (link lost, its relationship left unused).
C("N8-docx-hyperlink-unwrapped", D1, {
  [DOC]: (t: string) => [rep(t, '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">', '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'), rep(t, "<w:r><w:t>Twenty-four point</w:t></w:r>", '<w:hyperlink r:id="rId99"><w:r><w:t>Twenty-four point</w:t></w:r></w:hyperlink>')],
  "word/_rels/document.xml.rels": (t: string) => [rep(t, "</Relationships>", '<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/" TargetMode="External"/></Relationships>')],
}, { [DOC]: (t: string) => [rep(t, '<w:hyperlink r:id="rId99"><w:r><w:t>Twenty-four point</w:t></w:r></w:hyperlink>', "<w:r><w:t>XTwenty-four point</w:t></w:r>")] },
  (o: Texts) => [body([`p:${paraOf(o[DOC]!, "Twenty-four point")}`])]);
// helpers for docx-003's single table
const rowsOf = (t: string) => { const idx = indexXml(t); const tbl = idx.elements.find((e) => e.name === "w:tbl"); return idx.children(tbl!).filter((c) => c.name === "w:tr"); };
const emptyRow = (t: string, tr: XmlElementSpan) => t.slice(tr.start, tr.end).replace(/<w:p>(<w:pPr>[\s\S]*?<\/w:pPr>)?[\s\S]*?<\/w:p>/g, (_m: string, ppr?: string) => `<w:p>${ppr ?? ""}</w:p>`);
const parasIn = (t: string, tr: XmlElementSpan) => { const idx = indexXml(t); const all = idx.elements.filter((e) => e.name === "w:p"); return all.map((p, i) => [p, i] as const).filter(([p]) => p.start > tr.start && p.end < tr.end).map(([, i]) => i); };
// N9 R7: typing in row 3 (declared), then a bug drops row 3 and Tab adds a row at the end: the row count matches tbl:0/tr:+1.
C("N9-docx-row-deleted-hidden-by-added-row", D3, null, {
  [DOC]: (t: string) => { const rs = rowsOf(t), last = rs[rs.length - 1]!; return [{ start: rs[3]!.start, end: rs[3]!.end, insert: "" }, { start: last.end, end: last.end, insert: emptyRow(t, last) }]; },
}, (o: Texts) => { const rs = rowsOf(o[DOC]!); return [body([...parasIn(o[DOC]!, rs[3]!).map((i) => `p:${i}`), `p:+${parasIn(o[DOC]!, rs[3]!).length}`, "tbl:0/tr:+1"])]; });
// N9b R7: same, but the bug adds TWO rows, so the count matches the editor's real declaration after typing in
// every cell of row 3 and one Tab in the last cell: {p:<row 3>, p:+4, tbl:0/tr:+1}. Row 3 (and its tcPr) is gone.
C("N9b-docx-row-deleted-two-rows-added", D3, null, {
  [DOC]: (t: string) => { const rs = rowsOf(t), last = rs[rs.length - 1]!; return [{ start: rs[3]!.start, end: rs[3]!.end, insert: "" }, { start: last.end, end: last.end, insert: emptyRow(t, last) + emptyRow(t, last) }]; },
}, (o: Texts) => { const rs = rowsOf(o[DOC]!); return [body([...parasIn(o[DOC]!, rs[3]!).map((i) => `p:${i}`), `p:+${parasIn(o[DOC]!, rs[3]!).length}`, "tbl:0/tr:+1"])]; });
// N10 R7: the "added at the end" row is inserted after the header row instead (declared exactly as Tab in the last cell).
C("N10-docx-added-row-in-the-middle", D3, null, {
  [DOC]: (t: string) => { const rs = rowsOf(t), last = rs[rs.length - 1]!; return [{ start: rs[1]!.end, end: rs[1]!.end, insert: emptyRow(t, last) }]; },
}, (o: Texts) => { const rs = rowsOf(o[DOC]!); return [body([`p:+${parasIn(o[DOC]!, rs[rs.length - 1]!).length}`, "tbl:0/tr:+1"])]; });
// N11 R9: declared abstractNum:1 (list moved) but the whole definition is deleted; w:num 2 now points nowhere.
C("N11-docx-abstractNum-deleted", D8, null, { [NUM]: (t: string) => { const m = /<w:abstractNum w:abstractNumId="1">[\s\S]*?<\/w:abstractNum>/.exec(t); return [{ start: m!.index, end: m!.index + m![0].length, insert: "" }]; } },
  (): string[] => [`${NUM}#w:numbering{abstractNum:1}`]);
// N12 R9: declared as the List button does ({abstractNum:N,num:M} new) but an EXISTING w:num is deleted.
C("N12-docx-existing-num-deleted", D8, null, { [NUM]: (t: string) => [rep(t, '<w:num w:numId="3"><w:abstractNumId w:val="0"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="5"/></w:lvlOverride></w:num>', "")] },
  (): string[] => [`${NUM}#w:numbering{num:3}`]);
// N13 R9 control: list start number changed under a declared abstractNum (not an indent): must FAIL.
C("N13-docx-control-list-start-changed", D8, null, { [NUM]: (t: string) => [rep(t, '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/>', '<w:lvl w:ilvl="0"><w:start w:val="7"/><w:numFmt w:val="decimal"/>')] },
  (): string[] => [`${NUM}#w:numbering{abstractNum:0}`]);
// N14 Myers control: two identical non-empty paragraphs; p:4 declared, but the copy (p:6) is the one changed: must FAIL.
C("N14-docx-control-duplicate-paragraph-wrong-one-changed", D1,
  { [DOC]: (t: string) => { const p = '<w:p><w:pPr><w:pStyle w:val="Title"/></w:pPr><w:r><w:t>Twenty-four point</w:t></w:r></w:p>'; const i = t.indexOf(p) + p.length; const j = t.indexOf("</w:p>", i) + 6; return [{ start: j, end: j, insert: p }]; } },
  { [DOC]: (t: string) => [rep(t, "Twenty-four point", "Twenty-four pointX", 1)] }, (): string[] => [body(["p:4"])]);
// N15 op-log vs Myers: two identical EMPTY paragraphs; p:<a> declared, text typed into p:<a+1>.
C("N15-docx-text-in-the-other-empty-paragraph", D1,
  { [DOC]: (t: string) => { const i = t.indexOf("<w:p>", t.indexOf("Twenty-four point")); return [{ start: i, end: i, insert: "<w:p><w:pPr><w:pStyle w:val=\"Caption\"/></w:pPr></w:p><w:p><w:pPr><w:pStyle w:val=\"Caption\"/></w:pPr></w:p>" }]; } },
  { [DOC]: (t: string) => { const e = '<w:p><w:pPr><w:pStyle w:val="Caption"/></w:pPr></w:p>'; const i = t.indexOf(e) + e.length; return [{ start: i, end: i + e.length, insert: '<w:p><w:pPr><w:pStyle w:val="Caption"/></w:pPr><w:r><w:t>typed here</w:t></w:r></w:p>' }]; } },
  (o: Texts) => [body([`p:${leafParas(o[DOC]!).indexOf('<w:p><w:pPr><w:pStyle w:val="Caption"/></w:pPr></w:p>')}`])]);

// ---------------- XLSX ----------------
const X12 = "xlsx-012-formulas-names.xlsx", X3 = "xlsx-003-merged-cells-widths.xlsx", S1 = "xl/worksheets/sheet1.xml";
// X-N1 rowTag shallow: cell D7 (undeclared, bytes unchanged) is moved into row 8, keeping r="D7".
C("XN1-xlsx-undeclared-cell-moved-to-another-row", X12, null, {
  [S1]: (t: string) => [rep(t, '<c r="C7"><v>841</v></c><c r="D7"><v>1189</v></c>', '<c r="C7"><v>842</v></c>'), rep(t, '<c r="C8"><v>594</v></c>', '<c r="C8"><v>595</v></c><c r="D7"><v>1189</v></c>')],
}, (): string[] => [`${S1}#sheetData{rowTag:7,rowTag:8,cell:C7,cell:C8}`]);
// X-N2 shallow cols: two col entries swap order (cols declared, col:3 width changed).
C("XN2-xlsx-cols-reordered", X3, null, {
  [S1]: (t: string) => [rep(t, '<col min="2" max="2" width="6" customWidth="1"/><col min="3" max="3" width="12" customWidth="1"/>', '<col min="3" max="3" width="13" customWidth="1"/><col min="2" max="2" width="6" customWidth="1"/>')],
}, (): string[] => [`${S1}#worksheet{cols,col:3}`]);
// X-N3 keys: cells without r (valid: r is optional) are not keyed, so rowTag:7 covers them; formula of G7 changed, cached value kept.
C("XN3-xlsx-r-less-cells-under-rowTag", X12,
  { [S1]: (t: string) => [rep(t, '<row r="7"><c r="B7" t="s"><v>8</v></c><c r="C7"><v>841</v></c><c r="D7"><v>1189</v></c><c r="F7" t="s"><v>9</v></c><c r="G7" s="5">', '<row r="7"><c t="s"><v>8</v></c><c><v>841</v></c><c><v>1189</v></c><c r="F7" t="s"><v>9</v></c><c s="5">')] },
  { [S1]: (t: string) => [rep(t, "<f>SQRT(2)</f>", "<f>SQRT(3)</f>"), rep(t, '<row r="7">', '<row r="7" ht="15">')] },
  (): string[] => [`${S1}#sheetData{rowTag:7}`]);

// ---------------- PPTX ----------------
const P8 = "pptx-008-placeholders.pptx", SL = "ppt/slides/slide1.xml";
// P-N1 edited run takes the rPr of the run in the NEXT paragraph (40 pt bold) - a "neighbour".
C("PN1-pptx-edited-run-takes-next-paragraph-rPr", P8, null, { [SL]: (t: string) => [rep(t, '<a:rPr lang="en-GB" sz="1000" b="1"/><a:t>pptx-008</a:t>', '<a:rPr lang="en-GB" sz="4000" b="1"/><a:t>pptx-008X</a:t>')] },
  (): string[] => [`${SL}#p:txBody{p:0}`]);
// P-N2 typing in a level-1 body paragraph while its a:pPr lvl="1" is dropped (indent level lost).
C("PN2-pptx-paragraph-pPr-dropped", P8, null, { [SL]: (t: string) => [rep(t, '<a:p><a:pPr lvl="1"/><a:r><a:rPr lang="en-GB"/><a:t>Level 1:', '<a:p><a:r><a:rPr lang="en-GB"/><a:t>XLevel 1:')] },
  (): string[] => [`${SL}#p:spTree{shape:4/txBody,shape:4/p:2}`]);
// P-N3 control: declared p:0, a new paragraph also inserted without p:+1: must FAIL.
C("PN3-pptx-control-undeclared-new-paragraph", P8, null, { [SL]: (t: string) => [rep(t, "<a:t>pptx-008</a:t></a:r></a:p>", '<a:t>pptx-008X</a:t></a:r></a:p><a:p><a:r><a:rPr lang="en-GB" sz="1000" b="1"/><a:t>extra</a:t></a:r></a:p>')] },
  (): string[] => [`${SL}#p:txBody{p:0}`]);
// P-N4 run dropped: a whole run (with text) vanishes from a declared paragraph's neighbour? No: from the declared
// paragraph itself while another run is typed in - legit by design. Instead: a:endParaRPr of the declared paragraph
// replaced by another paragraph's end mark size (empty placeholder formatting).
C("PN4-pptx-body-bodyPr-changed-control", P8, null, { [SL]: (t: string) => [rep(t, "<a:t>pptx-008</a:t>", "<a:t>pptx-008X</a:t>"), rep(t, 'anchor="t"><a:noAutofit/>', 'anchor="b"><a:noAutofit/>')] },
  (): string[] => [`${SL}#p:txBody{p:0}`]);


const CONTROLS = new Set(["N4c", "N9", "N13", "N14", "PN3", "PN4"]);
for (const c of cases)
  test(`review 3 ${CONTROLS.has(c.id.split("-")[0]!) ? "control" : "bad save"} ${c.id}: FAILs`, async () => {
    let orig: Uint8Array = rd(c.base);
    if (c.pre) orig = (await build(orig, c.pre)).saved;
    const b = await build(orig, c.bad);
    const decl = c.decl(b.o);
    const rows = await checkRoundtrip(orig, b.saved, { edits: decl.map(parseEdit), reopen: false } as CheckOptions);
    const fails = rows.filter((r) => r.status === "FAIL");
    assert.ok(fails.length > 0, `${decl.join(" ")}: every rule passed`);
    if (process.env.REVIEW3_SHOW) console.log(c.id, fails.map((r) => `${r.id}: ${r.detail.slice(0, 200)}`).join(" | "));
  });

// The review's summary counts 26 (20 bad, 6 controls); its evidence script and
// new-bad.json hold 25 (19 bad, 6 controls, N9 counted on both sides).
test("review 3: all 25 cases of evidence/new-bad.mjs, 6 of them controls", () => {
  assert.equal(cases.length, 25);
  assert.equal(cases.filter((c) => CONTROLS.has(c.id.split("-")[0]!)).length, 6);
});
