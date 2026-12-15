// The DOCX and PPTX bad saves of the fourth independent review
// (docs/reviews/r4.md), rebuilt from the public fixtures as evidence/new-bad-4.mjs
// builds them, with the declarations the editors write. Bad saves and controls
// must FAIL; the cases of finding 12 (run-level origin, not built) are listed
// as known limits in docs/lossless.md and checked to still PASS here, so a
// later fix shows up. The XLSX cases are in packages/xlsx-editor/test/review4.test.ts.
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
  expect: string;
  base: string;
  pre: PerPart | null;
  bad: PerPart;
  decl: (o: Texts) => string[];
}
const cases: Case[] = [];
const C = (id: string, expect: string, base: string, pre: PerPart | null, bad: PerPart, decl: (o: Texts) => string[]) => cases.push({ id, expect, base, pre, bad, decl });
const D1 = "docx-001-type-scale.docx", D3 = "docx-003-table-iso-216.docx", D8 = "docx-008-numbering.docx", D9 = "docx-009-headers-footers.docx", D66 = "docx-066-cell-clipping.docx", D81 = "docx-081-float-page-foot.docx";
const DOC = "word/document.xml", NUM = "word/numbering.xml";
const body = (keys: string[]) => `${DOC}#w:body{${keys.join(",")}}`;
const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const withR = (t: string): TextEdit[] => [rep(t, `<w:document xmlns:w="${W}">`, `<w:document xmlns:w="${W}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">`)];

// ---------- DOCX ----------
// R1 cross-paragraph delete p:2..p:4 (decl {p:2,p:3,p:4}); the joined run takes p:3's bold (block has 3 originals -> pool is all of them).
C("R1-docx-join-takes-bold-of-deleted-paragraph", "bad", D1, null, {
  [DOC]: (t: string) => { const a = t.indexOf("<w:p>", t.indexOf("Type scale")); const b = t.indexOf("</w:p>", t.indexOf("Twenty-four point")) + 6; const ppr = /<w:pPr>[\s\S]*?<\/w:pPr>/.exec(t.slice(a))![0]; return [{ start: a, end: b, insert: `<w:p>${ppr}<w:r><w:rPr><w:b/></w:rPr><w:t>Verif</w:t></w:r><w:r><w:t>nty-four point</w:t></w:r></w:p>` }]; },
}, (o: Texts) => [body(["p:2", "p:3", "p:4"])]);
// R2 control: typing in p:2 and p:3 (equal counts pair in order); bold swapped between them: must FAIL.
C("R2-docx-control-bold-swapped-between-typed-paragraphs", "control", D1, null, {
  [DOC]: (t: string) => [rep(t, "<w:r><w:t>Verify: sizes", "<w:r><w:rPr><w:b/></w:rPr><w:t>XVerify: sizes"), rep(t, "<w:r><w:rPr><w:b/></w:rPr><w:t>Title: 24 pt", "<w:r><w:t>XTitle: 24 pt")],
}, (o: Texts) => [body(["p:2", "p:3"])]);
// R3 Tab on list item p:5 (decl {p:5,ppr:p:5}); numPr points to numId 99, which does not exist.
C("R3-docx-ppr-key-dangling-numId", "bad", D8, null, {
  [DOC]: (t: string) => { const ps = leafParas(t); const p = ps[5]!; const i = t.indexOf(p); const q = p.replace(/<w:numPr>[\s\S]*?<\/w:numPr>/, '<w:numPr><w:ilvl w:val="1"/><w:numId w:val="99"/></w:numPr>'); return [{ start: i, end: i + p.length, insert: q }]; },
}, (): string[] => [body(["p:5", "ppr:p:5"])]);
// R4 List button on p:0 (decl {p:0,ppr:p:0} + numbering{num:4}): the new w:num points to abstractNum 42 (missing).
C("R4-docx-new-num-points-to-missing-abstractNum", "bad", D8, null, {
  [DOC]: (t: string) => { const p = leafParas(t)[0]!; const i = t.indexOf(p); return [{ start: i, end: i + p.length, insert: p.replace(/<w:pPr>/, '<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="4"/></w:numPr>') }]; },
  [NUM]: (t: string) => [rep(t, "</w:numbering>", '<w:num w:numId="4"><w:abstractNumId w:val="42"/></w:num></w:numbering>')],
}, (): string[] => [body(["p:0", "ppr:p:0"]), `${NUM}#w:numbering{num:4}`]);
// R5 typing at the end of p:4 in a NEW run that takes the paragraph mark's format (hidden red), constructed original.
C("R5-docx-typed-run-takes-hidden-mark-format", "bad", D1,
  { [DOC]: (t: string) => [rep(t, '<w:p><w:pPr><w:pStyle w:val="Title"/></w:pPr><w:r><w:t>Twenty-four point', '<w:p><w:pPr><w:pStyle w:val="Title"/><w:rPr><w:vanish/><w:color w:val="FF0000"/></w:rPr></w:pPr><w:r><w:t>Twenty-four point')] },
  { [DOC]: (t: string) => [rep(t, "<w:t>Twenty-four point</w:t></w:r>", '<w:t>Twenty-four point</w:t></w:r><w:r><w:rPr><w:vanish/><w:color w:val="FF0000"/></w:rPr><w:t xml:space="preserve"> typed</w:t></w:r>')] },
  (o: Texts) => [body([`p:${paraOf(o[DOC]!, "Twenty-four point")}`])]);
// R6 comment range collapsed: typing in the commented paragraph of docx-066, commentRangeEnd moved next to its start.
C("R6-docx-comment-range-collapsed", "bad", D66, null, {
  [DOC]: (t: string) => { const s = t.indexOf('<w:commentRangeStart w:id="0"/>'); const e = t.indexOf('<w:commentRangeEnd w:id="0"/>'); const seg = t.slice(s, e + '<w:commentRangeEnd w:id="0"/>'.length); return [{ start: s, end: s + seg.length, insert: '<w:commentRangeStart w:id="0"/><w:commentRangeEnd w:id="0"/>' + seg.slice('<w:commentRangeStart w:id="0"/>'.length, -'<w:commentRangeEnd w:id="0"/>'.length).replace("A1 line 2, hidden", "XA1 line 2, hidden") }]; },
}, (o: Texts) => [body([`p:${paraOf(o[DOC]!, "A1 line 2, hidden")}`])]);
// R7 hyperlink kept but emptied: the linked run moved out of it while typing (constructed original as r3's N8).
C("R7-docx-hyperlink-emptied", "bad", D1, {
  [DOC]: (t: string) => [...withR(t), rep(t, "<w:r><w:t>Twenty-four point</w:t></w:r>", '<w:hyperlink r:id="rId99"><w:r><w:t>Twenty-four point</w:t></w:r></w:hyperlink>')],
  "word/_rels/document.xml.rels": (t: string) => [rep(t, "</Relationships>", '<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/" TargetMode="External"/></Relationships>')],
}, { [DOC]: (t: string) => [rep(t, '<w:hyperlink r:id="rId99"><w:r><w:t>Twenty-four point</w:t></w:r></w:hyperlink>', '<w:hyperlink r:id="rId99"></w:hyperlink><w:r><w:t>XTwenty-four point</w:t></w:r>')] },
  (o: Texts) => [body([`p:${paraOf(o[DOC]!, "Twenty-four point")}`])]);
// R8 floating drawing deleted from a paragraph while typing in it (docx-081).
C("R8-docx-drawing-run-deleted-while-typing", "bad", D81, null, {
  [DOC]: (t: string) => { const ps = leafParas(t); const p = ps.find((x) => x.includes("<w:drawing>") && /<w:t[ >]/.test(x)) ?? ps.find((x) => x.includes("<w:drawing>"))!; const i = t.indexOf(p); const q = p.replace(/<w:r>(?:(?!<\/w:r>)[\s\S])*?<w:drawing>[\s\S]*?<\/w:drawing>[\s\S]*?<\/w:r>/, "").replace(/<w:t( [^>]*)?>/, (m: string) => m + "X"); return [{ start: i, end: i + p.length, insert: q }]; },
}, (o: Texts) => { const ps = leafParas(o[DOC]!); const p = ps.find((x) => x.includes("<w:drawing>") && /<w:t[ >]/.test(x)) ?? ps.find((x) => x.includes("<w:drawing>"))!; return [body([`p:${ps.indexOf(p)}`])]; });
// R9 inline content control: typing inside it; its lock and tag are dropped (constructed original).
C("R9-docx-inline-sdt-lock-and-tag-changed", "bad", D1,
  { [DOC]: (t: string) => [rep(t, "<w:r><w:t>Twenty-four point</w:t></w:r>", '<w:sdt><w:sdtPr><w:alias w:val="Name"/><w:tag w:val="name"/><w:lock w:val="sdtLocked"/></w:sdtPr><w:sdtContent><w:r><w:t>Twenty-four point</w:t></w:r></w:sdtContent></w:sdt>')] },
  { [DOC]: (t: string) => [rep(t, '<w:sdtPr><w:alias w:val="Name"/><w:tag w:val="name"/><w:lock w:val="sdtLocked"/></w:sdtPr><w:sdtContent><w:r><w:t>Twenty-four point', '<w:sdtPr><w:alias w:val="Name"/><w:tag w:val="other"/></w:sdtPr><w:sdtContent><w:r><w:t>XTwenty-four point')] },
  (o: Texts) => [body([`p:${paraOf(o[DOC]!, "Twenty-four point")}`])]);
// R10 two typed cells of row 3 (docx-003) swap their content (runs), pPr kept.
C("R10-docx-two-typed-cells-swap-content", "bad", D3, null, {
  [DOC]: (t: string) => { const ps = leafParas(t); const a = ps[15]!, b = ps[16]!; const runs = (p: string) => p.replace(/^<w:p>(<w:pPr>[\s\S]*?<\/w:pPr>)?/, "").replace(/<\/w:p>$/, ""); const head = (p: string) => /^<w:p>(<w:pPr>[\s\S]*?<\/w:pPr>)?/.exec(p)![0]; const ia = t.indexOf(a), ib = t.indexOf(b, ia + a.length); return [{ start: ia, end: ia + a.length, insert: head(a) + runs(b).replace(/<w:t( [^>]*)?>/, (m: string) => m + "X") + "</w:p>" }, { start: ib, end: ib + b.length, insert: head(b) + runs(a).replace(/<w:t( [^>]*)?>/, (m: string) => m + "X") + "</w:p>" }]; },
}, (): string[] => [body(["p:15", "p:16"])]);
// R11 footer field structure broken while typing: NUMPAGES fldChar "end" moved before "separate" (same count, same attributes).
C("R11-docx-field-chars-reordered", "bad", D9, null, {
  "word/footer1.xml": (t: string) => [rep(t, "Running foot:", "XRunning foot:"), rep(t, '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>2</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>', '<w:r><w:fldChar w:fldCharType="end"/></w:r><w:r><w:t>2</w:t></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>')],
}, (): string[] => ["word/footer1.xml#w:ftr{p:0}"]);
// R12 PAGE field moved into another declared paragraph's place? Footer has one paragraph; instead: fldSimple result
// text kept, field wrapper moved to wrap the typed run (the page number becomes static, the typed text becomes the field result).
C("R12-docx-fldSimple-wraps-other-run", "bad", D9, null, {
  "word/footer1.xml": (t: string) => [rep(t, '<w:r><w:t>Running foot: w:ftr, two baselines below the live area</w:t></w:r>', '<w:fldSimple w:instr=" PAGE "><w:r><w:t>XRunning foot: w:ftr, two baselines below the live area</w:t></w:r></w:fldSimple>'), rep(t, '<w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>', "<w:r><w:t>1</w:t></w:r>")],
}, (): string[] => ["word/footer1.xml#w:ftr{p:0}"]);

// ---------- PPTX ----------
const P8 = "pptx-008-placeholders.pptx", SL = "ppt/slides/slide1.xml";
// T1 edited run takes the rPr of another run of its OWN paragraph (red, constructed original).
C("T1-pptx-edited-run-takes-sibling-run-rPr", "bad", P8,
  { [SL]: (t: string) => [rep(t, '<a:t>pptx-008</a:t></a:r>', '<a:t>pptx-008</a:t></a:r><a:r><a:rPr lang="en-GB" sz="1000" b="1"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:rPr><a:t> red</a:t></a:r>')] },
  { [SL]: (t: string) => [rep(t, '<a:rPr lang="en-GB" sz="1000" b="1"/><a:t>pptx-008</a:t>', '<a:rPr lang="en-GB" sz="1000" b="1"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:rPr><a:t>pptx-008X</a:t>')] },
  (): string[] => [`${SL}#p:txBody{p:0}`]);
// T2 slide-number field flattened to static text while typing in its paragraph (constructed original).
C("T2-pptx-field-flattened", "bad", P8,
  { [SL]: (t: string) => [rep(t, "<a:t>Body placeholder idx 1. The master puts it across all twelve columns;</a:t></a:r>", '<a:t>Body placeholder idx 1. The master puts it across all twelve columns;</a:t></a:r><a:fld id="{11111111-2222-3333-4444-555555555555}" type="slidenum"><a:rPr lang="en-GB"/><a:t>1</a:t></a:fld>')] },
  { [SL]: (t: string) => [rep(t, "<a:t>Body placeholder idx 1.", "<a:t>XBody placeholder idx 1."), rep(t, '<a:fld id="{11111111-2222-3333-4444-555555555555}" type="slidenum"><a:rPr lang="en-GB"/><a:t>1</a:t></a:fld>', '<a:r><a:rPr lang="en-GB"/><a:t>1</a:t></a:r>')] },
  (): string[] => [`${SL}#p:txBody{p:0}`]);
// T3 click hyperlink lost from the edited run (the other run of the paragraph has none). Constructed original.
C("T3-pptx-hyperlink-lost-on-edited-run", "bad", P8,
  { [SL]: (t: string) => [rep(t, '<a:r><a:rPr lang="en-GB"/><a:t>Body placeholder idx 1. The master puts it across all twelve columns;</a:t></a:r>', '<a:r><a:rPr lang="en-GB"><a:hlinkClick r:id="rId99"/></a:rPr><a:t>Body placeholder</a:t></a:r><a:r><a:rPr lang="en-GB"/><a:t> idx 1. The master puts it across all twelve columns;</a:t></a:r>')],
    "ppt/slides/_rels/slide1.xml.rels": (t: string) => [rep(t, "</Relationships>", '<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/" TargetMode="External"/></Relationships>')] },
  { [SL]: (t: string) => [rep(t, '<a:rPr lang="en-GB"><a:hlinkClick r:id="rId99"/></a:rPr><a:t>Body placeholder</a:t>', '<a:rPr lang="en-GB"/><a:t>XBody placeholder</a:t>')] },
  (): string[] => [`${SL}#p:txBody{p:0}`]);
// T4 control: typing in title p:0, its a:pPr replaced by p:1's (another paragraph): must FAIL.
C("T4-pptx-control-pPr-of-other-paragraph", "control", P8, null,
  { [SL]: (t: string) => [rep(t, '<a:p><a:pPr><a:lnSpc><a:spcPts val="1200"/></a:lnSpc></a:pPr><a:r><a:rPr lang="en-GB" sz="1000" b="1"/><a:t>pptx-008', '<a:p><a:pPr><a:lnSpc><a:spcPts val="4800"/></a:lnSpc></a:pPr><a:r><a:rPr lang="en-GB" sz="1000" b="1"/><a:t>pptx-008X')] },
  (): string[] => [`${SL}#p:txBody{p:0}`]);


/** Finding 12: needs run-level origin (which run of which paragraph a run comes from); documented in docs/lossless.md. */
const LIMIT = new Set(["R1", "R10", "T1"]);
for (const c of cases)
  test(`review 4 ${c.expect} ${c.id}: ${LIMIT.has(c.id.split("-")[0]!) ? "known limit (finding 12), passes" : "FAILs"}`, async () => {
    let orig: Uint8Array = rd(c.base);
    if (c.pre) orig = (await build(orig, c.pre)).saved;
    const b = await build(orig, c.bad);
    const decl = c.decl(b.o);
    const rows = await checkRoundtrip(orig, b.saved, { edits: decl.map(parseEdit), reopen: false } as CheckOptions);
    const fails = rows.filter((r) => r.status === "FAIL");
    if (process.env.REVIEW4_SHOW) console.log(c.id, fails.map((r) => `${r.id}: ${r.detail.slice(0, 200)}`).join(" | "));
    if (LIMIT.has(c.id.split("-")[0]!)) assert.deepEqual(fails.map((r) => r.id), [], "a known limit is caught now: move it out of LIMIT and docs/lossless.md");
    else assert.ok(fails.length > 0, `${decl.join(" ")}: every rule passed`);
  });
