// The DOCX and PPTX bad saves of the fifth independent review
// (docs/reviews/r5.md), rebuilt from the public fixtures as its
// evidence/new-bad-5-cases.mjs builds them, with the declarations the editors
// write. Bad saves and controls must FAIL. The XLSX cases are in
// packages/xlsx-editor/test/review5.test.ts.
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
  aim: string;
}
const cases: Case[] = [];
const C = (id: string, expect: string, base: string, pre: PerPart | null, bad: PerPart, decl: (o: Texts) => string[], aim: string) => cases.push({ id, expect, base, pre, bad, decl, aim });
const D1 = "docx-001-type-scale.docx", D8 = "docx-008-numbering.docx", D9 = "docx-009-headers-footers.docx", D81 = "docx-081-float-page-foot.docx";
const DOC = "word/document.xml", FTR = "word/footer1.xml";
const body = (keys: string[]) => `${DOC}#w:body{${keys.join(",")}}`;
const replacePara = (t: string, k: number, fn: (p: string) => string): TextEdit => { const p = leafParas(t)[k]!; const i = t.indexOf(p); return { start: i, end: i + p.length, insert: fn(p) }; };

// N1 Tab on list item p:5 ({p:5,ppr:p:5}); the new w:numPr is written after w:jc (CT_PPr order broken).
C("N1-docx-numPr-after-jc", "bad", D8,
  { [DOC]: (t: string) => [replacePara(t, 5, (p: string) => p.replace("</w:numPr></w:pPr>", '</w:numPr><w:spacing w:after="0"/><w:jc w:val="left"/></w:pPr>'))] },
  { [DOC]: (t: string) => [replacePara(t, 5, (p: string) => p.replace(/<w:numPr>[\s\S]*?<\/w:numPr>(<w:spacing[^>]*\/><w:jc[^>]*\/>)/, '$1<w:numPr><w:ilvl w:val="1"/><w:numId w:val="1"/></w:numPr>'))] },
  (): string[] => [body(["p:5", "ppr:p:5"])], "child order, numPr");
// N2 Tab on list item p:5: ilvl becomes 12 (levels are 0..8).
C("N2-docx-ilvl-out-of-range", "bad", D8, null,
  { [DOC]: (t: string) => [replacePara(t, 5, (p: string) => p.replace('<w:ilvl w:val="0"/>', '<w:ilvl w:val="12"/>'))] },
  (): string[] => [body(["p:5", "ppr:p:5"])], "numId lookup");
// N3 italic on p:2 ({p:2,rpr:p:2}); w:i written after w:sz (CT_RPr order broken). Constructed rPr.
C("N3-docx-rPr-i-after-sz", "bad", D1,
  { [DOC]: (t: string) => [rep(t, "<w:r><w:t>Verify: sizes", '<w:r><w:rPr><w:color w:val="333333"/><w:sz w:val="18"/></w:rPr><w:t>Verify: sizes')] },
  { [DOC]: (t: string) => [rep(t, '<w:rPr><w:color w:val="333333"/><w:sz w:val="18"/></w:rPr><w:t>Verify: sizes', '<w:rPr><w:color w:val="333333"/><w:sz w:val="18"/><w:i/></w:rPr><w:t>Verify: sizes')] },
  (): string[] => [body(["p:2", "rpr:p:2"])], "child order");
// N4 " total" typed at the end of the footer (after NUMPAGES) lands INSIDE the field result, before fldChar end.
C("N4-docx-typed-text-inside-field-result", "bad", D9, null,
  { [FTR]: (t: string) => [rep(t, '<w:r><w:t>2</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>', '<w:r><w:t>2</w:t></w:r><w:r><w:t xml:space="preserve"> total</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>')] },
  (): string[] => [`${FTR}#w:ftr{p:0}`], "fldChar order, marker positions");
// N5 "X" typed right before NUMPAGES lands between fldChar begin and instrText (inside the field code).
C("N5-docx-typed-text-inside-field-code", "bad", D9, null,
  { [FTR]: (t: string) => [rep(t, '<w:r><w:fldChar w:fldCharType="begin"/></w:r>', '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:t>X</w:t></w:r>')] },
  (): string[] => [`${FTR}#w:ftr{p:0}`], "fldChar order, marker positions");
// N6 "X" typed right before the PAGE fldSimple lands inside it (becomes field result).
C("N6-docx-typed-text-inside-fldSimple", "bad", D9, null,
  { [FTR]: (t: string) => [rep(t, '<w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r>', '<w:fldSimple w:instr=" PAGE "><w:r><w:t>X</w:t></w:r><w:r><w:t>1</w:t></w:r>')] },
  (): string[] => [`${FTR}#w:ftr{p:0}`], "marker positions");
// N7 bookmark moved across a w:sym (not counted as text) while typing.
C("N7-docx-bookmark-moved-across-sym", "bad", D1,
  { [DOC]: (t: string) => [rep(t, "<w:r><w:t>Twenty-four point</w:t></w:r>", '<w:r><w:t>Twenty-four</w:t></w:r><w:bookmarkStart w:id="5" w:name="mark"/><w:r><w:sym w:font="Symbol" w:char="F0B7"/></w:r><w:r><w:t xml:space="preserve"> point</w:t></w:r><w:bookmarkEnd w:id="5"/>')] },
  { [DOC]: (t: string) => [rep(t, '<w:r><w:t>Twenty-four</w:t></w:r><w:bookmarkStart w:id="5" w:name="mark"/><w:r><w:sym w:font="Symbol" w:char="F0B7"/></w:r>', '<w:r><w:t>XTwenty-four</w:t></w:r><w:r><w:sym w:font="Symbol" w:char="F0B7"/></w:r><w:bookmarkStart w:id="5" w:name="mark"/>')] },
  (o: Texts) => [body([`p:${paraOf(o[DOC]!, "Twenty-four")}`])], "marker positions");
// N8 block-level content control around p:4: typing in p:4 also drops the control's lock.
C("N8-docx-block-sdt-lock-dropped", "bad", D1,
  { [DOC]: (t: string) => [replacePara(t, 4, (p: string) => `<w:sdt><w:sdtPr><w:tag w:val="blk"/><w:lock w:val="sdtContentLocked"/></w:sdtPr><w:sdtContent>${p}</w:sdtContent></w:sdt>`)] },
  { [DOC]: (t: string) => [rep(t, '<w:tag w:val="blk"/><w:lock w:val="sdtContentLocked"/>', '<w:tag w:val="blk"/>'), rep(t, "<w:t>Twenty-four point", "<w:t>XTwenty-four point")] },
  (): string[] => [body(["p:4"])], "sdtPr");
// N9 inline content control: typing inside; its w:sdtEndPr changed.
C("N9-docx-inline-sdtEndPr-changed", "bad", D1,
  { [DOC]: (t: string) => [rep(t, "<w:r><w:t>Twenty-four point</w:t></w:r>", '<w:sdt><w:sdtPr><w:tag w:val="name"/></w:sdtPr><w:sdtEndPr><w:rPr><w:b/></w:rPr></w:sdtEndPr><w:sdtContent><w:r><w:t>Twenty-four point</w:t></w:r></w:sdtContent></w:sdt>')] },
  { [DOC]: (t: string) => [rep(t, '<w:sdtEndPr><w:rPr><w:b/></w:rPr></w:sdtEndPr><w:sdtContent><w:r><w:t>Twenty', '<w:sdtEndPr><w:rPr><w:color w:val="FF0000"/></w:rPr></w:sdtEndPr><w:sdtContent><w:r><w:t>XTwenty')] },
  (o: Texts) => [body([`p:${paraOf(o[DOC]!, "Twenty-four point")}`])], "sdtPr");
// N10 docx-081: typing in the float's anchor paragraph and the next; the anchor run moves to the next paragraph.
C("N10-docx-float-anchor-moved-to-next-paragraph", "bad", D81, null,
  { [DOC]: (t: string) => { const ps = leafParas(t); const k = ps.findIndex((x: string) => x.includes("<wp:anchor")); const a = ps[k]!, b = ps[k + 1]!; const run = /<w:r>(?:(?!<\/w:r>)[\s\S])*?<w:drawing>[\s\S]*?<\/w:drawing>[\s\S]*?<\/w:r>|<mc:AlternateContent>[\s\S]*?<\/mc:AlternateContent>/.exec(a)![0]; const ia = t.indexOf(a), ib = t.indexOf(b, ia); return [{ start: ia, end: ia + a.length, insert: a.replace(run, "").replace(/<w:t( [^>]*)?>/, (m: string) => m + "X") }, { start: ib, end: ib + b.length, insert: b.replace(/(<w:r>)/, run + "$1").replace(/<w:t( [^>]*)?>/, (m: string) => m + "Y") }]; } },
  (o: Texts) => { const ps = leafParas(o[DOC]!); const k = ps.findIndex((x: string) => x.includes("<wp:anchor")); return [body([`p:${k}`, `p:${k + 1}`])]; }, "marker positions (drawings)");

// ---------- PPTX ----------
const P8 = "pptx-008-placeholders.pptx", SL = "ppt/slides/slide1.xml", RELS = "ppt/slides/_rels/slide1.xml.rels";
const B1 = "<a:t>Body placeholder idx 1. The master puts it across all twelve columns;</a:t></a:r>";
const FLD = '<a:fld id="{11111111-2222-3333-4444-555555555555}" type="slidenum"><a:rPr lang="en-GB"/><a:t>1</a:t></a:fld>';
const DT = '<a:fld id="{66666666-2222-3333-4444-555555555555}" type="datetime1"><a:rPr lang="en-GB"/><a:t>09/12/2026</a:t></a:fld>';
const SEP = '<a:r><a:rPr lang="en-GB"/><a:t> / </a:t></a:r>';
const X1 = (s: string) => s.replace("<a:t>", "<a:t>X");
C("P1-pptx-field-moved-to-other-paragraph", "bad", P8,
  { [SL]: (t: string) => [rep(t, B1, B1 + FLD)] },
  { [SL]: (t: string) => [rep(t, B1 + FLD, X1(B1)), rep(t, "<a:t>the layout narrows it to columns 1-6.</a:t></a:r>", "<a:t>Ythe layout narrows it to columns 1-6.</a:t></a:r>" + FLD)] },
  (): string[] => [`${SL}#p:txBody{p:0,p:1}`], "a:fld");
C("P2-pptx-two-fields-swapped", "bad", P8,
  { [SL]: (t: string) => [rep(t, B1, B1 + FLD + SEP + DT)] },
  { [SL]: (t: string) => [rep(t, B1 + FLD + SEP + DT, X1(B1) + DT + SEP + FLD)] },
  (): string[] => [`${SL}#p:txBody{p:0}`], "a:fld");
C("P3-pptx-field-moved-within-paragraph", "bad", P8,
  { [SL]: (t: string) => [rep(t, B1, B1 + FLD)] },
  { [SL]: (t: string) => [rep(t, '<a:p><a:r><a:rPr lang="en-GB"/>' + B1 + FLD, "<a:p>" + FLD + '<a:r><a:rPr lang="en-GB"/>' + X1(B1))] },
  (): string[] => [`${SL}#p:txBody{p:0}`], "a:fld");
const BR = '<a:br><a:rPr lang="en-GB"/></a:br>';
C("P4-pptx-line-break-moved", "bad", P8,
  { [SL]: (t: string) => [rep(t, '<a:r><a:rPr lang="en-GB"/>' + B1, '<a:r><a:rPr lang="en-GB"/><a:t>Body placeholder idx 1.</a:t></a:r>' + BR + '<a:r><a:rPr lang="en-GB"/><a:t> The master puts it across all twelve columns;</a:t></a:r>')] },
  { [SL]: (t: string) => [rep(t, "<a:t>Body placeholder idx 1.</a:t></a:r>" + BR + '<a:r><a:rPr lang="en-GB"/><a:t> The master puts it across all twelve columns;</a:t></a:r>', '<a:t>XBody placeholder idx 1.</a:t></a:r><a:r><a:rPr lang="en-GB"/><a:t> The master puts it across</a:t></a:r>' + BR + '<a:r><a:rPr lang="en-GB"/><a:t> all twelve columns;</a:t></a:r>')] },
  (): string[] => [`${SL}#p:txBody{p:0}`], "marker positions (PPTX a:br)");
const HL = '<a:rPr lang="en-GB"><a:hlinkClick r:id="rId99"/></a:rPr>';
C("P5-pptx-hyperlink-moved-to-other-paragraph", "bad", P8,
  { [SL]: (t: string) => [rep(t, '<a:r><a:rPr lang="en-GB"/><a:t>Body placeholder idx 1.', "<a:r>" + HL + "<a:t>Body placeholder idx 1.")],
    [RELS]: (t: string) => [rep(t, "</Relationships>", '<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/" TargetMode="External"/></Relationships>')] },
  { [SL]: (t: string) => [rep(t, HL + "<a:t>Body placeholder idx 1.", '<a:rPr lang="en-GB"/><a:t>XBody placeholder idx 1.'), rep(t, '<a:r><a:rPr lang="en-GB"/><a:t>the layout narrows', "<a:r>" + HL + "<a:t>Ythe layout narrows")] },
  (): string[] => [`${SL}#p:txBody{p:0,p:1}`], "links");
C("P6-pptx-control-field-id-changed", "control", P8,
  { [SL]: (t: string) => [rep(t, B1, B1 + FLD)] },
  { [SL]: (t: string) => [rep(t, B1 + FLD, X1(B1) + FLD.replace("{1111", "{9999"))] },
  (): string[] => [`${SL}#p:txBody{p:0}`], "a:fld");

for (const c of cases)
  test(`review 5 ${c.expect} ${c.id} (${c.aim}): FAILs`, async () => {
    let orig: Uint8Array = rd(c.base);
    if (c.pre) orig = (await build(orig, c.pre)).saved;
    const b = await build(orig, c.bad);
    const decl = c.decl(b.o);
    const rows = await checkRoundtrip(orig, b.saved, { edits: decl.map(parseEdit), reopen: false } as CheckOptions);
    const fails = rows.filter((r) => r.status === "FAIL");
    if (process.env.REVIEW5_SHOW) console.log(c.id, fails.map((r) => `${r.id}: ${r.detail.slice(0, 200)}`).join(" | "));
    assert.ok(fails.length > 0, `${decl.join(" ")}: every rule passed`);
  });

// Review 5's DOCX false alarms: the 23 saves its sweep made with the real editor on the upstream corpus, with the
// declarations the editor wrote. They must PASS. The saves and originals stay outside the repo (the sweep's
// output; scripts/sweep.mjs makes them again): OOXML_R5_SAVES and OOXML_DOCX_CORPUS point at them, and the test
// is skipped when either is missing.
const SAVES = process.env.OOXML_R5_SAVES ?? new URL("../../../../../ooxml-review-main-5/evidence/fa5/saves/docx", import.meta.url).pathname;
const DOCX_CORPUS = process.env.OOXML_DOCX_CORPUS ?? new URL("../../../../../ooxml-edit-estimate/src/packages/docx/public/corpus", import.meta.url).pathname;
const manifest: { original: string; save: string; action: string; declared: string[] }[] = JSON.parse(
  fs.readFileSync(path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../../test/review5-docx-saves.json"), "utf8"),
);
for (const m of manifest) {
  const o = path.join(DOCX_CORPUS, m.original), s = path.join(SAVES, m.save);
  test(`review 5 false alarm: ${m.original} ${m.action} passes`, { skip: !fs.existsSync(o) || !fs.existsSync(s) }, async () => {
    const rows = await checkRoundtrip(new Uint8Array(fs.readFileSync(o)), new Uint8Array(fs.readFileSync(s)), { edits: m.declared.map(parseEdit), reopen: false });
    assert.deepEqual(rows.filter((r) => r.status === "FAIL").map((r) => `${r.id}: ${r.detail.slice(0, 300)}`), []);
  });
}
