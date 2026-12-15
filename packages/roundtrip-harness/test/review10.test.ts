// The tenth independent review (docs/reviews/r10.md).
//
// Findings 1-3 close the class "allowed names in the wrong order, count or value" with a
// schema check (L13, schema.ts: the ECMA-376 XSDs through xmllint, after Markup Compatibility
// processing, new errors only); what the schemas cannot see is in L12 (si/ref, sheet names,
// content types, relationship Ids, w14:paraId, one part per sheet) and in added.ts (an added
// part against its kind, Strict and Transitional apart).
//
// Self-contained: Markup Compatibility processing, the corrected Strict schema, the SpreadsheetML
// xml:space gap, the mark carriers of finding 8. On the review's own files (evidence/bad10,
// evidence/fa10 and the H11 save, read in place; skipped when missing, OOXML_R10_EVIDENCE):
// every bad save FAILs except A9 and B5 (the schemas allow those orders: lossless.md), every
// good save PASSes, the false alarms PASS.
import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import { openPackage, type TextEdit } from "@ooxml-editor/opc-patch";
import { checkRoundtrip, parseEdit } from "../src/check.js";
import { markCarriers } from "../src/inside.js";
import { mcPreprocess, newErrors, schemaErrors } from "../src/schema.js";

const rd = (p: string) => new Uint8Array(fs.readFileSync(p));
async function fails(o: Uint8Array, s: Uint8Array, declared: string[]): Promise<string[]> {
  const on = new Set((await openPackage(o)).entries.map((e) => e.name)), sn = (await openPackage(s)).entries.map((e) => e.name);
  const rows = await checkRoundtrip(o, s, { edits: declared.map(parseEdit), added: sn.filter((x) => !on.has(x)), removed: [...on].filter((x) => !sn.includes(x)), reopen: false });
  return rows.filter((r) => r.status === "FAIL").map((r) => `${r.id}: ${r.detail.slice(0, 300)}`);
}

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const MC = 'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"';
const W14 = 'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';

test("review 10: Markup Compatibility processing drops ignorable namespaces and picks a branch", () => {
  const t = `<w:document ${W} ${MC} ${W14} mc:Ignorable="w14"><w:body><w:p w14:paraId="1A"><w14:x/><mc:AlternateContent><mc:Choice Requires="w14"><w:r><w:t>new</w:t></w:r></mc:Choice><mc:Fallback><w:r><w:t>old</w:t></w:r></mc:Fallback></mc:AlternateContent></w:p></w:body></w:document>`;
  const out = mcPreprocess(t);
  assert.doesNotMatch(out, /paraId|w14:x|mc:Ignorable|AlternateContent|>new</);
  assert.match(out, /<w:p><w:r><w:t>old<\/w:t><\/w:r><\/w:p>/);
  const bare = `<w:document ${W}><w:body/></w:document>`;
  assert.equal(mcPreprocess(bare), bare);
});

test("review 10: a schema error the original has is not new, even repeated (a copied element); another one is", () => {
  const doc = (body: string) => `<w:document ${W}><w:body>${body}</w:body></w:document>`;
  const [a, b, c, d] = schemaErrors([
    doc("<w:p><w:r><w:t>x</w:t></w:r></w:p>"),
    doc("<w:p><w:r><w:t>x</w:t><w:rPr/></w:r></w:p>"),
    doc("<w:p><w:r><w:t>x</w:t><w:rPr/></w:r><w:r><w:t>y</w:t><w:rPr/></w:r></w:p>"),
    doc('<w:p><w:r><w:t>x</w:t><w:rPr/></w:r><w:r><w:rPr><w:u w:val="wavyheavyish"/></w:rPr><w:t>y</w:t></w:r></w:p>'),
  ]);
  assert.deepEqual(a, []);
  assert.equal(b!.length, 1);
  assert.deepEqual(newErrors(a!, b!).length, 1);
  assert.deepEqual(newErrors(b!, c!), []);
  assert.equal(newErrors(b!, d!).length, 1);
  assert.deepEqual(schemaErrors(["<x/>"]), [null], "no schema for no namespace");
});

test("review 10: the Strict WordprocessingML schema compiles (its ST_OnOff defaults are corrected at run time)", () => {
  const S = 'xmlns:w="http://purl.oclc.org/ooxml/wordprocessingml/main"';
  assert.deepEqual(schemaErrors([`<w:document ${S}><w:body><w:p><w:pPr><w:spacing w:after="0"/></w:pPr></w:p></w:body></w:document>`]), [[]]);
  const vendored = fs.readFileSync(new URL("../../schemas/ecma-376/strict/wml.xsd", import.meta.url), "utf8");
  assert.match(vendored, /default="off"/, "the vendored file stays as published");
});

test("review 10: SpreadsheetML t with xml:space (Excel writes it; ECMA-376 leaves it out) is not an error", () => {
  const X = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"';
  assert.deepEqual(schemaErrors([`<sst ${X} count="1" uniqueCount="1"><si><t xml:space="preserve"> a </t></si></sst>`]), [[]]);
});

test("review 10 finding 8: each original paragraph's mark goes where its own end lands", () => {
  // RP047 (H11): paragraph 3 split in three, paragraph 4 split in two.
  assert.deepEqual(markCarriers(["abcd", "efg"], ["ab", "中文", "xcd", "efg", "y"]), [2, 4]);
  assert.deepEqual(markCarriers(["ab", "cd"], ["abcd"]), [0, 0], "a join: the first mark had nowhere to go");
  assert.deepEqual(markCarriers(["abc"], ["a", "bc"]), [1]);
  assert.deepEqual(markCarriers([], ["a"]), []);
});

test("a19 sweep: a join next to a byte-identical paragraph keeps its bookmark in one block (pandoc headers.docx)", async () => {
  const FX = new URL("../../../opc-patch/test/fixtures/docx-001-type-scale.docx", import.meta.url);
  const P = (t: string) => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`;
  const H = (t: string) => `<w:p><w:pPr><w:pStyle w:val="Title"/></w:pPr><w:bookmarkStart w:id="12" w:name="h"/><w:r><w:t>${t}</w:t></w:r><w:bookmarkEnd w:id="12"/></w:p>`;
  const body = async (b: string) => {
    const pkg = await openPackage(rd(FX.pathname));
    const t = await pkg.readText("word/document.xml"), a = t.indexOf("<w:body>") + "<w:body>".length, z = t.indexOf("<w:sectPr>");
    await pkg.editPart("word/document.xml", [{ start: a, end: z, insert: b }] as TextEdit[]);
    return pkg.save();
  };
  const o = await body(P("Some text.") + H("Fourth") + P("Some text.") + P("End"));
  // Delete at the end of paragraph 0: the heading's text (and its bookmark) joins it.
  const joined = `<w:p><w:r><w:t>Some text.</w:t></w:r><w:bookmarkStart w:id="12" w:name="h"/><w:r><w:t>Fourth</w:t></w:r><w:bookmarkEnd w:id="12"/></w:p>`;
  assert.deepEqual(await fails(o, await body(joined + P("Some text.") + P("End")), ["word/document.xml#w:body{p:0,p:1}"]), []);
  // ... but the bookmark moved into the other copy still FAILs.
  const moved = `<w:p><w:r><w:t>Some text.Fourth</w:t></w:r></w:p><w:p><w:bookmarkStart w:id="12" w:name="h"/><w:r><w:t>Some text.</w:t></w:r><w:bookmarkEnd w:id="12"/></w:p>`;
  assert.notDeepEqual(await fails(o, await body(moved + P("End")), ["word/document.xml#w:body{p:0,p:1,p:2}"]), []);
});

test("a19 sweep: a link deleted inside a cross-paragraph selection that was retyped may stay at the new text (PowerTools Source1.docx)", async () => {
  const FX = new URL("../../../opc-patch/test/fixtures/docx-001-type-scale.docx", import.meta.url);
  const body = async (b: string) => {
    const pkg = await openPackage(rd(FX.pathname));
    const t = await pkg.readText("word/document.xml"), a = t.indexOf("<w:body>") + "<w:body>".length, z = t.indexOf("<w:sectPr>");
    await pkg.editPart("word/document.xml", [{ start: a, end: z, insert: b }] as TextEdit[]);
    return pkg.save();
  };
  const R = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
  const link = (t: string) => `<w:hyperlink w:anchor="x">${t ? R(t) : ""}</w:hyperlink>`;
  // The texts of Source1.docx's paragraphs 10 and 11: the character diff pairs "cessingML " inside the link.
  const head = "opening the document from the memory stream. For more information about how to do this, see the blog post ";
  const o = await body(`<w:p>${R(head)}${link("Simplifying Open XML WordprocessingML Queries by First Accepting Revisions")}${R(". This example lets you accept revisions and query the document without touching the actual document on disk.")}</w:p><w:p>${R("Understanding WordprocessingML Abstractions")}</w:p><w:p>${R("End")}</w:p>`);
  const decl = ["word/document.xml#w:body{p:0,p:1}"];
  // Selected from "memory s|tream" to "Wordpro|cessingML Abstractions", "joined" typed: the emptied link stays after it.
  assert.deepEqual(await fails(o, await body(`<w:p>${R("opening the document from the memory sjoined")}${link("")}${R("cessingML Abstractions")}</w:p><w:p>${R("End")}</w:p>`), decl), []);
  // ... but not past the kept text.
  assert.notDeepEqual(await fails(o, await body(`<w:p>${R("opening the document from the memory sjoined")}${R("cessingML Abs")}${link("")}${R("tractions")}</w:p><w:p>${R("End")}</w:p>`), decl), []);
});

const E = process.env.OOXML_R10_EVIDENCE ?? new URL("../../../../../ooxml-review-main-10/evidence", import.meta.url).pathname;
const here = fs.existsSync(`${E}/bad10`) && fs.existsSync(`${E}/fa10`);
const skip = here ? false : "review 10 evidence not found (OOXML_R10_EVIDENCE)";

interface Case { id: string; declared?: string[] }
const cases: Case[] = here
  ? ["new-bad-10-xlsx.json", "new-bad-10-docx.json", "new-bad-10-pptx.json"].flatMap((f) => JSON.parse(fs.readFileSync(`${E}/${f}`, "utf8")) as Case[]).filter((c) => c.declared?.length)
  : [];
/** The schemas allow any order and repeats in CT_Font (A9) and CT_RPr (B5): lossless.md, "What these rules cannot prove". */
const LIMITS = new Set(["A9", "B5"]);
for (const c of cases) {
  const short = c.id.split("-")[0]!, f = c.id.split("-")[1]!;
  const limit = LIMITS.has(short);
  test(`review 10 bad save ${c.id}: ${limit ? "passes (documented limit)" : "FAILs"}; the good save passes`, { skip }, async () => {
    const o = rd(`${E}/bad10/${c.id}.orig.${f}`);
    assert.deepEqual(await fails(o, rd(`${E}/bad10/${c.id}.good.${f}`), c.declared!), [], "the good save");
    const got = await fails(o, rd(`${E}/bad10/${c.id}.${f}`), c.declared!);
    if (limit) assert.deepEqual(got, [], "a documented limit: if this fails now, update lossless.md and this test");
    else assert.ok(got.length > 0, "every rule passed");
  });
}
test("review 10: the bad saves are all here", { skip }, () => assert.equal(cases.length, 38));

const fa = (n: string) => rd(`${E}/fa10/${n}`);
const RP047 = process.env.OOXML_R8_EVIDENCE ?? new URL("../../../../../ooxml-review-main-8/evidence", import.meta.url).pathname;
const h11 = here && fs.existsSync(`${RP047}/fa8/RP047.before.docx`) ? false : "review 8 or 10 evidence not found";
test("review 10 finding 8: H11, two neighbouring marked paragraphs each split, passes; so does each half", { skip: h11 }, async () => {
  const o = rd(`${RP047}/fa8/RP047.before.docx`);
  assert.deepEqual(await fails(o, rd(`${E}/hand10c-RP047-track.docx`), ["word/document.xml#w:body{p:2,p:3,p:+3}"]), []);
  assert.deepEqual(await fails(o, fa("h11-part1.docx"), ["word/document.xml#w:body{p:2,p:+2}"]), []);
  assert.deepEqual(await fails(o, fa("h11-part2.docx"), ["word/document.xml#w:body{p:3,p:+1}"]), []);
});

test("review 10 finding 11: Enter inside a link, then typing, passes", { skip }, async () => {
  assert.deepEqual(await fails(fa("SlideWithLink.orig.pptx"), fa("138-singerla_pptx-automizer__894c70-SlideWithLink.pptx"), ["ppt/slides/slide1.xml#p:txBody{p:0,p:+1}"]), []);
});
