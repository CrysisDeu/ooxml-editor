// f3 allowances (docs/handover/f3.md): every one passes with its declaration and fails
// without it, or with a declaration that does not cover the change. No reopen (L8-L10 are
// the e2e's job); L11-L13 run in full.
import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { openPackage } from "@ooxml-editor/opc-patch";
import { checkRoundtrip, parseEdit, type RuleResult } from "../src/check.js";

const FIX = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../../../opc-patch/test/fixtures");
const F001 = new Uint8Array(fs.readFileSync(path.join(FIX, "docx-001-type-scale.docx")));
const DOC = "word/document.xml";
const scratch = fs.mkdtempSync(path.join(os.tmpdir(), "harness-f3-"));

export async function editDoc(orig: Uint8Array, fn: (t: string) => string, part = DOC): Promise<Uint8Array> {
  const pkg = await openPackage(orig);
  const t = await pkg.readText(part);
  const n = fn(t);
  assert.notEqual(n, t, "the edit changed something");
  await pkg.editPart(part, [{ start: 0, end: t.length, insert: n }]);
  return pkg.save();
}
export async function verdict(orig: Uint8Array, saved: Uint8Array, edits: string[], extra: { added?: string[] } = {}): Promise<{ fails: RuleResult[]; rule: (id: string) => RuleResult }> {
  const rows = await checkRoundtrip(orig, saved, { edits: edits.map(parseEdit), reopen: false, scratch, ...extra });
  return { fails: rows.filter((r) => r.status === "FAIL"), rule: (id) => rows.find((r) => r.id.startsWith(id + " "))! };
}
const pass = async (orig: Uint8Array, saved: Uint8Array, edits: string[], extra = {}) => {
  const v = await verdict(orig, saved, edits, extra);
  assert.deepEqual(v.fails.map((f) => `${f.id}: ${f.detail}`), []);
};
const fail = async (orig: Uint8Array, saved: Uint8Array, edits: string[], rule: string, re?: RegExp) => {
  const v = await verdict(orig, saved, edits);
  assert.equal(v.rule(rule).status, "FAIL", `${rule} should FAIL with ${edits.join(" ")}`);
  if (re) assert.match(v.rule(rule).detail, re);
};

const P6 = '<w:p><w:pPr><w:ind w:right="4819"/></w:pPr><w:r><w:t>This paragraph is set in 9 point';
const B = (k: string) => `${DOC}#w:body{${k}}`;

test("pp:jc: alignment of the declared paragraph only", async () => {
  const saved = await editDoc(F001, (t) => t.replace(P6, P6.replace('<w:ind w:right="4819"/>', '<w:ind w:right="4819"/><w:jc w:val="center"/>')));
  await pass(F001, saved, [B("pp:jc:p:6")]);
  await fail(F001, saved, [B("p:6")], "L11", /w:pPr/);
  await fail(F001, saved, [B("pp:jc:p:5")], "L11");
  await fail(F001, saved, [B("pp:spacing:p:6")], "L11");
  await fail(F001, saved, [B("ppr:p:6")], "L11");
  // Beyond the declaration: the alignment and an indent change.
  const more = await editDoc(F001, (t) => t.replace(P6, P6.replace('<w:ind w:right="4819"/>', '<w:ind w:right="1"/><w:jc w:val="center"/>')));
  await fail(F001, more, [B("pp:jc:p:6")], "L11");
  // A format key holds the text: typed text needs p:6 too.
  const typed = await editDoc(F001, (t) => t.replace(P6, P6.replace('<w:ind w:right="4819"/>', '<w:ind w:right="4819"/><w:jc w:val="center"/>').replace("This paragraph", "That paragraph")));
  await fail(F001, typed, [B("pp:jc:p:6")], "L11", /formatting only/);
  await pass(F001, typed, [B("p:6,pp:jc:p:6")]);
});

test("pp:pStyle / pp:spacing / pp:ind; a mark's w:spacing is not a paragraph's", async () => {
  const st = await editDoc(F001, (t) => t.replace(P6, P6.replace("<w:pPr>", '<w:pPr><w:pStyle w:val="Caption"/>')));
  await pass(F001, st, [B("pp:pStyle:p:6")]);
  await fail(F001, st, [B("pp:jc:p:6")], "L11");
  const sp = await editDoc(F001, (t) => t.replace(P6, P6.replace('<w:ind w:right="4819"/>', '<w:spacing w:before="120" w:line="360" w:lineRule="auto"/><w:ind w:right="4819"/>')));
  await pass(F001, sp, [B("pp:spacing:p:6")]);
  await fail(F001, sp, [B("pp:ind:p:6")], "L11");
  const ind = await editDoc(F001, (t) => t.replace(P6, P6.replace('<w:ind w:right="4819"/>', '<w:ind w:left="720" w:right="4819" w:firstLine="360"/>')));
  await pass(F001, ind, [B("pp:ind:p:6")]);
  const mark = await editDoc(F001, (t) => t.replace(P6, P6.replace('<w:ind w:right="4819"/>', '<w:ind w:right="4819"/><w:rPr><w:spacing w:val="20"/></w:rPr>')));
  await fail(F001, mark, [B("pp:spacing:p:6")], "L11");
  // An unknown property name is no key at all.
  await fail(F001, mark, [B("pp:rPr:p:6")], "L11");
});

const R7 = "<w:r><w:t>This paragraph is set in 9 point Noto Sans on a</w:t>";
test("rp:sz / rp:color / rp:rFonts / rp:highlight: only that run property", async () => {
  const sz = await editDoc(F001, (t) => t.replace(R7, '<w:r><w:rPr><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr><w:t>This paragraph is set in 9 point Noto Sans on a</w:t>'));
  await pass(F001, sz, [B("rp:sz:p:6")]);
  await fail(F001, sz, [B("rp:color:p:6")], "L11", /w:rPr/);
  await fail(F001, sz, [B("rp:sz:p:7")], "L11");
  await fail(F001, sz, [B("rpr:p:6")], "L11");
  const both = await editDoc(F001, (t) => t.replace(R7, '<w:r><w:rPr><w:color w:val="FF0000"/><w:sz w:val="32"/></w:rPr><w:t>This paragraph is set in 9 point Noto Sans on a</w:t>'));
  await fail(F001, both, [B("rp:sz:p:6")], "L11");
  await pass(F001, both, [B("rp:sz:p:6,rp:color:p:6")]);
  const font = await editDoc(F001, (t) => t.replace(R7, '<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="Arial" w:cs="Arial"/><w:highlight w:val="yellow"/></w:rPr><w:t>This paragraph is set in 9 point Noto Sans on a</w:t>'));
  await pass(F001, font, [B("rp:rFonts:p:6,rp:highlight:p:6")]);
  await fail(F001, font, [B("rp:rFonts:p:6")], "L11");
  // Schema still on: a bad value fails L13 even when declared.
  const bad = await editDoc(F001, (t) => t.replace(R7, '<w:r><w:rPr><w:highlight w:val="pink"/></w:rPr><w:t>This paragraph is set in 9 point Noto Sans on a</w:t>'));
  await fail(F001, bad, [B("rp:highlight:p:6")], "L13");
});

const AT = 'w:author="Ann" w:date="2026-12-10T20:00:00Z"';
const T7 = "<w:r><w:t>This paragraph is set in 9 point Noto Sans on a</w:t>";
test("rev:<id>: a tracked insertion, deletion and format change pass only with their id", async () => {
  const ins = await editDoc(F001, (t) => t.replace(T7, `<w:r><w:t xml:space="preserve">This </w:t></w:r><w:ins w:id="900" ${AT}><w:r><w:t xml:space="preserve">new </w:t></w:r></w:ins><w:r><w:t>paragraph is set in 9 point Noto Sans on a</w:t>`));
  await pass(F001, ins, [B("p:6,rev:900")]);
  await fail(F001, ins, [B("p:6")], "L11", /markers/);
  await fail(F001, ins, [B("p:6,rev:901")], "L11", /markers/);
  await fail(F001, ins, [B("rev:900")], "L11");
  const del = await editDoc(F001, (t) => t.replace(T7, `<w:del w:id="900" ${AT}><w:r><w:delText xml:space="preserve">This </w:delText></w:r></w:del><w:r><w:t>paragraph is set in 9 point Noto Sans on a</w:t>`));
  await pass(F001, del, [B("p:6,rev:900")]);
  await fail(F001, del, [B("p:6")], "L11");
  // Beyond the declaration: a second, undeclared deletion.
  const two = await editDoc(F001, (t) => t.replace(T7, `<w:del w:id="900" ${AT}><w:r><w:delText xml:space="preserve">This </w:delText></w:r></w:del><w:del w:id="901" ${AT}><w:r><w:delText xml:space="preserve">paragraph </w:delText></w:r></w:del><w:r><w:t>is set in 9 point Noto Sans on a</w:t>`));
  await fail(F001, two, [B("p:6,rev:900")], "L11");
  await pass(F001, two, [B("p:6,rev:900,rev:901")]);
  const fmt = await editDoc(F001, (t) => t.replace(T7, `<w:r><w:rPr><w:b/><w:rPrChange w:id="900" ${AT}><w:rPr/></w:rPrChange></w:rPr><w:t>This paragraph is set in 9 point Noto Sans on a</w:t>`));
  await pass(F001, fmt, [B("rpr:p:6,rev:900")]);
  await fail(F001, fmt, [B("rpr:p:6")], "L11");
  await fail(F001, fmt, [B("rev:900")], "L11");
  // A revision id used twice still fails.
  const dup = await editDoc(F001, (t) => t.replace(T7, `<w:ins w:id="900" ${AT}><w:r><w:t xml:space="preserve">a</w:t></w:r></w:ins><w:del w:id="900" ${AT}><w:r><w:delText>b</w:delText></w:r></w:del>${T7}`));
  await fail(F001, dup, [B("p:6,rev:900")], "L11", /used twice/);
});

test("rev:<id>: rejecting a tracked insertion or a format change of the original; Enter's inserted mark", async () => {
  const withIns = await editDoc(F001, (t) => t.replace(T7, `<w:r><w:t xml:space="preserve">This </w:t></w:r><w:ins w:id="900" ${AT}><w:r><w:t xml:space="preserve">new </w:t></w:r></w:ins><w:r><w:t>paragraph is set in 9 point Noto Sans on a</w:t>`));
  const rejected = await editDoc(withIns, (t) => t.replace(/<w:ins w:id="900"[^>]*>.*?<\/w:ins>/, ""));
  await pass(withIns, rejected, [B("p:6,rev:900")]);
  await fail(withIns, rejected, [B("p:6")], "L11");
  const withFmt = await editDoc(F001, (t) => t.replace(T7, `<w:r><w:rPr><w:b/><w:rPrChange w:id="900" ${AT}><w:rPr><w:i/></w:rPr></w:rPrChange></w:rPr><w:t>This paragraph is set in 9 point Noto Sans on a</w:t>`));
  const back = await editDoc(withFmt, (t) => t.replace(/<w:rPr><w:b\/><w:rPrChange w:id="900"[^>]*><w:rPr><w:i\/><\/w:rPr><\/w:rPrChange><\/w:rPr>/, "<w:rPr><w:i/></w:rPr>"));
  await pass(withFmt, back, [B("rpr:p:6,rev:900")]);
  await fail(withFmt, back, [B("rpr:p:6")], "L11");
  // Rejecting into properties the record did not hold fails.
  const wrong = await editDoc(withFmt, (t) => t.replace(/<w:rPr><w:b\/><w:rPrChange w:id="900"[^>]*><w:rPr><w:i\/><\/w:rPr><\/w:rPrChange><\/w:rPr>/, '<w:rPr><w:color w:val="FF0000"/></w:rPr>'));
  await fail(withFmt, wrong, [B("rpr:p:6,rev:900")], "L11");
  const enter = await editDoc(F001, (t) => t.replace(`${P6} Noto Sans on a</w:t>`, `<w:p><w:pPr><w:ind w:right="4819"/><w:rPr><w:ins w:id="900" ${AT}/></w:rPr></w:pPr><w:r><w:t xml:space="preserve">This </w:t></w:r></w:p><w:p><w:pPr><w:ind w:right="4819"/></w:pPr><w:r><w:t>paragraph is set in 9 point Noto Sans on a</w:t>`));
  await pass(F001, enter, [B("p:6,p:+1,rev:900")]);
  await fail(F001, enter, [B("p:6,p:+1")], "L11");
});

const F066 = new Uint8Array(fs.readFileSync(path.join(FIX, "docx-066-cell-clipping.docx")));
test("comment:<id>: range markers and the reference run in the body, the w:comment in comments.xml", async () => {
  const doc = await (await openPackage(F066)).readText(DOC);
  const m = /<w:r>(?:(?!<w:r>).)*?<w:t[^>]*>([^<]{6,})<\/w:t><\/w:r>/.exec(doc)!;
  const run = m[0];
  const marked = (id: string, ref = "<w:r><w:commentReference w:id=\"" + id + "\"/></w:r>") => (t: string) => t.replace(run, `<w:commentRangeStart w:id="${id}"/>${run}<w:commentRangeEnd w:id="${id}"/>${ref}`);
  const all = (await openPackage(F066)).entries.map((e) => e.name);
  const leaf = (await import("@ooxml-editor/opc-patch")).indexXml(doc).elements.filter((e) => e.name === "w:p");
  const n = leaf.filter((p) => !leaf.some((q) => q !== p && q.start > p.start && q.end < p.end)).findIndex((p) => p.start < m.index && p.end > m.index);
  assert.ok(n >= 0 && all.includes("word/comments.xml"));
  const one = await editDoc(F066, marked("7"));
  const withC = async (bytes: Uint8Array, xml: string) => editDoc(bytes, (t) => t.replace("</w:comments>", `${xml}</w:comments>`), "word/comments.xml");
  const c7 = '<w:comment w:id="7" w:author="Ann" w:date="2026-12-10T20:00:00Z" w:initials="A"><w:p><w:r><w:t>Note</w:t></w:r></w:p></w:comment>';
  const saved = await withC(one, c7);
  await pass(F066, saved, [B(`p:${n},comment:7`), "word/comments.xml#w:comments{comment:7}"]);
  await fail(F066, saved, [B(`p:${n}`), "word/comments.xml#w:comments{comment:7}"], "L11", /markers/);
  await fail(F066, saved, [B(`p:${n},comment:8`), "word/comments.xml#w:comments{comment:7}"], "L11", /markers/);
  await fail(F066, saved, [B(`p:${n},comment:7`), "word/comments.xml#w:comments"], "L11", /undeclared/);
  await fail(F066, saved, [B(`p:${n},comment:7`), "word/comments.xml#w:comments{comment:8}"], "L11");
  // The reference run may have no properties only for a declared comment; any other new run keeps the rules.
  const extra = await withC(await editDoc(F066, marked("7", '<w:r><w:commentReference w:id="7"/></w:r><w:r><w:rPr><w:color w:val="FF0000"/></w:rPr><w:t>x</w:t></w:r>')), c7);
  await fail(F066, extra, [B(`p:${n},comment:7`), "word/comments.xml#w:comments{comment:7}"], "L11", /w:rPr/);
  // An existing comment edited: only with its own key.
  const edited = await editDoc(F066, (t) => t.replace(/(<w:comment w:id="0"[^>]*><w:p><w:r><w:t[^>]*>)[^<]*/, "$1Edited"), "word/comments.xml");
  await pass(F066, edited, ["word/comments.xml#w:comments{comment:0}"]);
  await fail(F066, edited, ["word/comments.xml#w:comments{comment:1}"], "L11");
});

test("link:<r:id>: a new w:hyperlink, its runs' look, the r: namespace it brings", async () => {
  const RNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const rel = (bytes: Uint8Array) => editDoc(bytes, (t) => t.replace("</Relationships>", '<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.org/" TargetMode="External"/></Relationships>'), "word/_rels/document.xml.rels");
  const linked = (look: string) => async (b: Uint8Array) => rel(await editDoc(b, (t) => t.replace(T7, `<w:hyperlink xmlns:r="${RNS}" r:id="rId9" w:history="1"><w:r>${look}<w:t xml:space="preserve">This </w:t></w:r></w:hyperlink><w:r><w:t>paragraph is set in 9 point Noto Sans on a</w:t>`)));
  const RELS = "word/_rels/document.xml.rels#Relationships{rel:rId9}";
  const ok = await linked('<w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr>')(F001);
  await pass(F001, ok, [B("p:6,link:rId9"), RELS]);
  await fail(F001, ok, [B("p:6"), RELS], "L5", /relationships/);
  await fail(F001, ok, [B("p:6,link:rId8"), RELS], "L11");
  const more = await linked('<w:rPr><w:color w:val="0563C1"/><w:sz w:val="40"/><w:u w:val="single"/></w:rPr>')(F001);
  await fail(F001, more, [B("p:6,link:rId9"), RELS], "L11", /w:rPr/);
  // Elsewhere in the part (p:10, "Captions are 8 point") the look stays as it was.
  const elsewhere = await editDoc(ok, (t) => t.replace("<w:r><w:t>Captions are 8 point", '<w:r><w:rPr><w:color w:val="0563C1"/></w:rPr><w:t>Captions are 8 point'));
  await fail(F001, elsewhere, [B("p:6,p:10,link:rId9"), RELS], "L11", /w:rPr/);
});

test("a22: link:/drawing: keys bring their namespaces in DOCX packages only", async () => {
  const RNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const X = new Uint8Array(fs.readFileSync(path.join(FIX, "xlsx-001-number-formats.xlsx")));
  const S = "xl/worksheets/sheet1.xml";
  // An original sheet without the r: namespace; the save links a drawing in it.
  const orig = await editDoc(X, (t) => (assert.ok(!/\sr:/.test(t)), t.replace(` xmlns:r="${RNS}"`, "")), S);
  const saved = await editDoc(orig, (t) => t.replace(/<\/worksheet>$/, `<legacyDrawing xmlns:r="${RNS}" r:id="rId9"/></worksheet>`), S);
  for (const k of ["link:rId9", "drawing:1"]) await fail(orig, saved, [`${S}#worksheet{${k}}`], "L5", /relationships/);
  // p-xlsx: a declared legacyDrawing is what brings it in an XLSX sheet (the first note; check.ts L5).
  assert.equal((await verdict(orig, saved, [`${S}#worksheet{legacyDrawing}`])).rule("L5").status, "PASS");
});

const F003 = new Uint8Array(fs.readFileSync(path.join(FIX, "docx-003-table-iso-216.docx")));
test("tbl:<t>/<k>:<op>: table operations replayed; tbl:+<k> new tables", async () => {
  const { indexXml } = await import("@ooxml-editor/opc-patch");
  const doc = await (await openPackage(F003)).readText(DOC);
  const idx = indexXml(doc);
  const leaves = idx.elements.filter((e) => e.name === "w:p");
  const trs = idx.elements.filter((e) => e.name === "w:tr");
  const parasOf = (tr: (typeof trs)[number]) => leaves.filter((p) => p.start > tr.start && p.end < tr.end).map((p) => `p:${leaves.indexOf(p)}`);
  const row2 = doc.slice(trs[2]!.start, trs[2]!.end);
  // Row 2 deleted.
  const del = await editDoc(F003, (t) => t.replace(row2, ""));
  await pass(F003, del, [B([...parasOf(trs[2]!), "tbl:0/1:trDel:2"].join(","))]);
  await fail(F003, del, [B(parasOf(trs[2]!).join(","))], "L11", /outside its paragraphs/);
  await fail(F003, del, [B([...parasOf(trs[2]!), "tbl:0/1:trDel:3"].join(","))], "L11");
  await fail(F003, del, [B([...parasOf(trs[2]!), "tbl:0/1:trDel:2", "tbl:0/2:trDel:2"].join(","))], "L11");
  // Column 0's width: the grid column and every one-column cell on it.
  const wide = await editDoc(F003, (t) => t.replace('<w:gridCol w:w="2409"/><w:gridCol w:w="2410"/>', '<w:gridCol w:w="3000"/><w:gridCol w:w="2410"/>').replace(/(<w:tr\b(?:(?!<w:tc>).)*<w:tc><w:tcPr><w:tcW w:w=")2409"/g, '$13000"'));
  await pass(F003, wide, [B("tbl:0/1:w:0")]);
  await fail(F003, wide, [B("tbl:0/1:w:1")], "L11");
  const both = await editDoc(wide, (t) => t.replace('<w:gridCol w:w="2410"/>', '<w:gridCol w:w="2000"/>'));
  await fail(F003, both, [B("tbl:0/1:w:0")], "L11", /grid column 1/);
  // Row 0, cells 0 and 1 merged.
  const tcs = idx.children(trs[0]!).filter((k) => k.name === "w:tc");
  const [c0, c1] = [tcs[0]!, tcs[1]!];
  const pOf = (tc: typeof c0) => leaves.filter((p) => p.start > tc.start && p.end < tc.end).map((p) => doc.slice(p.start, p.end)).join("");
  const pr0 = doc.slice(idx.children(c0).find((k) => k.name === "w:tcPr")!.start, idx.children(c0).find((k) => k.name === "w:tcPr")!.end);
  const merged = `<w:tc>${pr0.replace('<w:tcW w:w="2409" w:type="dxa"/>', '<w:tcW w:w="4819" w:type="dxa"/><w:gridSpan w:val="2"/>')}${pOf(c0)}${pOf(c1)}</w:tc>`;
  const mer = await editDoc(F003, (t) => t.replace(doc.slice(c0.start, c1.end), merged));
  await pass(F003, mer, [B("tbl:0/1:merge:0:0:2")]);
  await fail(F003, mer, [B("tbl:0/1:merge:0:1:2")], "L11");
  await fail(F003, mer, [B("tbl:0/1:merge:1:0:2")], "L11");
  const merBad = await editDoc(F003, (t) => t.replace(doc.slice(c0.start, c1.end), merged.replace("<w:vAlign w:val=\"bottom\"/>", "")));
  await fail(F003, merBad, [B("tbl:0/1:merge:0:0:2")], "L11", /w:tcPr/);
  // A new table after the first paragraph: only of the editor's shape.
  const b = (n: string) => `<w:${n} w:val="single" w:sz="4" w:space="0" w:color="auto"/>`;
  const tbl = (cell: string) => `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblBorders>${["top", "left", "bottom", "right", "insideH", "insideV"].map(b).join("")}</w:tblBorders><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${cell}</w:tr></w:tbl>`;
  const first = doc.slice(leaves[0]!.start, leaves[0]!.end);
  const nt = await editDoc(F003, (t) => t.replace(first, first + tbl('<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p/></w:tc>')));
  await pass(F003, nt, [B("p:+1,tbl:+1")]);
  await fail(F003, nt, [B("p:+1")], "L11");
  const ntBad = await editDoc(F003, (t) => t.replace(first, first + tbl('<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/><w:shd w:fill="FF0000"/></w:tcPr><w:p/></w:tc>')));
  await fail(F003, ntBad, [B("p:+1,tbl:+1")], "L11", /editor's shape/);
  const ntPara = await editDoc(F003, (t) => t.replace(first, first + tbl('<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:jc w:val="center"/></w:pPr></w:p></w:tc>')));
  await fail(F003, ntPara, [B("p:+1,tbl:+1")], "L11", /w:pPr/);
});

test("drawing:<docPr id>: a picture's run may appear or change only with its id (L11), and bring the DrawingML namespaces (L5)", async () => {
  const d = (id: number, cx: number) => `<w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="952500"/><wp:docPr id="${id}" name="Picture ${id}" descr=""/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="0" name="x.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="rId9"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="952500"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>`;
  const withPic = await editDoc(F001, (t) => t.replace(T7, `<w:r>${d(1, 1905000)}</w:r>${T7}`));
  const l = async (edits: string[]) => (await verdict(F001, withPic, edits)).rule;
  assert.equal((await l([B("p:6,drawing:1")]))("L11").status, "PASS");
  assert.equal((await l([B("p:6,drawing:1")]))("L5").status, "PASS");
  assert.equal((await l([B("p:6")]))("L11").status, "FAIL");
  assert.equal((await l([B("p:6")]))("L5").status, "FAIL");
  assert.equal((await l([B("p:6,drawing:2")]))("L11").status, "FAIL");
  // A second picture with an undeclared id next to the declared one.
  const two = await editDoc(F001, (t) => t.replace(T7, `<w:r>${d(1, 1905000)}</w:r><w:r>${d(2, 1905000)}</w:r>${T7}`));
  assert.equal((await verdict(F001, two, [B("p:6,drawing:1")])).rule("L11").status, "FAIL");
  // Resizing a picture the file has (here: the saved one taken as the original) needs its id.
  const big = await editDoc(withPic, (t) => t.replace(/cx="1905000"/g, 'cx="952500"'));
  assert.equal((await verdict(withPic, big, [B("p:6")])).rule("L11").status, "FAIL");
  assert.equal((await verdict(withPic, big, [B("p:6,drawing:1")])).rule("L11").status, "PASS");
});

test("fn:<w:id>: a footnote reference run appears only with its id", async () => {
  const ref = (id: string, rPr = '<w:rPr><w:vertAlign w:val="superscript"/></w:rPr>') => `<w:r>${rPr}<w:footnoteReference w:id="${id}"/></w:r>`;
  const s = await editDoc(F001, (t) => t.replace(T7, ref("1") + T7));
  const r = async (b: Uint8Array, k: string) => (await verdict(F001, b, [B(k)])).rule("L11").status;
  assert.equal(await r(s, "p:6,fn:1"), "PASS");
  assert.equal(await r(s, "p:6"), "FAIL");
  assert.equal(await r(s, "p:6,fn:2"), "FAIL");
  // The reference run's look is free, any other new run's is not.
  const two = await editDoc(F001, (t) => t.replace(T7, ref("1") + '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:t>x</w:t></w:r>' + T7));
  assert.equal(await r(two, "p:6,fn:1"), "FAIL");
});

test("L12 added image: any image/* type next to other images, nothing else", async () => {
  const { contentTypeProblems } = await import("../src/added.js");
  const IMG = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";
  const ctO = new Map([["word/media/image1.jpeg", "image/jpeg"]]);
  const relsO: [string, string][] = [[IMG, "word/media/image1.jpeg"]];
  const run = (ct: string, type = IMG) => contentTypeProblems(["word/media/image2.png"], ctO, relsO, new Map([...ctO, ["word/media/image2.png", ct]]), [...relsO, [type, "word/media/image2.png"]], true);
  assert.deepEqual(run("image/png"), []);
  assert.equal(run("application/octet-stream").length, 1, "not an image type");
  assert.equal(run("text/xml").length, 1);
  // a22: outside DOCX packages (imageAnyType off) the old rule holds.
  assert.equal(contentTypeProblems(["word/media/image2.png"], ctO, relsO, new Map([...ctO, ["word/media/image2.png", "image/png"]]), [...relsO, [IMG, "word/media/image2.png"]]).length, 1);
  // Another relationship type keeps the old rule.
  const ole = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject";
  assert.equal(contentTypeProblems(["word/embeddings/b.bin"], new Map([["word/embeddings/a.bin", "application/vnd.openxmlformats-officedocument.oleObject"]]), [[ole, "word/embeddings/a.bin"]], new Map([["word/embeddings/a.bin", "application/vnd.openxmlformats-officedocument.oleObject"], ["word/embeddings/b.bin", "image/png"]]), [[ole, "word/embeddings/a.bin"], [ole, "word/embeddings/b.bin"]]).length, 1);
});
