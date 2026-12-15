import { test } from "node:test";
import assert from "node:assert/strict";
import { indexXml } from "@ooxml-editor/opc-patch";
import { deleteRange, EditRefused, insertText, mergeParas, parsePara, splitAt } from "../src/para.js";
import { DocText } from "../src/story.js";

const PPR = '<w:pPr><w:pStyle w:val="Body"/><w:jc w:val="center"/><w:rPr><w:ins w:id="9" w:author="a"/><w:b/><w:lang w:eastAsia="zh-CN"/></w:rPr></w:pPr>';
const R1 = '<w:rPr><w:b/><w:color w:val="FF0000"/></w:rPr>';
const R2 = '<w:rPr><w:i/><w:rFonts w:eastAsia="SimSun"/></w:rPr>';
const P = `<w:p w14:paraId="1A2B3C4D" w14:textId="77777777" w:rsidR="00AA">${PPR}<w:r>${R1}<w:t xml:space="preserve">Hello </w:t></w:r><w:bookmarkStart w:id="0" w:name="b"/><w:r>${R2}<w:t>W&amp;rld</w:t><w:tab/><w:t>x</w:t></w:r><w:bookmarkEnd w:id="0"/></w:p>`;

const ok = (src: string) => indexXml(`<root xmlns:w="w" xmlns:w14="w14">${src}</root>`);

test("visible text follows the model: w:t, w:tab, entities", () => {
  const p = parsePara(P);
  assert.equal(p.text, "Hello W&rld\tx");
  assert.deepEqual(p.segs.map((s) => [s.kind, s.off, s.len]), [["text", 0, 6], ["text", 6, 5], ["atom", 11, 1], ["text", 12, 1]]);
});

test("typing keeps every w:rPr byte for byte and escapes", () => {
  const p = parsePara(P);
  const a = insertText(p, 2, "<中>");
  assert.ok(a.includes(`<w:r>${R1}<w:t xml:space="preserve">He&lt;中&gt;llo </w:t></w:r>`));
  assert.ok(a.includes(R2) && a.includes(PPR));
  // At a run boundary the text joins the run on the left.
  const b = parsePara(insertText(p, 6, "Y"));
  assert.equal(b.text, "Hello YW&rld\tx");
  assert.ok(b.src.includes(`${R1}<w:t xml:space="preserve">Hello Y</w:t>`));
  // A space at the edge of a w:t without xml:space gets it.
  const c = insertText(p, 13, " ");
  assert.ok(c.includes('<w:t xml:space="preserve">x </w:t>'));
  ok(a);
  ok(c);
});

test("deleting text and atoms", () => {
  const p = parsePara(P);
  const d = parsePara(deleteRange(p, 4, 12));
  assert.equal(d.text, "Hellx");
  assert.ok(!d.src.includes("<w:tab/>"));
  assert.ok(d.src.includes(R1) && d.src.includes(R2) && d.src.includes('<w:bookmarkStart w:id="0" w:name="b"/>'));
  ok(d.src);
});

test("Enter splits w:p: pPr verbatim on both (the left mark without its revision), rPr verbatim, new paragraph has no paraId", () => {
  const p = parsePara(P);
  const [l, r] = splitAt(p, 8);
  assert.equal(parsePara(l).text, "Hello W&");
  assert.equal(parsePara(r).text, "rld\tx");
  // Review 8, finding 12: the original mark (its w:ins w:id="9") stays on the right half only.
  assert.ok(l.startsWith('<w:p w14:paraId="1A2B3C4D" w14:textId="77777777" w:rsidR="00AA">' + PPR.replace('<w:ins w:id="9" w:author="a"/>', "")));
  assert.ok(r.startsWith('<w:p w:rsidR="00AA">' + PPR + `<w:r>${R2}<w:t xml:space="preserve">rld</w:t><w:tab/>`));
  ok(l + r);
  // a19 sweep (docx2python binds the 2010 namespace to wp14:): the new paragraph drops it under any prefix.
  const [, r3] = splitAt(parsePara(P.replace(/w14:/g, "wp14:")), 8);
  assert.ok(r3.startsWith('<w:p w:rsidR="00AA">'), r3.slice(0, 60));
  // At a run boundary: no empty run halves.
  const [l2, r2] = splitAt(p, 6);
  assert.ok(l2.endsWith(`<w:r>${R1}<w:t xml:space="preserve">Hello </w:t></w:r></w:p>`));
  assert.ok(r2.includes(`<w:bookmarkStart w:id="0" w:name="b"/><w:r>${R2}<w:t>W&amp;rld</w:t>`));
  // At the start and end.
  const [l3] = splitAt(p, 0);
  assert.equal(parsePara(l3).text, "");
  const [, r4] = splitAt(p, 13);
  assert.equal(parsePara(r4).text, "");
  assert.ok(r4.startsWith('<w:p w:rsidR="00AA">' + PPR));
});

test("a section break stays on the second half", () => {
  const sect = '<w:sectPr><w:pgSz w:w="12240"/></w:sectPr>';
  const p = parsePara(`<w:p><w:pPr><w:jc w:val="left"/>${sect}</w:pPr><w:r><w:t>ab</w:t></w:r></w:p>`);
  const [l, r] = splitAt(p, 1);
  assert.ok(!l.includes("w:sectPr") && l.includes('<w:jc w:val="left"/>'));
  assert.ok(r.includes(sect));
  assert.throws(() => mergeParas(parsePara(l.replace("<w:pPr>", `<w:pPr>${sect}`)), parsePara(r)), EditRefused);
});

test("typing into an empty paragraph uses the paragraph mark rPr without its revision marks", () => {
  const e = parsePara(`<w:p>${PPR}</w:p>`);
  const s = insertText(e, 0, "新");
  assert.ok(s.includes('</w:pPr><w:r><w:rPr><w:b/><w:lang w:eastAsia="zh-CN"/></w:rPr><w:t xml:space="preserve">新</w:t></w:r></w:p>'));
  const sc = insertText(parsePara('<w:p w14:paraId="1"/>'), 0, "a");
  assert.equal(sc, '<w:p w14:paraId="1"><w:r><w:t xml:space="preserve">a</w:t></w:r></w:p>');
});

test("merge keeps the first pPr and the second paragraph's runs", () => {
  const a = parsePara(`<w:p>${PPR}<w:r>${R1}<w:t>A</w:t></w:r></w:p>`);
  const b = parsePara(`<w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r>${R2}<w:t>B</w:t></w:r></w:p>`);
  const m = mergeParas(a, b);
  assert.equal(m, `<w:p>${PPR}<w:r>${R1}<w:t>A</w:t></w:r><w:r>${R2}<w:t>B</w:t></w:r></w:p>`);
});

test("field results are read-only; field codes and deleted text are not visible", () => {
  const f = parsePara('<w:p><w:r><w:t>Page </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>3</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r><w:del w:id="1"><w:r><w:delText>gone</w:delText></w:r></w:del></w:p>');
  assert.equal(f.text, "Page 3");
  assert.throws(() => deleteRange(f, 5, 6), EditRefused);
  assert.throws(() => splitAt(f, 6), EditRefused);
  assert.equal(parsePara(insertText(f, 5, "#")).text, "Page #3");
});

test("splitting inside a hyperlink cuts the hyperlink in two", () => {
  const h = parsePara('<w:p><w:hyperlink r:id="rId5"><w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t>link</w:t></w:r></w:hyperlink></w:p>');
  const [l, r] = splitAt(h, 2);
  assert.equal(l, '<w:p><w:hyperlink r:id="rId5"><w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t xml:space="preserve">li</w:t></w:r></w:hyperlink></w:p>');
  assert.equal(r, '<w:p><w:hyperlink r:id="rId5"><w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t xml:space="preserve">nk</w:t></w:r></w:hyperlink></w:p>');
  const sdt = parsePara('<w:p><w:sdt><w:sdtPr/><w:sdtContent><w:r><w:t>cc</w:t></w:r></w:sdtContent></w:sdt></w:p>');
  assert.throws(() => splitAt(sdt, 1), EditRefused);
});

test("DocText.replace keeps the other paragraphs' ranges", () => {
  const xml = `<w:document xmlns:w="w"><w:body><w:p><w:r><w:t>one</w:t></w:r></w:p><w:tbl><w:tr><w:tc><w:p><w:r><w:t>cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p><w:r><w:t>two</w:t></w:r></w:p><w:sectPr/></w:body></w:document>`;
  const { doc, story } = DocText.read(xml);
  assert.equal(doc.paras.length, 3);
  assert.equal(story.blocks[1]!.kind, "tbl");
  const [l, r] = splitAt(doc.para(0), 1);
  doc.replace(0, 0, [l, r]);
  assert.deepEqual([0, 1, 2, 3].map((i) => doc.para(i).text), ["o", "ne", "cell", "two"]);
  assert.notEqual(doc.paras[2]!.parent, doc.paras[0]!.parent);
  assert.equal(doc.paras[3]!.parent, doc.paras[0]!.parent);
  indexXml(doc.text);
});

test("typing over a whole run keeps that run's format", () => {
  const p = parsePara(`<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Width</w:t></w:r></w:p>`);
  const out = insertText(parsePara(deleteRange(p, 0, 5)), 0, "X");
  assert.equal(out, `<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>X</w:t></w:r></w:p>`);
});

test("joining after a cross-paragraph delete leaves no empty runs (review 5, finding 16)", () => {
  const a = parsePara('<w:p><w:r><w:t>keep</w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>gone</w:t></w:r></w:p>');
  const b = parsePara('<w:p><w:r><w:t>also</w:t><w:t>x</w:t></w:r><w:r><w:t>tail</w:t></w:r></w:p>');
  const a2 = parsePara(deleteRange(a, 4, 8));
  const b2 = parsePara(deleteRange(b, 0, 5));
  assert.equal(mergeParas(a2, b2), "<w:p><w:r><w:t>keep</w:t></w:r><w:r><w:t>tail</w:t></w:r></w:p>");
});

test("review 6, finding 15: formatting part of a run with a w:rPrChange gives the new pieces their own w:id", async () => {
  const { formatRange } = await import("../src/para.js");
  const p = parsePara(`<w:p><w:r><w:rPr><w:sz w:val="20"/><w:rPrChange w:id="67" w:author="a"><w:rPr/></w:rPrChange></w:rPr><w:t>abcdef</w:t></w:r></w:p>`);
  let id = 100;
  const out = formatRange(p, 2, 4, "w:b", true, () => false, () => String(++id));
  const ids = [...out.matchAll(/<w:rPrChange w:id="(\d+)"/g)].map((m) => m[1]);
  assert.equal(ids.length, 3, out);
  assert.equal(new Set(ids).size, 3, out);
  assert.equal(ids[0], "67");
});

test("review 11 finding 12: typing at the end of a paragraph that ends with a whole field goes after the field", () => {
  const FIELD = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> FORMDROPDOWN </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>';
  const p = parsePara(`<w:p><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">Colour: </w:t></w:r>${FIELD}</w:p>`);
  const out = insertText(p, p.text.length, " end.");
  assert.equal(out, `<w:p><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">Colour: </w:t></w:r>${FIELD}<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve"> end.</w:t></w:r></w:p>`);
  ok(out);
});

test("p-docx: a ruby inside a run counts its base text, read-only; text next to it stays editable", () => {
  // POI integration/stress019.docx writes w:ruby inside w:r (CT_R allows it).
  const src = `<w:p><w:r><w:ruby><w:rubyPr><w:hps w:val="10"/></w:rubyPr><w:rt><w:r><w:t>ふり</w:t></w:r></w:rt><w:rubyBase><w:r><w:t>担当</w:t></w:r></w:rubyBase></w:ruby></w:r><w:r><w:t>abc</w:t></w:r></w:p>`;
  const p = parsePara(src);
  assert.equal(p.text, "担当abc");
  assert.throws(() => insertText(p, 1, "x"), EditRefused);
  assert.ok(insertText(p, 3, "x").includes("<w:t>axbc</w:t>"));
});

test("p-docx: typing into a paragraph that holds only a picture takes that run's look; a hidden run's is not taken", () => {
  // POI 61745.docx: a chart-only paragraph; the new run had no w:rPr where the chart run had one.
  const run = '<w:r><w:rPr><w:noProof/><w:lang w:eastAsia="en-IN"/></w:rPr><w:drawing/></w:r>';
  assert.equal(insertText(parsePara(`<w:p>${run}</w:p>`), 0, "Hi"), `<w:p><w:r><w:rPr><w:noProof/><w:lang w:eastAsia="en-IN"/></w:rPr><w:t xml:space="preserve">Hi</w:t></w:r>${run}</w:p>`);
  const hidden = '<w:r><w:rPr><w:vanish/></w:rPr><w:drawing/></w:r>';
  assert.equal(insertText(parsePara(`<w:p>${hidden}</w:p>`), 0, "Hi"), `<w:p><w:r><w:t xml:space="preserve">Hi</w:t></w:r>${hidden}</w:p>`);
});
