import { test } from "node:test";
import assert from "node:assert/strict";
import { indexXml } from "@ooxml-editor/opc-patch";
import { parsePara } from "../src/para.js";
import { paragraphStyles, quickStyles, setCharProp, setParaProp, withAttrs } from "../src/format.js";

const P = '<w:p><w:pPr><w:pStyle w:val="Body"/><w:spacing w:after="120"/><w:rPr><w:spacing w:val="4"/></w:rPr></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="20"/></w:rPr><w:t>Hello world</w:t></w:r></w:p>';
const wf = (s: string) => indexXml(`<r xmlns:w="w">${s}</r>`);

test("style, alignment: one w:pPr child each, in schema order", () => {
  const a = setParaProp(parsePara(P), "jc", "center");
  assert.equal(a, '<w:p><w:pPr><w:pStyle w:val="Body"/><w:spacing w:after="120"/><w:jc w:val="center"/><w:rPr><w:spacing w:val="4"/></w:rPr></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="20"/></w:rPr><w:t>Hello world</w:t></w:r></w:p>');
  assert.equal(setParaProp(parsePara(P), "pStyle", "Heading1"), P.replace("Body", "Heading1"));
  assert.equal(setParaProp(parsePara(P), "pStyle", ""), P.replace('<w:pStyle w:val="Body"/>', ""));
  const bare = setParaProp(parsePara("<w:p><w:r><w:t>x</w:t></w:r></w:p>"), "jc", "right");
  assert.equal(bare, '<w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>');
  assert.throws(() => setParaProp(parsePara(P), "jc", "middle" as never));
  wf(a);
});

test("spacing and indent merge attributes into the existing element", () => {
  const s = setParaProp(parsePara(P), "spacing", { before: 240, line: 360, lineRule: "auto" });
  assert.match(s, /<w:pPr><w:pStyle w:val="Body"\/><w:spacing w:after="120" w:before="240" w:line="360" w:lineRule="auto"\/><w:rPr><w:spacing w:val="4"\/><\/w:rPr>/);
  const i1 = setParaProp(parsePara(P), "ind", { left: 720, firstLine: 360 });
  assert.match(i1, /<w:spacing w:after="120"\/><w:ind w:left="720" w:firstLine="360"\/>/);
  const i2 = setParaProp(parsePara(i1), "ind", { hanging: 200 });
  assert.match(i2, /<w:ind w:left="720" w:hanging="200"\/>/, "hanging replaces firstLine");
  const startEnd = setParaProp(parsePara('<w:p><w:pPr><w:ind w:start="100"/></w:pPr></w:p>'), "ind", { left: 300 });
  assert.match(startEnd, /<w:ind w:start="300"\/>/);
  assert.throws(() => setParaProp(parsePara(P), "spacing", { before: -1 }));
  assert.equal(withAttrs('<w:ind w:left="1"/>', "w:ind", { "w:left": null }), "");
});

test("font, size, colour, highlight on a range split the run and change only that child", () => {
  const sz = setCharProp(parsePara(P), 6, 11, "sz", 32);
  assert.equal(parsePara(sz).text, "Hello world");
  assert.ok(sz.includes('<w:r><w:rPr><w:b/><w:sz w:val="20"/></w:rPr><w:t xml:space="preserve">Hello </w:t></w:r><w:r><w:rPr><w:b/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr><w:t>world</w:t></w:r>'));
  const f = setCharProp(parsePara(P), 0, 5, "rFonts", 'A "B"');
  assert.ok(f.includes('<w:rPr><w:rFonts w:ascii="A &quot;B&quot;" w:hAnsi="A &quot;B&quot;" w:eastAsia="A &quot;B&quot;" w:cs="A &quot;B&quot;"/><w:b/><w:sz w:val="20"/></w:rPr><w:t>Hello</w:t>'));
  const c = setCharProp(parsePara(P), 0, 11, "color", "ff0000");
  assert.ok(c.includes('<w:rPr><w:b/><w:color w:val="FF0000"/><w:sz w:val="20"/></w:rPr><w:t>Hello world</w:t>'));
  const h = setCharProp(parsePara(c), 0, 11, "highlight", "yellow");
  assert.ok(h.includes('<w:sz w:val="20"/><w:highlight w:val="yellow"/></w:rPr>'));
  assert.equal(setCharProp(parsePara(h), 0, 11, "highlight", ""), c, "removing gives the bytes back");
  assert.throws(() => setCharProp(parsePara(P), 0, 2, "color", "red"));
  assert.throws(() => setCharProp(parsePara(P), 0, 2, "highlight", "pink"));
  wf(sz), wf(f), wf(h);
});

test("style list: the file's paragraph styles and Word's shortlist", () => {
  const idx = indexXml('<w:styles xmlns:w="w"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/></w:style><w:style w:type="character" w:styleId="Strong"><w:name w:val="Strong"/></w:style></w:styles>');
  const all = paragraphStyles(idx);
  assert.deepEqual(all.map((s) => s.id), ["Normal", "Heading1"]);
  assert.deepEqual(quickStyles(all), [{ label: "Normal", id: "Normal" }, { label: "Title", id: null }, { label: "Heading 1", id: "Heading1" }, { label: "Heading 2", id: null }, { label: "Heading 3", id: null }]);
});
