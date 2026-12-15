import { test } from "node:test";
import assert from "node:assert/strict";
import { indexXml } from "@ooxml-editor/opc-patch";
import { formatRange, numPrElement, numPrOf, parsePara, setChild, setPPrChild } from "../src/para.js";
import { addBulletDefinition, findBulletNum, levelsOf } from "../src/numbering.js";

const R1 = '<w:rPr><w:rFonts w:ascii="Arial"/><w:color w:val="FF0000"/><w:sz w:val="28"/><w:lang w:val="en-US"/></w:rPr>';
const P = `<w:p><w:pPr><w:jc w:val="left"/></w:pPr><w:r w:rsidR="00A1">${R1}<w:t>Hello world</w:t><w:tab/><w:t>x</w:t></w:r><w:r><w:t>!</w:t></w:r></w:p>`;
const wf = (s: string) => indexXml(`<r xmlns:w="w">${s}</r>`);

test("bold on a selection splits the run at both edges and changes only w:b", () => {
  const out = formatRange(parsePara(P), 6, 11, "w:b", true);
  const boldRPr = '<w:rPr><w:rFonts w:ascii="Arial"/><w:b/><w:color w:val="FF0000"/><w:sz w:val="28"/><w:lang w:val="en-US"/></w:rPr>';
  assert.equal(out, `<w:p><w:pPr><w:jc w:val="left"/></w:pPr><w:r w:rsidR="00A1">${R1}<w:t xml:space="preserve">Hello </w:t></w:r><w:r w:rsidR="00A1">${boldRPr}<w:t>world</w:t></w:r><w:r w:rsidR="00A1">${R1}<w:tab/><w:t>x</w:t></w:r><w:r><w:t>!</w:t></w:r></w:p>`);
  assert.equal(parsePara(out).text, "Hello world\tx!");
  wf(out);
});

test("a selection over two runs and a tab; a run with no w:rPr gets one", () => {
  const out = parsePara(formatRange(parsePara(P), 10, 14, "w:i", true));
  assert.equal(out.text, "Hello world\tx!");
  assert.ok(out.src.includes(`<w:r><w:rPr><w:i/></w:rPr><w:t>!</w:t></w:r>`));
  assert.ok(out.src.includes('<w:rPr><w:rFonts w:ascii="Arial"/><w:i/><w:color w:val="FF0000"/><w:sz w:val="28"/><w:lang w:val="en-US"/></w:rPr><w:t>d</w:t><w:tab/><w:t>x</w:t></w:r>'));
});

test("turning off removes the run's own property, or writes val=0 over a style", () => {
  const b = `<w:p><w:r><w:rPr><w:b/><w:u w:val="single"/></w:rPr><w:t>ab</w:t></w:r></w:p>`;
  assert.equal(formatRange(parsePara(b), 0, 2, "w:b", false), `<w:p><w:r><w:rPr><w:u w:val="single"/></w:rPr><w:t>ab</w:t></w:r></w:p>`);
  assert.equal(formatRange(parsePara(b), 0, 2, "w:u", false), `<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>ab</w:t></w:r></w:p>`);
  const styled = `<w:p><w:r><w:rPr><w:rStyle w:val="Strong"/></w:rPr><w:t>ab</w:t></w:r></w:p>`;
  assert.equal(formatRange(parsePara(styled), 0, 1, "w:b", false, () => true), `<w:p><w:r><w:rPr><w:rStyle w:val="Strong"/><w:b w:val="0"/></w:rPr><w:t>a</w:t></w:r><w:r><w:rPr><w:rStyle w:val="Strong"/></w:rPr><w:t>b</w:t></w:r></w:p>`);
  // Already in the wanted state: untouched.
  assert.equal(formatRange(parsePara(b), 0, 2, "w:b", true), b);
});

test("setChild keeps schema order and other children byte for byte", () => {
  assert.equal(setChild('<w:rPr><w:lang w:val="x"/></w:rPr>', "w:u", '<w:u w:val="single"/>', ["w:b", "w:u", "w:lang"]), '<w:rPr><w:u w:val="single"/><w:lang w:val="x"/></w:rPr>');
  assert.equal(setChild("<w:rPr/>", "w:b", "<w:b/>", ["w:b"]), "<w:rPr><w:b/></w:rPr>");
});

test("numPr: read, set ilvl, add, end", () => {
  const li = parsePara('<w:p><w:pPr><w:pStyle w:val="List"/><w:numPr><w:ilvl w:val="1"/><w:numId w:val="4"/></w:numPr><w:jc w:val="left"/></w:pPr><w:r><w:t>a</w:t></w:r></w:p>');
  assert.deepEqual(numPrOf(li), { numId: "4", ilvl: 1 });
  const plain = parsePara('<w:p><w:pPr><w:pStyle w:val="Body"/><w:jc w:val="left"/></w:pPr><w:r><w:t>a</w:t></w:r></w:p>');
  assert.equal(setPPrChild(plain, "w:numPr", numPrElement("2", 0)), '<w:p><w:pPr><w:pStyle w:val="Body"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr><w:jc w:val="left"/></w:pPr><w:r><w:t>a</w:t></w:r></w:p>');
  assert.equal(setPPrChild(li, "w:numPr", ""), '<w:p><w:pPr><w:pStyle w:val="List"/><w:jc w:val="left"/></w:pPr><w:r><w:t>a</w:t></w:r></w:p>');
  assert.equal(setPPrChild(parsePara("<w:p><w:r><w:t>a</w:t></w:r></w:p>"), "w:numPr", numPrElement("2", 0)), '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr></w:pPr><w:r><w:t>a</w:t></w:r></w:p>');
});

const NUM = `<?xml version="1.0"?><w:numbering xmlns:w="w"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/></w:lvl><w:lvl w:ilvl="1"><w:numFmt w:val="decimal"/></w:lvl></w:abstractNum><w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num></w:numbering>`;

test("numbering: reuse a bullet definition, else add one after the existing ones", () => {
  assert.equal(findBulletNum(NUM), "2");
  assert.deepEqual([...levelsOf(NUM, "1")], [0, 1]);
  const decimalOnly = NUM.replace('w:val="bullet"', 'w:val="lowerRoman"');
  assert.equal(findBulletNum(decimalOnly), null);
  const { text, numId } = addBulletDefinition(decimalOnly);
  assert.equal(numId, "3");
  assert.equal(findBulletNum(text), "3");
  assert.equal(levelsOf(text, "3").size, 9);
  // Every original byte is still there, in order; additions are only inserted.
  const idx = indexXml(text);
  const kids = idx.children(idx.elements.find((e) => e.name === "w:numbering")!).map((k) => k.name);
  assert.deepEqual(kids, ["w:abstractNum", "w:abstractNum", "w:abstractNum", "w:num", "w:num", "w:num"]);
  assert.ok(text.startsWith(decimalOnly.slice(0, decimalOnly.indexOf("<w:num w:numId"))));
});
