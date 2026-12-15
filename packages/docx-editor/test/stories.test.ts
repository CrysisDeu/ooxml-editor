import { test } from "node:test";
import assert from "node:assert/strict";
import { indexXml } from "@ooxml-editor/opc-patch";
import { readRels, resolveInstance, sectionParts } from "../src/stories.js";
import { alignStory, DocText, readStory } from "../src/story.js";
import { EditRefused, insertText, parsePara, deleteRange } from "../src/para.js";

const RELS = `<Relationships xmlns="r"><Relationship Id="rId3" Type="t/header" Target="header1.xml"/><Relationship Id="rId4" Type="t/header" Target="header2.xml"/><Relationship Id="rId7" Type="t/footer" Target="footer1.xml"/><Relationship Id="rX" Type="t/hyperlink" Target="http://x" TargetMode="External"/></Relationships>`;
const DOC = `<w:document xmlns:w="w" xmlns:r="r"><w:body><w:p><w:pPr><w:sectPr><w:headerReference w:type="default" r:id="rId4"/><w:headerReference w:type="first" r:id="rId3"/><w:footerReference w:type="default" r:id="rId7"/></w:sectPr></w:pPr></w:p><w:p/><w:sectPr><w:headerReference w:type="default" r:id="rId3"/></w:sectPr></w:body></w:document>`;

test("section header/footer parts, with inheritance from the previous section", () => {
  const rels = readRels(indexXml(RELS));
  assert.equal(rels.get("rId3"), "word/header1.xml");
  assert.equal(rels.has("rX"), false);
  const secs = sectionParts(DOC, rels);
  assert.deepEqual(secs[0], { header: { default: "word/header2.xml", first: "word/header1.xml" }, footer: { default: "word/footer1.xml" } });
  assert.deepEqual(secs[1], { header: { default: "word/header1.xml", first: "word/header1.xml" }, footer: { default: "word/footer1.xml" } });
  const hb = [{ type: "paragraph" }];
  const model = { body: [{ type: "paragraph" }, { type: "sectionBreak", headers: { default: { body: hb }, first: { body: hb } } }, { type: "paragraph" }], headers: { default: { body: hb } }, footers: {} };
  assert.equal(resolveInstance("section:1:first", "header", model as never, secs)?.part, "word/header1.xml");
  assert.equal(resolveInstance("section:1:default", "header", model as never, secs)?.part, "word/header2.xml");
  assert.equal(resolveInstance("default", "header", model as never, secs)?.part, "word/header1.xml");
});

test("tracked insertions are read-only; text next to them and to deletions goes outside", () => {
  const p = parsePara('<w:p><w:r><w:t xml:space="preserve">Before </w:t></w:r><w:ins w:id="1" w:author="A"><w:r><w:t xml:space="preserve">new </w:t></w:r></w:ins><w:del w:id="2" w:author="A"><w:r><w:delText>old </w:delText></w:r></w:del><w:r><w:t>after</w:t></w:r></w:p>');
  assert.equal(p.text, "Before new after");
  assert.throws(() => insertText(p, 8, "x"), EditRefused);
  assert.throws(() => deleteRange(p, 7, 9), EditRefused);
  const out = insertText(p, 11, "x");
  assert.ok(out.includes('<w:ins w:id="1" w:author="A"><w:r><w:t xml:space="preserve">new </w:t></w:r></w:ins><w:del w:id="2" w:author="A"><w:r><w:delText>old </w:delText></w:r></w:del><w:r><w:t>xafter</w:t></w:r>'));
  assert.ok(insertText(p, 7, "y").includes("Before y</w:t></w:r><w:ins"));
});

test("p-docx: a page break the renderer gives to the previous paragraph is the next one's when only that one has it", () => {
  // POI bug57031.docx: an empty paragraph, then one holding only a page break and a VML line, then a table.
  const xml = `<w:document xmlns:w="w"><w:body><w:p/><w:p><w:r><w:br w:type="page"/></w:r><w:r><w:pict/></w:r></w:p><w:tbl><w:tr><w:tc><w:p><w:r><w:t>cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p><w:r><w:t>after</w:t></w:r></w:p></w:body></w:document>`;
  const idx = indexXml(xml);
  const story = readStory(idx);
  const doc = new DocText(xml, story.paras);
  const para = (text: string) => ({ type: "paragraph", runs: text ? [{ type: "text", text }] : [] });
  const model = [para(""), { type: "pageBreak", sameParagraphAsPrevious: true }, { type: "table", rows: [{ cells: [{ content: [para("cell")] }] }] }, para("after")];
  const place = alignStory(story.blocks, model as never, doc);
  assert.equal(place.get("2.0.0.0")?.i, 2, "the table's cell paragraph");
  assert.equal(place.get("3")?.i, 3, "the paragraph after the table");
  // Control: a break that is the previous paragraph's own stays with it.
  const own = `<w:document xmlns:w="w"><w:body><w:p><w:r><w:t>a</w:t><w:br w:type="page"/></w:r></w:p><w:p><w:r><w:t>b</w:t></w:r></w:p></w:body></w:document>`;
  const st2 = readStory(indexXml(own));
  const p2 = alignStory(st2.blocks, [para("a"), { type: "pageBreak", sameParagraphAsPrevious: true }, para("b")] as never, new DocText(own, st2.paras));
  assert.equal(p2.get("2")?.i, 1);
});

test("p-docx: what follows a page break in its paragraph may come as a paragraph of its own", () => {
  // POI stress010.docx: a break then a drawing, then a paragraph holding only a break; the renderer
  // gives each break's remainder (the drawing, the empty mark) as an empty paragraph.
  const xml = `<w:document xmlns:w="w"><w:body><w:p><w:r><w:t>a</w:t></w:r></w:p><w:p><w:r><w:br w:type="page"/></w:r><w:r><w:pict/></w:r></w:p><w:p><w:r><w:br w:type="page"/></w:r></w:p><w:p><w:r><w:t>b</w:t></w:r></w:p></w:body></w:document>`;
  const story = readStory(indexXml(xml));
  const para = (text: string) => ({ type: "paragraph", runs: text ? [{ type: "text", text }] : [] });
  const brk = { type: "pageBreak" };
  const place = alignStory(story.blocks, [para("a"), brk, para(""), brk, para(""), para("b")] as never, new DocText(xml, story.paras));
  assert.deepEqual([0, 2, 4, 5].map((k) => place.get(String(k))?.i), [0, 1, 2, 3]);
  // Control: an empty paragraph after a break-only one is its own paragraph.
  const x2 = `<w:document xmlns:w="w"><w:body><w:p><w:r><w:br w:type="page"/></w:r></w:p><w:p/><w:p><w:r><w:t>b</w:t></w:r></w:p></w:body></w:document>`;
  const s2 = readStory(indexXml(x2));
  const p2 = alignStory(s2.blocks, [brk, para(""), para("b")] as never, new DocText(x2, s2.paras));
  assert.deepEqual([1, 2].map((k) => p2.get(String(k))?.i), [1, 2]);
});

test("p-docx: a body of empty paragraphs only (no drawn line anywhere) still gets carets, from the top margin", async () => {
  // POI Headers.docx: typing went nowhere, with no notice.
  const { placeEmpty } = await import("../src/layout.js");
  const pages = [{ page: 0, lines: [], positions: [] }] as never as Parameters<typeof placeEmpty>[0];
  const hint = (i: number) => ({ i, dx: 0, align: "left", above: 0, parent: 1 });
  placeEmpty(pages, [hint(0), hint(2)], () => ({ left: 96, right: 700, top: 72, bottom: 1000 }), () => 1);
  const pos = pages[0]!.positions;
  assert.deepEqual(pos.map((p) => [p.i, p.x, p.estimated]), [[0, 96, true], [2, 96, true]]);
  assert.ok(pos[0]!.y >= 72 && pos[1]!.y > pos[0]!.y);
  // Control: with a drawn line elsewhere, an empty paragraph keeps being placed next to it, not at the margin.
  const L = { page: 0, i: 1, y: 300, h: 20, stops: [], left: 120, right: 400 };
  const p2 = [{ page: 0, lines: [L], positions: [] }] as never as Parameters<typeof placeEmpty>[0];
  placeEmpty(p2, [hint(2)], () => ({ left: 96, right: 700, top: 72, bottom: 1000 }), () => 1);
  assert.equal(p2[0]!.positions[0]!.y, 320);
});
