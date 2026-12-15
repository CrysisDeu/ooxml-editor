import { test } from "node:test";
import assert from "node:assert/strict";
import { indexXml } from "@ooxml-editor/opc-patch";
import { applyBody, findShape, insertLineBreak, parseBody, plainText, replaceText, splitParagraph, deleteRange, emptiedText } from "../src/txbody.js";

const NS = 'xmlns:a="a" xmlns:p="p"';
const slide = (body: string, id = "2") =>
  `<?xml version="1.0"?>\n<p:sld ${NS}><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="${id}" name="T"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/>${body}</p:sp><p:sp><p:nvSpPr><p:cNvPr id="9" name="Other"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:p><a:r><a:t>keep</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>`;

function open(xml: string) {
  const idx = indexXml(xml);
  const sp = findShape(idx, "2")!;
  return { xml, body: parseBody(idx, sp) };
}
/** Assert the output differs from the input only inside shape 2's txBody (or sp). */
function onlyInside(before: string, after: string, tag = "p:txBody") {
  const a = indexXml(before), b = indexXml(after);
  const ea = a.elements.find((e) => e.name === tag)!, eb = b.elements.find((e) => e.name === tag)!;
  assert.equal(after.slice(0, eb.start), before.slice(0, ea.start));
  assert.equal(after.slice(eb.end), before.slice(ea.end));
}

const TWO_RUNS = `<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" b="1"/><a:t>Hello </a:t></a:r><a:r><a:rPr lang="en-US" i="1"><a:ea typeface="SimSun"/></a:rPr><a:t>World</a:t></a:r><a:fld id="{X}" type="slidenum"><a:rPr lang="en-US"/><a:t>3</a:t></a:fld><a:endParaRPr lang="en-US"/></a:p></p:txBody>`;

test("typing inside and at run boundaries keeps run properties", () => {
  const { xml, body } = open(slide(TWO_RUNS));
  assert.equal(plainText(body), "Hello World3");
  replaceText(body, { p: 0, o: 2 }, { p: 0, o: 2 }, "&<"); // inside run 1
  replaceText(body, { p: 0, o: 8 }, { p: 0, o: 8 }, "X"); // boundary after "Hello &<" ... still run 1 end
  const out = applyBody(xml, body);
  onlyInside(xml, out);
  assert.match(out, /<a:r><a:rPr lang="en-US" b="1"\/><a:t>He&amp;&lt;llo X<\/a:t><\/a:r>/);
  assert.match(out, /<a:rPr lang="en-US" i="1"><a:ea typeface="SimSun"\/><\/a:rPr><a:t>World<\/a:t>/);
  assert.ok(out.includes('<a:fld id="{X}" type="slidenum"><a:rPr lang="en-US"/><a:t>3</a:t></a:fld>'));
  assert.ok(out.includes('<a:pPr algn="ctr"/>'));
  indexXml(out);
});

test("Enter copies pPr and endParaRPr; Shift+Enter makes an a:br with the run's rPr", () => {
  const { xml, body } = open(slide(TWO_RUNS));
  let pos = splitParagraph(body, { p: 0, o: 5 });
  pos = replaceText(body, pos, pos, "!");
  insertLineBreak(body, { p: 1, o: 1 });
  const out = applyBody(xml, body);
  onlyInside(xml, out);
  assert.equal((out.match(/<a:pPr algn="ctr"\/>/g) ?? []).length, 2);
  assert.equal((out.match(/<a:endParaRPr lang="en-US"\/>/g) ?? []).length, 2);
  assert.match(out, /<a:t>Hello<\/a:t><\/a:r><a:endParaRPr/);
  assert.match(out, /<a:t>!<\/a:t><\/a:r><a:br><a:rPr lang="en-US" b="1"\/><\/a:br><a:r><a:rPr lang="en-US" b="1"\/><a:t> <\/a:t>/);
});

test("an empty placeholder gets a new run from its endParaRPr", () => {
  const { xml, body } = open(slide(`<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="zh-CN" altLang="en-US" sz="2400"/></a:p></p:txBody>`));
  replaceText(body, { p: 0, o: 0 }, { p: 0, o: 0 }, "标题");
  const out = applyBody(xml, body);
  onlyInside(xml, out);
  assert.ok(out.includes('<a:p><a:r><a:rPr lang="zh-CN" altLang="en-US" sz="2400"/><a:t>标题</a:t></a:r><a:endParaRPr lang="zh-CN" altLang="en-US" sz="2400"/></a:p>'));
});

test("a shape with no txBody gets one; only the p:sp changes", () => {
  const { xml, body } = open(slide(""));
  replaceText(body, { p: 0, o: 0 }, { p: 0, o: 0 }, "new");
  const out = applyBody(xml, body);
  onlyInside(xml, out, "p:sp");
  assert.ok(out.includes("<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>new</a:t></a:r></a:p></p:txBody></p:sp>"));
});

test("deleting across paragraphs merges them; untouched paragraphs keep their bytes", () => {
  const three = `<p:txBody><a:bodyPr/><a:p><a:r><a:t>one</a:t></a:r></a:p>\n  <a:p><a:r><a:t>two</a:t></a:r></a:p>\n  <a:p><a:r><a:t>thr&#x65;e</a:t></a:r></a:p></p:txBody>`;
  const { xml, body } = open(slide(three));
  assert.equal(plainText(body), "one\ntwo\nthree");
  deleteRange(body, { p: 0, o: 3 }, { p: 1, o: 1 });
  const out = applyBody(xml, body);
  onlyInside(xml, out);
  assert.ok(out.includes("<a:p><a:r><a:t>one</a:t></a:r><a:r><a:t>wo</a:t></a:r></a:p>\n  <a:p><a:r><a:t>thr&#x65;e</a:t></a:r></a:p>"));
});

test("undoing to the same text gives back the same part text", () => {
  const { xml, body } = open(slide(TWO_RUNS));
  const end = replaceText(body, { p: 0, o: 0 }, { p: 0, o: 0 }, "zz");
  deleteRange(body, { p: 0, o: 0 }, end);
  // dirty paragraphs are regenerated: same text and atoms, so the source is equal here
  assert.equal(applyBody(xml, body), xml);
});

test("emptiedText hides the shape's text and nothing else", () => {
  const { xml, body } = open(slide(TWO_RUNS));
  const out = emptiedText(xml, body);
  onlyInside(xml, out);
  assert.ok(out.includes("<a:lstStyle/><a:p/></p:txBody>"));
  assert.ok(out.includes("<a:t>keep</a:t>"));
});

test("the op log names exactly the paragraphs an edit changed, merged, removed or created (review 2, P2)", () => {
  const four = `<p:txBody><a:bodyPr/><a:p><a:r><a:t>one</a:t></a:r></a:p><a:p><a:r><a:t>two</a:t></a:r></a:p><a:p><a:r><a:t>three</a:t></a:r></a:p><a:p><a:r><a:t>four</a:t></a:r></a:p></p:txBody>`;
  // a selection from the end of "two" to the end of "three": two merged, three removed
  let { body } = open(slide(four));
  deleteRange(body, { p: 1, o: 3 }, { p: 2, o: 5 });
  assert.deepEqual([...body.touched].sort(), [1, 2]);
  assert.deepEqual(body.paras.map((p) => p.key), [0, 1, 3]);
  // typing touches its paragraph only; Enter adds a paragraph with no key
  ({ body } = open(slide(four)));
  replaceText(body, { p: 3, o: 4 }, { p: 3, o: 4 }, "!");
  splitParagraph(body, { p: 0, o: 1 });
  assert.deepEqual([...body.touched].sort(), [0, 3]);
  assert.deepEqual(body.paras.map((p) => p.key), [0, null, 1, 2, 3]);
  // an empty insertion (a cancelled composition) touches nothing
  ({ body } = open(slide(four)));
  replaceText(body, { p: 2, o: 1 }, { p: 2, o: 1 }, "");
  assert.equal(body.touched.size, 0);
});

test("select all and retype keeps the first run's format (review 4, finding 8)", () => {
  for (const [a, b] of [[{ p: 0, o: 0 }, { p: 0, o: 11 }]] as const) {
    const { xml, body } = open(slide(TWO_RUNS));
    replaceText(body, a, b, "Replaced");
    const out = applyBody(xml, body);
    assert.ok(out.includes('<a:r><a:rPr lang="en-US" b="1"/><a:t>Replaced</a:t></a:r>'), out);
  }
  const two = `<p:txBody><a:bodyPr/><a:p><a:r><a:rPr lang="en-GB" sz="1000"/><a:t>one</a:t></a:r></a:p><a:p><a:r><a:rPr lang="en-GB" sz="2000"/><a:t>two</a:t></a:r></a:p></p:txBody>`;
  const { xml, body } = open(slide(two));
  replaceText(body, { p: 0, o: 0 }, { p: 1, o: 3 }, "X");
  assert.ok(applyBody(xml, body).includes('<a:p><a:r><a:rPr lang="en-GB" sz="1000"/><a:t>X</a:t></a:r></a:p>'));
});

test("review 6 sweep: Enter at the end of a linked run does not carry the link into the new paragraph", () => {
  const LINK = `<p:txBody><a:bodyPr/><a:p><a:r><a:rPr lang="en-US"><a:hlinkClick r:id="rId5"/></a:rPr><a:t>site</a:t></a:r></a:p></p:txBody>`;
  const { xml, body } = open(slide(LINK));
  const pos = splitParagraph(body, { p: 0, o: 4 });
  replaceText(body, pos, pos, "next");
  const out = applyBody(xml, body);
  assert.equal((out.match(/hlinkClick/g) ?? []).length, 1, out);
  assert.match(out, /<a:r><a:rPr lang="en-US"><\/a:rPr><a:t>next<\/a:t><\/a:r>/);
});

test("p-pptx: Enter in a paragraph whose end mark is linked gives the new paragraph an unlinked end mark", () => {
  // POI PPTWithAttachments.pptm: every run and the a:endParaRPr carry the same a:hlinkClick.
  const L = `<a:hlinkClick r:id="rId4" action="ppaction://hlinkfile"/>`;
  const LINK = `<p:txBody><a:bodyPr/><a:p><a:r><a:rPr lang="ru-RU" i="1">${L}</a:rPr><a:t>ahold</a:t></a:r><a:endParaRPr lang="ru-RU" i="1">${L}</a:endParaRPr></a:p></p:txBody>`;
  for (const o of [5, 2, 0]) {
    const { xml, body } = open(slide(LINK));
    const pos = splitParagraph(body, { p: 0, o });
    replaceText(body, pos, pos, "new");
    const out = applyBody(xml, body);
    // The original's run link and end mark; the moved tail keeps its run's link; no new end-mark link.
    const ends = [...out.matchAll(/<a:endParaRPr\b[\s\S]*?(?:\/>|<\/a:endParaRPr>)/g)].map((m) => m[0]);
    assert.equal(ends.length, 2, out);
    assert.ok(ends[0]!.includes("hlinkClick"), `the original end mark keeps its link (o=${o}): ${out}`);
    assert.ok(!ends[1]!.includes("hlinkClick"), `the new end mark has none (o=${o}): ${out}`);
    assert.equal(ends[1], `<a:endParaRPr lang="ru-RU" i="1"></a:endParaRPr>`);
  }
});

test("review 6 sweep: text typed over a deleted range takes a format from that range, not from a run after it", () => {
  const B = `<p:txBody><a:bodyPr/><a:p><a:endParaRPr/></a:p><a:p><a:endParaRPr/></a:p><a:p><a:r><a:rPr lang="en-US" sz="2800"/><a:t>later</a:t></a:r></a:p></p:txBody>`;
  const { xml, body } = open(slide(B));
  replaceText(body, { p: 0, o: 0 }, { p: 1, o: 0 }, "j");
  const out = applyBody(xml, body);
  assert.doesNotMatch(out.slice(0, out.indexOf("later")), /sz="2800"[^]*<a:t>j/, out);
});
