import { test } from "node:test";
import assert from "node:assert/strict";
import { indexXml } from "@ooxml-editor/opc-patch";
import { assignOrigins, DocText, readStory } from "../src/story.js";
import { insertText, mergeParas, splitAt } from "../src/para.js";
import { shiftListIndent } from "../src/numbering.js";

const P = (t: string) => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`;
const open = (body: string) => {
  const text = `<w:document xmlns:w="w"><w:body>${body}<w:sectPr/></w:body></w:document>`;
  const idx = indexXml(text);
  const paras = readStory(idx).paras;
  assignOrigins(idx, paras);
  return new DocText(text, paras);
};

test("origins follow the edits, not the text", () => {
  const d = open(P("a") + P("") + P("") + P("b"));
  assert.deepEqual(d.paras.map((p) => p.origin), ["p:0", "p:1", "p:2", "p:3"]);
  // Type in p:0 and press Enter: p:0 touched, one new paragraph after it.
  d.replace(0, 0, [insertText(d.para(0), 1, "x")]);
  d.replace(0, 0, splitAt(d.para(0), 2));
  assert.deepEqual(d.paras.map((p) => p.origin), ["p:0", null, "p:1", "p:2", "p:3"]);
  assert.deepEqual(d.ops.touched, ["p:0"]);
  // Join p:2 onto p:1: both recorded, the result continues p:1.
  d.replace(2, 3, [mergeParas(d.para(2), d.para(3))]);
  assert.deepEqual(d.paras.map((p) => p.origin), ["p:0", null, "p:1", "p:3"]);
  assert.deepEqual(d.ops.touched, ["p:0", "p:1", "p:2"]);
  // Marks for property edits.
  d.replace(3, 3, [d.src(3)], "rpr");
  assert.deepEqual(d.paras[3]!.marks, ["rpr"]);
  // Undo state round-trips.
  const snap = d.snapshot();
  d.replace(0, 0, [P("zz")]);
  d.restore(snap);
  assert.deepEqual(d.ops.touched, ["p:0", "p:1", "p:2", "p:3"]);
});

test("shiftListIndent moves every level's w:ind and nothing else", () => {
  const num = `<w:numbering xmlns:w="w"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl><w:lvl w:ilvl="1"><w:pPr><w:ind w:left="1440" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`;
  const r = shiftListIndent(num, "1", 360)!;
  assert.equal(r.abstractId, "0");
  assert.equal(r.text, num.replace('w:left="720"', 'w:left="1080"').replace('w:left="1440"', 'w:left="1800"'));
  assert.equal(shiftListIndent(num, "1", -1000), null);
});
