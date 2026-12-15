import { test } from "node:test";
import assert from "node:assert/strict";
import { indexXml } from "@ooxml-editor/opc-patch";
import { parsePara } from "../src/para.js";
import { deleteTracked, insertTracked, listRevisions, markMark, resolveIn, trackPPr, trackRPr, type Reviser } from "../src/track.js";

const rev = (start = 10): Reviser => {
  let n = start;
  return { id: () => String(++n), author: "Ann", date: "2026-12-10T20:00:00Z", own: new Set() };
};
const A = ' w:author="Ann" w:date="2026-12-10T20:00:00Z"';
const P = '<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Hello world</w:t></w:r></w:p>';
const wf = (s: string) => indexXml(`<r xmlns:w="w">${s}</r>`);

test("typing tracked: a w:ins with the run's format, then more typing goes into the same w:ins", () => {
  const r = rev();
  const a = insertTracked(parsePara(P), 5, ",", r);
  assert.equal(a, `<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Hello</w:t></w:r><w:ins w:id="11"${A}><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">,</w:t></w:r></w:ins><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve"> world</w:t></w:r></w:p>`);
  const b = insertTracked(parsePara(a), 6, " dear", r);
  assert.equal(parsePara(b).text, "Hello, dear world");
  assert.equal((b.match(/<w:ins /g) ?? []).length, 1, "one insertion");
  wf(b);
  // Someone else's insertion stays read-only.
  const other = `<w:p><w:ins w:id="3" w:author="Bob" w:date="2026-01-01T00:00:00Z"><w:r><w:t>abc</w:t></w:r></w:ins></w:p>`;
  assert.throws(() => deleteTracked(parsePara(other), 0, 2, rev()), /tracked insertion/);
  // At its edge typing goes outside it, as a new insertion of ours.
  const c = insertTracked(parsePara(other), 3, "d", rev());
  assert.match(c, /<\/w:ins><w:ins w:id="11"[^>]*><w:r><w:t xml:space="preserve">d<\/w:t><\/w:r><\/w:ins><\/w:p>$/);
});

test("deleting tracked: runs move into w:del as w:delText; our own inserted text goes for real", () => {
  const r = rev();
  const d = deleteTracked(parsePara(P), 0, 6, r);
  assert.equal(d, `<w:p><w:del w:id="11"${A}><w:r><w:rPr><w:b/></w:rPr><w:delText xml:space="preserve">Hello </w:delText></w:r></w:del><w:r><w:rPr><w:b/></w:rPr><w:t>world</w:t></w:r></w:p>`);
  assert.equal(parsePara(d).text, "world");
  // Backspace twice next to it: one w:del.
  const d2 = deleteTracked(parsePara(deleteTracked(parsePara(P), 5, 6, r)), 4, 5, r);
  assert.equal((d2.match(/<w:del /g) ?? []).length, 1, d2);
  assert.equal(parsePara(d2).text, "Hellworld");
  const typed = insertTracked(parsePara(P), 11, "!!", r);
  const back = deleteTracked(parsePara(typed), 11, 13, r);
  assert.equal(back, P, "deleting our own insertion removes it");
  wf(d), wf(d2);
});

test("format and paragraph changes record the old properties; marks of Enter and joins", () => {
  const r = rev();
  assert.equal(trackRPr("<w:rPr><w:b/></w:rPr>", "<w:rPr><w:b/><w:i/></w:rPr>", r), `<w:rPr><w:b/><w:i/><w:rPrChange w:id="11"${A}><w:rPr><w:b/></w:rPr></w:rPrChange></w:rPr>`);
  assert.equal(trackRPr("", "<w:rPr><w:i/></w:rPr>", r), `<w:rPr><w:i/><w:rPrChange w:id="12"${A}><w:rPr/></w:rPrChange></w:rPr>`);
  const before = parsePara('<w:p><w:pPr><w:jc w:val="left"/><w:rPr><w:b/></w:rPr></w:pPr></w:p>');
  const pp = trackPPr(before, '<w:p><w:pPr><w:jc w:val="center"/><w:rPr><w:b/></w:rPr></w:pPr></w:p>', r);
  assert.equal(pp, `<w:p><w:pPr><w:jc w:val="center"/><w:rPr><w:b/></w:rPr><w:pPrChange w:id="13"${A}><w:pPr><w:jc w:val="left"/></w:pPr></w:pPrChange></w:pPr></w:p>`);
  assert.equal(markMark(parsePara("<w:p><w:r><w:t>x</w:t></w:r></w:p>"), "ins", r), `<w:p><w:pPr><w:rPr><w:ins w:id="14"${A}/></w:rPr></w:pPr><w:r><w:t>x</w:t></w:r></w:p>`);
  assert.equal(markMark(before, "del", r), `<w:p><w:pPr><w:jc w:val="left"/><w:rPr><w:del w:id="15"${A}/><w:b/></w:rPr></w:pPr></w:p>`);
  wf(pp);
});

test("accept and reject each kind, and the list of revisions", () => {
  const r = rev();
  const ins = insertTracked(parsePara(P), 5, ",", r); // id 11
  const del = deleteTracked(parsePara(ins), 6, 12, r); // id 12
  const list = listRevisions([del]);
  assert.deepEqual(list.map((x) => [x.id, x.kind, x.author, x.text]), [["11", "insert", "Ann", ","], ["12", "delete", "Ann", " world"]]);
  const accIns = resolveIn(del, "11", true).src;
  assert.ok(!accIns.includes("<w:ins "));
  assert.equal(parsePara(accIns).text, "Hello,");
  const rejIns = resolveIn(del, "11", false).src;
  assert.equal(parsePara(rejIns).text, "Hello");
  const accDel = resolveIn(del, "12", true).src;
  assert.ok(!accDel.includes("world"));
  const rejDel = resolveIn(del, "12", false).src;
  assert.equal(parsePara(rejDel).text, "Hello, world");
  assert.equal(resolveIn(resolveIn(del, "12", false).src, "11", false).src.replace(/<\/w:t><\/w:r><w:r><w:rPr><w:b\/><\/w:rPr><w:t xml:space="preserve">/g, ""), P.replace("<w:t>", "<w:t>"), "rejecting both: the original text");
  // Format change rejected: the old properties come back.
  const fmt = `<w:p><w:r><w:rPr><w:b/><w:i/><w:rPrChange w:id="5"${A}><w:rPr><w:b/></w:rPr></w:rPrChange></w:rPr><w:t>x</w:t></w:r></w:p>`;
  assert.equal(resolveIn(fmt, "5", false).src, "<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>x</w:t></w:r></w:p>");
  assert.equal(resolveIn(fmt, "5", true).src, "<w:p><w:r><w:rPr><w:b/><w:i/></w:rPr><w:t>x</w:t></w:r></w:p>");
  const pfmt = `<w:p><w:pPr><w:jc w:val="center"/><w:pPrChange w:id="6"${A}><w:pPr/></w:pPrChange></w:pPr></w:p>`;
  assert.equal(resolveIn(pfmt, "6", false).src, "<w:p></w:p>");
  // Paragraph marks: accepting a deleted mark (or rejecting an inserted one) joins.
  const m = markMark(parsePara("<w:p><w:r><w:t>x</w:t></w:r></w:p>"), "del", r);
  const id = /w:id="(\d+)"/.exec(m)![1]!;
  assert.deepEqual(resolveIn(m, id, true), { src: "<w:p><w:r><w:t>x</w:t></w:r></w:p>", join: true });
  assert.deepEqual(resolveIn(m, id, false), { src: "<w:p><w:r><w:t>x</w:t></w:r></w:p>", join: false });
});
