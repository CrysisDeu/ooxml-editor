import { test } from "node:test";
import assert from "node:assert/strict";
import { indexXml } from "@ooxml-editor/opc-patch";
import { applyParaFormat, applyRunFormat, formatParas, formatRuns, wholeBody } from "../src/format.js";
import { applyBody, parseBody } from "../src/txbody.js";

test("applyRunFormat: b, i, u, sz as attributes; colour as a fill in schema order (after a:ln, before a:latin)", () => {
  assert.equal(applyRunFormat("", { kind: "b", on: true }), '<a:rPr b="1"/>');
  assert.equal(applyRunFormat('<a:rPr lang="en-US" b="0"/>', { kind: "b", on: true }), '<a:rPr b="1" lang="en-US"/>');
  assert.equal(applyRunFormat('<a:rPr lang="en-US"/>', { kind: "u", on: false }), '<a:rPr u="none" lang="en-US"/>');
  assert.equal(applyRunFormat('<a:rPr lang="en-US"/>', { kind: "sz", pt: 24 }), '<a:rPr sz="2400" lang="en-US"/>');
  const src = '<a:rPr lang="zh-CN"><a:ln w="1"/><a:effectLst/><a:latin typeface="Arial"/></a:rPr>';
  assert.equal(applyRunFormat(src, { kind: "color", rgb: "c00000" }), '<a:rPr lang="zh-CN"><a:ln w="1"/><a:solidFill><a:srgbClr val="C00000"/></a:solidFill><a:effectLst/><a:latin typeface="Arial"/></a:rPr>');
  // An existing fill is replaced, not doubled.
  assert.equal(applyRunFormat('<a:rPr><a:solidFill><a:schemeClr val="accent1"/></a:solidFill><a:latin typeface="X"/></a:rPr>', { kind: "color", rgb: "00B050" }), '<a:rPr><a:solidFill><a:srgbClr val="00B050"/></a:solidFill><a:latin typeface="X"/></a:rPr>');
  assert.throws(() => applyRunFormat("", { kind: "color", rgb: "red" }));
});

test("applyParaFormat: alignment, line spacing, bullets in CT_TextParagraphProperties order", () => {
  assert.equal(applyParaFormat("", { kind: "algn", value: "ctr" }), '<a:pPr algn="ctr"/>');
  assert.equal(applyParaFormat('<a:pPr lvl="1"><a:spcBef><a:spcPts val="600"/></a:spcBef></a:pPr>', { kind: "lnSpc", pct: 150 }), '<a:pPr lvl="1"><a:lnSpc><a:spcPct val="150000"/></a:lnSpc><a:spcBef><a:spcPts val="600"/></a:spcBef></a:pPr>');
  const b = applyParaFormat('<a:pPr><a:lnSpc><a:spcPct val="90000"/></a:lnSpc><a:buNone/><a:defRPr/></a:pPr>', { kind: "bullet", value: "char" });
  assert.equal(b, '<a:pPr indent="-342900" marL="342900"><a:lnSpc><a:spcPct val="90000"/></a:lnSpc><a:buFont typeface="Arial"/><a:buChar char="&#8226;"/><a:defRPr/></a:pPr>');
  assert.match(applyParaFormat(b, { kind: "bullet", value: "num" }), /<a:buFont typeface="\+mj-lt"\/><a:buAutoNum type="arabicPeriod"\/><a:defRPr\/>/);
  assert.match(applyParaFormat(b, { kind: "bullet", value: "none" }), /<a:spcPct val="90000"\/><\/a:lnSpc><a:buNone\/><a:defRPr\/>/);
});

const SLIDE = (body: string) => `<p:sld xmlns:a="a" xmlns:p="p"><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="t"/></p:nvSpPr><p:txBody><a:bodyPr/><a:lstStyle/>${body}</p:txBody></p:sp></p:spTree></p:cSld></p:sld>`;

test("formatRuns on a selection splits the run at its ends and records the paragraph", () => {
  const text = SLIDE('<a:p><a:r><a:rPr lang="en-US"/><a:t>Hello 中文 world</a:t></a:r></a:p><a:p><a:r><a:t>two</a:t></a:r></a:p>');
  const idx = indexXml(text);
  const body = parseBody(idx, idx.elements.find((e) => e.name === "p:sp")!);
  formatRuns(body, { p: 0, o: 6 }, { p: 0, o: 8 }, { kind: "b", on: true });
  const out = applyBody(text, body);
  assert.ok(out.includes('<a:r><a:rPr lang="en-US"/><a:t>Hello </a:t></a:r><a:r><a:rPr b="1" lang="en-US"/><a:t>中文</a:t></a:r><a:r><a:rPr lang="en-US"/><a:t> world</a:t></a:r>'), out);
  assert.ok(out.includes("<a:p><a:r><a:t>two</a:t></a:r></a:p>"), "the other paragraph is untouched");
  assert.deepEqual([...body.touched], [0]);
});

test("formatRuns on the whole body formats every run and the end marks; formatParas every paragraph", () => {
  const text = SLIDE('<a:p><a:r><a:rPr lang="en-US"/><a:t>a</a:t></a:r><a:endParaRPr lang="en-US"/></a:p><a:p><a:endParaRPr lang="en-US"/></a:p>');
  const idx = indexXml(text);
  const body = parseBody(idx, idx.elements.find((e) => e.name === "p:sp")!);
  const [a, b] = wholeBody(body);
  formatRuns(body, a, b, { kind: "sz", pt: 32 });
  formatParas(body, a, b, { kind: "algn", value: "r" });
  const out = applyBody(text, body);
  assert.ok(out.includes('<a:p><a:pPr algn="r"/><a:r><a:rPr sz="3200" lang="en-US"/><a:t>a</a:t></a:r><a:endParaRPr sz="3200" lang="en-US"/></a:p><a:p><a:pPr algn="r"/><a:endParaRPr sz="3200" lang="en-US"/></a:p>'), out);
  assert.deepEqual([...body.touched].sort(), [0, 1]);
});
