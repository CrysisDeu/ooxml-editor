import { test } from "node:test";
import assert from "node:assert/strict";
import { indexXml } from "@ooxml-editor/opc-patch";
import { findShape } from "../src/txbody.js";
import { insertShape, nextShapeId, readGeometry, referencesTo, removeShape, resizeBox, textBoxXml, toLocal, writeGeometry } from "../src/geometry.js";

const NS = 'xmlns:a="a" xmlns:p="p"';
const sp = (id: number, spPr: string) => `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="S${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>${spPr}<p:txBody><a:bodyPr/><a:p/></p:txBody></p:sp>`;
const slide = (tree: string, extra = "") => `<?xml version="1.0"?>\n<p:sld ${NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${tree}</p:spTree></p:cSld>${extra}</p:sld>`;
const XF = `<p:spPr bwMode="auto"><a:xfrm rot="0"><a:off x="100" y="200" /><a:ext cx='300' cy="400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>`;

function only(before: string, after: string, tag: string, nth = 0) {
  const a = indexXml(before).elements.filter((e) => e.name === tag)[nth]!, b = indexXml(after).elements.filter((e) => e.name === tag)[nth]!;
  assert.equal(after.slice(0, b.start), before.slice(0, a.start));
  assert.equal(after.slice(b.end), before.slice(a.end));
}

test("move/resize rewrites only the x, y, cx, cy values", () => {
  const xml = slide(sp(2, XF) + sp(3, XF));
  const idx = indexXml(xml);
  const g = readGeometry(idx, findShape(idx, "2")!)!;
  assert.deepEqual(g.local, { x: 100, y: 200, cx: 300, cy: 400 });
  const out = writeGeometry(xml, g, toLocal(g, g.local!, { x: 150, y: 250, cx: 310.4, cy: 400 }));
  only(xml, out, "p:spPr");
  assert.ok(out.includes(`<a:xfrm rot="0"><a:off x="150" y="250" /><a:ext cx='310' cy="400"/></a:xfrm>`));
});

test("a shape with an empty p:spPr gets an a:xfrm", () => {
  for (const spPr of ["<p:spPr/>", "<p:spPr></p:spPr>", '<p:spPr bwMode="auto"/>']) {
    const xml = slide(sp(2, spPr));
    const idx = indexXml(xml);
    const g = readGeometry(idx, findShape(idx, "2")!)!;
    const out = writeGeometry(xml, g, { x: 1, y: 2, cx: 3, cy: 4 });
    only(xml, out, "p:spPr");
    assert.match(out, /<p:spPr( bwMode="auto")?><a:xfrm><a:off x="1" y="2"\/><a:ext cx="3" cy="4"\/><\/a:xfrm><\/p:spPr>/);
  }
});

test("a group child moves in its group's child space", () => {
  const grp = `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="5" name="G"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="1000" y="1000"/><a:ext cx="2000" cy="1000"/><a:chOff x="0" y="0"/><a:chExt cx="4000" cy="2000"/></a:xfrm></p:grpSpPr>${sp(6, XF)}</p:grpSp>`;
  const xml = slide(grp);
  const idx = indexXml(xml);
  const g = readGeometry(idx, findShape(idx, "6")!)!;
  assert.equal(g.scaleX, 2);
  // absolute: child off 100 in child space -> 1000 + 100/2 = 1050
  const oldAbs = { x: 1050, y: 1100, cx: 150, cy: 200 };
  const out = writeGeometry(xml, g, toLocal(g, oldAbs, { ...oldAbs, x: 1060, cx: 160 }));
  assert.ok(out.includes('<a:off x="120" y="200" /><a:ext cx=\'320\' cy="400"/>'));
  const rotated = xml.replace('<p:grpSpPr><a:xfrm>', '<p:grpSpPr><a:xfrm rot="5400000">');
  const ri = indexXml(rotated);
  assert.match(readGeometry(ri, findShape(ri, "6")!)!.refuse ?? "", /rotated/);
});

test("a new text box takes the next id and lands before p:extLst", () => {
  const xml = slide(sp(2, XF) + `<p:extLst><p:ext uri="x"/></p:extLst>`).replace('name="S2"', 'name="S2"').replace("<p:cNvSpPr/>", "<p:cNvSpPr/>");
  const idx = indexXml(xml.replace('id="2"', 'id="41"'));
  assert.equal(nextShapeId(idx), 42);
  const out = insertShape(idx.text, idx, textBoxXml(42, { x: 1, y: 2, cx: 3, cy: 4 }));
  only(idx.text, out, "p:spTree");
  assert.match(out, /<\/p:sp><p:sp><p:nvSpPr><p:cNvPr id="42" name="TextBox 41"\/>.*<\/p:sp><p:extLst>/);
  indexXml(out);
});

test("delete removes the element only, and references are found", () => {
  const timing = `<p:timing><p:tnLst><p:par><p:cTn id="1"><p:childTnLst><p:set><p:cBhvr><p:cTn id="2"/><p:tgtEl><p:spTgt spid="3"/></p:tgtEl></p:cBhvr></p:set></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>`;
  const xml = slide(sp(2, XF) + sp(3, XF), timing);
  const idx = indexXml(xml);
  assert.deepEqual(referencesTo(idx, "3"), ["an animation"]);
  assert.deepEqual(referencesTo(idx, "2"), []);
  const s2 = findShape(idx, "2")!;
  const out = removeShape(xml, s2);
  assert.equal(out, xml.slice(0, s2.start) + xml.slice(s2.end));
  assert.equal(findShape(indexXml(out), "2"), null);
});

test("resize handles keep a minimum size", () => {
  assert.deepEqual(resizeBox({ x: 0, y: 0, cx: 100000, cy: 100000 }, "se", 50, -200000), { x: 0, y: 0, cx: 100050, cy: 12700 });
  assert.deepEqual(resizeBox({ x: 0, y: 0, cx: 100000, cy: 100000 }, "nw", 10, 20), { x: 10, y: 20, cx: 99990, cy: 99980 });
});
