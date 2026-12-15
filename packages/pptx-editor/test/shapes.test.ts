import { test } from "node:test";
import assert from "node:assert/strict";
import { copyWithNewIds, imageSize, reorder, setAltText, setShapeColor } from "../src/shapes.js";
import { addDefault, addRel, readRels, relative } from "../src/package-xml.js";

const sp = (id: number, extra = "") => `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="s${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="10" y="20"/><a:ext cx="5" cy="5"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${extra}</p:spPr></p:sp>`;
const tree = (...k: string[]) => `<p:sld><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/></p:nvGrpSpPr><p:grpSpPr/>${k.join("")}<p:extLst/></p:spTree></p:cSld></p:sld>`;

test("reorder: front and back move the shape among its siblings only", () => {
  const t = tree(sp(2), sp(3), sp(4));
  assert.equal(reorder(t, "2", "front"), tree(sp(3), sp(4), sp(2)));
  assert.equal(reorder(t, "4", "back"), tree(sp(4), sp(2), sp(3)));
  assert.equal(reorder(t, "4", "front"), t);
});

test("copyWithNewIds renumbers every cNvPr and moves only the top offset", () => {
  const { xml, ids } = copyWithNewIds(sp(2), 9, 100, 200);
  assert.deepEqual(ids, ["9"]);
  assert.ok(xml.includes('<p:cNvPr id="9" name="s2"/>') && xml.includes('<a:off x="110" y="220"/>'), xml);
});

test("setShapeColor replaces the fill or adds it after the geometry; outline goes into a:ln", () => {
  assert.ok(setShapeColor(tree(sp(2)), "2", "fill", "FF0000").includes('<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></p:spPr>'));
  assert.ok(setShapeColor(tree(sp(2, "<a:noFill/>")), "2", "fill", "00FF00").includes("<a:solidFill><a:srgbClr val=\"00FF00\"/></a:solidFill></p:spPr>"));
  assert.ok(setShapeColor(tree(sp(2, '<a:ln w="9"/>')), "2", "line", "0000FF").includes('<a:ln w="9"><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill></a:ln>'));
  assert.throws(() => setShapeColor(tree(sp(2)), "2", "fill", "#zz"));
});

test("setAltText writes, replaces and clears descr, escaping it", () => {
  const a = setAltText(tree(sp(2)), "2", 'a "b" & 中');
  assert.ok(a.includes('<p:cNvPr id="2" name="s2" descr="a &quot;b&quot; &amp; 中"/>'), a);
  assert.ok(setAltText(a, "2", "x").includes('<p:cNvPr id="2" name="s2" descr="x"/>'));
  assert.ok(setAltText(a, "2", "").includes('<p:cNvPr id="2" name="s2"/>'));
});

test("imageSize reads PNG, GIF and JPEG headers; anything else is null", () => {
  const png = Uint8Array.from(Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGP4z8AAAAMBAQDJ/pLvAAAAAElFTkSuQmCC", "base64"));
  assert.deepEqual(imageSize(png), { w: 1, h: 1, ext: "png", type: "image/png" });
  const gif = Uint8Array.from([0x47, 0x49, 0x46, 0x38, 0x39, 0x61, 3, 0, 2, 0, 0, 0]);
  assert.deepEqual(imageSize(gif), { w: 3, h: 2, ext: "gif", type: "image/gif" });
  const jpg = Uint8Array.from([0xff, 0xd8, 0xff, 0xc0, 0, 17, 8, 0, 5, 0, 7, 3, 1, 1, 1, 1]);
  assert.deepEqual(imageSize(jpg), { w: 7, h: 5, ext: "jpeg", type: "image/jpeg" });
  assert.equal(imageSize(new Uint8Array([1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12])), null);
});

test("package XML: a new rel gets a free rId, targets are relative, a Default goes before the first Override", () => {
  const rels = '<Relationships xmlns="r"><Relationship Id="rId1" Type="t" Target="../slideLayouts/slideLayout1.xml"/></Relationships>';
  const r = addRel(rels, "ppt/slides/slide1.xml", "img", relative("ppt/slides/slide1.xml", "ppt/media/image2.png"));
  assert.equal(r.id, "rId2");
  assert.deepEqual(readRels(r.text, "ppt/slides/slide1.xml").map((x) => x.part), ["ppt/slideLayouts/slideLayout1.xml", "ppt/media/image2.png"]);
  const ct = '<Types xmlns="c"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/a.xml" ContentType="x"/></Types>';
  assert.equal(addDefault(ct, "png", "image/png"), '<Types xmlns="c"><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/a.xml" ContentType="x"/></Types>');
  assert.equal(addDefault(ct, "XML", "application/xml"), null);
});
