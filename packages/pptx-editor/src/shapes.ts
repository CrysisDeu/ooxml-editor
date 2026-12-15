/**
 * Drawing objects on a slide: basic shapes and lines, pictures, duplicate,
 * z-order, fill and outline colour, alt text. Each function returns new part
 * text that differs from the input only inside the shape it names (or, for
 * z-order, by that shape's place among its siblings).
 */
import { indexXml, type XmlElementSpan, type XmlIndex } from "@ooxml-editor/opc-patch";
import type { Box } from "./geometry.js";
import { escapeXmlText } from "./xml-text.js";

export type BasicShape = "rect" | "roundRect" | "ellipse" | "line" | "arrow";

const attr = (v: string) => escapeXmlText(v).replace(/"/g, "&quot;");
const xfrm = (b: Box) => `<a:xfrm><a:off x="${b.x}" y="${b.y}"/><a:ext cx="${b.cx}" cy="${b.cy}"/></a:xfrm>`;
const fill = (rgb: string) => `<a:solidFill><a:srgbClr val="${rgb}"/></a:solidFill>`;
const RGB = /^[0-9A-F]{6}$/;

/** A basic shape as PowerPoint's Insert > Shapes writes it, with explicit colours instead of a theme style. */
export function basicShapeXml(kind: BasicShape, id: number, b: Box, colors: { fill: string; line: string }): string {
  if (!RGB.test(colors.fill) || !RGB.test(colors.line)) throw new Error("colours are 6 hex digits");
  if (kind === "line" || kind === "arrow") {
    const end = kind === "arrow" ? '<a:tailEnd type="triangle"/>' : "";
    return (
      `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="${id}" name="${kind === "arrow" ? "Straight Arrow Connector" : "Straight Connector"} ${id - 1}"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr>` +
      `<p:spPr>${xfrm(b)}<a:prstGeom prst="${kind === "arrow" ? "straightConnector1" : "line"}"><a:avLst/></a:prstGeom><a:ln w="19050">${fill(colors.line)}${end}</a:ln></p:spPr></p:cxnSp>`
    );
  }
  const names = { rect: "Rectangle", roundRect: "Rectangle: Rounded Corners", ellipse: "Oval" } as const;
  return (
    `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${names[kind]} ${id - 1}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
    `<p:spPr>${xfrm(b)}<a:prstGeom prst="${kind}"><a:avLst/></a:prstGeom>${fill(colors.fill)}<a:ln w="12700">${fill(colors.line)}</a:ln></p:spPr>` +
    `<p:txBody><a:bodyPr rtlCol="0" anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>`
  );
}

/** A picture (p:pic) showing the image of relationship `rId`. */
export function pictureXml(id: number, rId: string, b: Box, descr: string, name = `Picture ${id - 1}`): string {
  return (
    `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="${attr(name)}"${descr ? ` descr="${attr(descr)}"` : ""}/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>` +
    `<p:blipFill><a:blip r:embed="${attr(rId)}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>` +
    `<p:spPr>${xfrm(b)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`
  );
}

/** Pixel size of a PNG, JPEG or GIF, read from its header. */
export function imageSize(data: Uint8Array): { w: number; h: number; ext: string; type: string } | null {
  const v = new DataView(data.buffer, data.byteOffset, data.byteLength);
  if (data.length > 24 && v.getUint32(0) === 0x89504e47) return { w: v.getUint32(16), h: v.getUint32(20), ext: "png", type: "image/png" };
  if (data.length > 10 && data[0] === 0x47 && data[1] === 0x49 && data[2] === 0x46) return { w: v.getUint16(6, true), h: v.getUint16(8, true), ext: "gif", type: "image/gif" };
  if (data.length > 4 && v.getUint16(0) === 0xffd8) {
    for (let i = 2; i + 9 < data.length; ) {
      if (data[i] !== 0xff) return null;
      const m = data[i + 1]!, len = v.getUint16(i + 2);
      if (m >= 0xc0 && m <= 0xcf && m !== 0xc4 && m !== 0xc8 && m !== 0xcc) return { w: v.getUint16(i + 7), h: v.getUint16(i + 5), ext: "jpeg", type: "image/jpeg" };
      i += 2 + len;
    }
  }
  return null;
}

/** The p:sp / p:cxnSp / p:pic owning p:cNvPr[@id] (exactly one), any depth. */
export function findObject(idx: XmlIndex, id: string): XmlElementSpan | null {
  const hits: XmlElementSpan[] = [];
  for (const el of idx.elements) {
    if (el.name !== "p:cNvPr" || el.attributes.id !== id) continue;
    const nv = idx.elements[el.parent];
    const sp = nv ? idx.elements[nv.parent] : undefined;
    if (sp && /^p:(sp|cxnSp|pic|grpSp|graphicFrame)$/.test(sp.name) && /^p:nv\w+Pr$/.test(nv!.name)) hits.push(sp);
  }
  return hits.length === 1 ? hits[0]! : null;
}

/** Bring to front (last drawn) or send to back (first after the group's own properties), among the shape's siblings. */
export function reorder(text: string, id: string, to: "front" | "back"): string {
  const idx = indexXml(text);
  const el = findObject(idx, id);
  if (!el) return text;
  const parent = idx.elements[el.parent]!;
  const sibs = idx.children(parent).filter((c) => /^p:(sp|cxnSp|pic|grpSp|graphicFrame|contentPart)$/.test(c.name) || c.name === "mc:AlternateContent");
  const src = text.slice(el.start, el.end);
  const without = text.slice(0, el.start) + text.slice(el.end);
  const shift = (n: number) => (n > el.start ? n - (el.end - el.start) : n);
  if (to === "front") {
    const last = sibs[sibs.length - 1]!;
    if (last === el) return text;
    const at = shift(last.end);
    return without.slice(0, at) + src + without.slice(at);
  }
  const first = sibs[0]!;
  if (first === el) return text;
  const at = shift(first.start);
  return without.slice(0, at) + src + without.slice(at);
}

/** A copy of a shape element with new ids for itself and every shape inside it, moved by (dx, dy) EMU. */
export function copyWithNewIds(src: string, firstId: number, dx: number, dy: number): { xml: string; ids: string[] } {
  let next = firstId;
  const ids: string[] = [];
  let xml = src.replace(/(<p:cNvPr\b[^>]*?\sid=")(\d+)(")/g, (_m, a: string, _id: string, c: string) => {
    ids.push(String(next));
    return `${a}${next++}${c}`;
  });
  // shortcut: a copied connector keeps its a:stCxn/a:endCxn ids (they name shapes of the source slide, valid ids, maybe other shapes here).
  if (dx || dy) {
    // Only the top object's own offset moves; children of a group move with the group.
    const idx = indexXml(xml);
    const top = idx.elements[0]!;
    const pr = idx.children(top).find((c) => c.name === "p:spPr" || c.name === "p:grpSpPr" || c.name === "p:xfrm");
    const xf = pr ? (pr.name === "p:xfrm" ? pr : idx.children(pr).find((c) => c.name === "a:xfrm")) : undefined;
    const off = xf ? idx.children(xf).find((c) => c.name === "a:off") : undefined;
    if (off) {
      const tag = xml.slice(off.start, off.selfClosing ? off.end : off.contentStart).replace(/\sx="(-?\d+)"/, (_m, v: string) => ` x="${Number(v) + dx}"`).replace(/\sy="(-?\d+)"/, (_m, v: string) => ` y="${Number(v) + dy}"`);
      xml = xml.slice(0, off.start) + tag + xml.slice(off.selfClosing ? off.end : off.contentStart);
    }
  }
  return { xml, ids };
}

/** Set a shape's fill (p:sp) or outline colour (p:sp, p:cxnSp) to an RGB colour. */
export function setShapeColor(text: string, id: string, which: "fill" | "line", rgb: string): string {
  if (!RGB.test(rgb)) throw new Error("colour is 6 hex digits");
  const idx = indexXml(text);
  const el = findObject(idx, id);
  if (!el || (el.name !== "p:sp" && el.name !== "p:cxnSp")) return text;
  const spPr = idx.children(el).find((c) => c.name === "p:spPr");
  if (!spPr) return text;
  const kids = idx.children(spPr);
  const FILLS = /^a:(noFill|solidFill|gradFill|blipFill|pattFill|grpFill)$/;
  const put = (s: string, start: number, end: number, xml: string) => s.slice(0, start) + xml + s.slice(end);
  if (which === "fill") {
    if (el.name === "p:cxnSp") return text;
    const old = kids.find((c) => FILLS.test(c.name));
    if (old) return put(text, old.start, old.end, fill(rgb));
    // After the geometry (a:prstGeom / a:custGeom), before a:ln (CT_ShapeProperties order).
    const geo = kids.find((c) => /^a:(prstGeom|custGeom)$/.test(c.name)) ?? kids.find((c) => c.name === "a:xfrm");
    const at = geo ? geo.end : spPr.selfClosing ? -1 : spPr.contentStart;
    if (at < 0) return put(text, spPr.start, spPr.end, `<p:spPr>${fill(rgb)}</p:spPr>`);
    return put(text, at, at, fill(rgb));
  }
  const ln = kids.find((c) => c.name === "a:ln");
  if (ln) {
    const lk = idx.children(ln);
    const lf = lk.find((c) => FILLS.test(c.name));
    if (lf) return put(text, lf.start, lf.end, fill(rgb));
    if (ln.selfClosing) return put(text, ln.start, ln.end, text.slice(ln.start, ln.end).replace(/\s*\/>$/, ">") + fill(rgb) + "</a:ln>");
    return put(text, ln.contentStart, ln.contentStart, fill(rgb));
  }
  const before = kids.find((c) => /^a:(effectLst|effectDag|scene3d|sp3d|extLst)$/.test(c.name));
  const xml = `<a:ln>${fill(rgb)}</a:ln>`;
  if (before) return put(text, before.start, before.start, xml);
  if (spPr.selfClosing) return put(text, spPr.start, spPr.end, `<p:spPr>${xml}</p:spPr>`);
  return put(text, spPr.contentEnd, spPr.contentEnd, xml);
}

/** Set (or clear) a shape's alt text: p:cNvPr@descr. */
export function setAltText(text: string, id: string, descr: string): string {
  const idx = indexXml(text);
  const el = findObject(idx, id);
  if (!el) return text;
  const c = idx.elements.find((e) => e.name === "p:cNvPr" && e.parent === idx.children(el)[0]?.index);
  if (!c) return text;
  const end = c.selfClosing ? c.end : c.contentStart;
  let tag = text.slice(c.start, end).replace(/\sdescr="[^"]*"/, "");
  if (descr) tag = tag.replace(/(\s*\/?>)$/, ` descr="${attr(descr)}"$1`);
  return text.slice(0, c.start) + tag + text.slice(end);
}

/** Relationship ids a shape's XML uses (r:embed, r:link, r:id …). */
export function relIdsIn(xml: string): string[] {
  return [...new Set([...xml.matchAll(/\br:(?:embed|link|id|pict|dm|lo|qs|cs)="([^"]*)"/g)].map((m) => m[1]!))];
}
