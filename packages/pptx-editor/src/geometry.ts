/**
 * Shape geometry in slide XML: read and write a shape's a:xfrm, add a text
 * box, delete a shape. Every function returns new part text that differs from
 * the input only inside the element it names.
 *
 * Coordinates: "absolute" means slide EMU, as getElementContextAt reports.
 * A group child's a:off/a:ext live in its group's child space; we map deltas
 * through the chain of groups (scale only). A group with rot/flip in the chain
 * is refused: mapping through a rotation is not done in v1.
 */
import type { XmlElementSpan, XmlIndex } from "@ooxml-editor/opc-patch";


export interface Box {
  x: number;
  y: number;
  cx: number;
  cy: number;
}

export interface ShapeGeometry {
  spPr: XmlElementSpan;
  xfrm: XmlElementSpan | null;
  off: XmlElementSpan | null;
  ext: XmlElementSpan | null;
  /** The shape's own a:off/a:ext, in its parent's child space. */
  local: Box | null;
  rot: number; // degrees
  flipH: boolean;
  flipV: boolean;
  /** Child-space units per slide EMU, through every enclosing group. */
  scaleX: number;
  scaleY: number;
  /** Why the shape cannot be moved, if it cannot. */
  refuse?: string;
}

const num = (s: string | undefined) => (s === undefined ? undefined : Number(s));

function boxOf(idx: XmlIndex, xfrm: XmlElementSpan, offName = "a:off", extName = "a:ext"): Box | null {
  const kids = idx.children(xfrm);
  const off = kids.find((k) => k.name === offName), ext = kids.find((k) => k.name === extName);
  if (!off || !ext) return null;
  const b = { x: num(off.attributes.x), y: num(off.attributes.y), cx: num(ext.attributes.cx), cy: num(ext.attributes.cy) };
  return [b.x, b.y, b.cx, b.cy].every((v) => Number.isFinite(v)) ? (b as Box) : null;
}

export function readGeometry(idx: XmlIndex, sp: XmlElementSpan): ShapeGeometry | null {
  const spPr = idx.children(sp).find((k) => k.name === "p:spPr");
  if (!spPr) return null;
  const xfrm = idx.children(spPr).find((k) => k.name === "a:xfrm") ?? null;
  const kids = xfrm ? idx.children(xfrm) : [];
  const g: ShapeGeometry = {
    spPr,
    xfrm,
    off: kids.find((k) => k.name === "a:off") ?? null,
    ext: kids.find((k) => k.name === "a:ext") ?? null,
    local: xfrm ? boxOf(idx, xfrm) : null,
    rot: xfrm ? (num(xfrm.attributes.rot) ?? 0) / 60000 : 0,
    flipH: xfrm?.attributes.flipH === "1" || xfrm?.attributes.flipH === "true",
    flipV: xfrm?.attributes.flipV === "1" || xfrm?.attributes.flipV === "true",
    scaleX: 1,
    scaleY: 1,
  };
  let inGroup = false;
  for (let p = sp.parent; p >= 0; p = idx.elements[p]!.parent) {
    const el = idx.elements[p]!;
    if (el.name !== "p:grpSp") continue;
    inGroup = true;
    const gx = idx.children(el).find((k) => k.name === "p:grpSpPr");
    const gxfrm = gx ? idx.children(gx).find((k) => k.name === "a:xfrm") : undefined;
    const ext = gxfrm ? boxOf(idx, gxfrm) : null;
    const ch = gxfrm ? boxOf(idx, gxfrm, "a:chOff", "a:chExt") : null;
    if (!gxfrm || !ext || !ch) {
      g.refuse = "inside a group without a full a:xfrm";
      break;
    }
    if ((num(gxfrm.attributes.rot) ?? 0) !== 0 || gxfrm.attributes.flipH === "1" || gxfrm.attributes.flipV === "1") {
      g.refuse = "inside a rotated or flipped group";
      break;
    }
    g.scaleX *= ext.cx ? ch.cx / ext.cx : 1;
    g.scaleY *= ext.cy ? ch.cy / ext.cy : 1;
  }
  if (!g.local && inGroup && !g.refuse) g.refuse = "group child without its own a:xfrm";
  return g;
}

/** New local box after the absolute box moved from `oldAbs` to `newAbs`. */
export function toLocal(g: ShapeGeometry, oldAbs: Box, newAbs: Box): Box {
  if (!g.local) return roundBox(newAbs); // not in a group (checked by readGeometry): local = absolute
  return roundBox({
    x: g.local.x + (newAbs.x - oldAbs.x) * g.scaleX,
    y: g.local.y + (newAbs.y - oldAbs.y) * g.scaleY,
    cx: g.local.cx + (newAbs.cx - oldAbs.cx) * g.scaleX,
    cy: g.local.cy + (newAbs.cy - oldAbs.cy) * g.scaleY,
  });
}

function roundBox(b: Box): Box {
  return { x: Math.round(b.x), y: Math.round(b.y), cx: Math.max(0, Math.round(b.cx)), cy: Math.max(0, Math.round(b.cy)) };
}

/** Replace attribute values in an element's start tag source, keeping everything else. */
function setAttrs(tag: string, values: Record<string, number>): string {
  let out = tag;
  for (const [k, v] of Object.entries(values)) {
    const re = new RegExp(`(\\s${k}\\s*=\\s*)(["'])[^"']*\\2`);
    if (!re.test(out)) throw new Error(`attribute ${k} missing in ${tag.slice(0, 40)}`);
    out = out.replace(re, `$1$2${v}$2`);
  }
  return out;
}

/** Write a local box into the shape's p:spPr. Inserts an a:xfrm when there is none. */
export function writeGeometry(text: string, g: ShapeGeometry, b: Box): string {
  if (g.off && g.ext) {
    // Two edits, both inside a:xfrm. Do the later one first so offsets stay valid.
    const offTagEnd = g.off.selfClosing ? g.off.end : g.off.contentStart;
    const extTagEnd = g.ext.selfClosing ? g.ext.end : g.ext.contentStart;
    const edits = [
      { start: g.off.start, end: offTagEnd, insert: setAttrs(text.slice(g.off.start, offTagEnd), { x: b.x, y: b.y }) },
      { start: g.ext.start, end: extTagEnd, insert: setAttrs(text.slice(g.ext.start, extTagEnd), { cx: b.cx, cy: b.cy }) },
    ].sort((p, q) => q.start - p.start);
    let out = text;
    for (const e of edits) out = out.slice(0, e.start) + e.insert + out.slice(e.end);
    return out;
  }
  if (g.xfrm) throw new Error("a:xfrm without a:off/a:ext");
  const xfrm = `<a:xfrm><a:off x="${b.x}" y="${b.y}"/><a:ext cx="${b.cx}" cy="${b.cy}"/></a:xfrm>`;
  const sp = g.spPr;
  if (sp.selfClosing) {
    const tag = text.slice(sp.start, sp.end).replace(/\s*\/>$/, ">");
    return text.slice(0, sp.start) + tag + xfrm + "</p:spPr>" + text.slice(sp.end);
  }
  return text.slice(0, sp.contentStart) + xfrm + text.slice(sp.contentStart);
}

/** The next free shape id on a slide: one more than every cNvPr id in the part. */
export function nextShapeId(idx: XmlIndex): number {
  let max = 0;
  for (const el of idx.elements) {
    if (!/(^|:)cNvPr$/.test(el.name)) continue;
    const n = Number(el.attributes.id);
    if (Number.isInteger(n) && n > max) max = n;
  }
  return max + 1;
}

/** A plain text box, as PowerPoint's Insert > Text Box writes it (empty, autofit). */
export function textBoxXml(id: number, b: Box, lang = "en-US"): string {
  return (
    `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="TextBox ${id - 1}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>` +
    `<p:spPr><a:xfrm><a:off x="${b.x}" y="${b.y}"/><a:ext cx="${b.cx}" cy="${b.cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>` +
    `<p:txBody><a:bodyPr wrap="square" rtlCol="0"><a:spAutoFit/></a:bodyPr><a:lstStyle/><a:p><a:endParaRPr lang="${lang}"/></a:p></p:txBody></p:sp>`
  );
}

/** Insert a shape as the last drawn child of the slide's p:spTree. */
export function insertShape(text: string, idx: XmlIndex, xml: string): string {
  const tree = idx.elements.find((e) => e.name === "p:spTree");
  if (!tree || tree.selfClosing) throw new Error("slide has no p:spTree");
  const ext = idx.children(tree).find((k) => k.name === "p:extLst");
  const at = ext ? ext.start : tree.contentEnd;
  return text.slice(0, at) + xml + text.slice(at);
}

/** Who still points at a shape id: animations (p:spTgt) and connectors (a:stCxn / a:endCxn). */
export function referencesTo(idx: XmlIndex, id: string): string[] {
  const out: string[] = [];
  for (const el of idx.elements) {
    if (el.name === "p:spTgt" && el.attributes.spid === id) out.push("an animation");
    if ((el.name === "a:stCxn" || el.name === "a:endCxn") && el.attributes.id === id) out.push("a connector");
  }
  return [...new Set(out)];
}

/** Remove the shape element and nothing else. */
export function removeShape(text: string, sp: XmlElementSpan): string {
  return text.slice(0, sp.start) + text.slice(sp.end);
}

/** Every shape id in a subtree (a deleted group takes its children's ids with it). */
export function idsIn(idx: XmlIndex, sp: XmlElementSpan): string[] {
  return idx.elements.filter((e) => e.start >= sp.start && e.end <= sp.end && /(^|:)cNvPr$/.test(e.name)).map((e) => e.attributes.id ?? "");
}

/** Resize from a handle; `dir` is a compass handle name, deltas in absolute EMU. */
export function resizeBox(b: Box, dir: string, dx: number, dy: number, min = 12700): Box {
  let { x, y, cx, cy } = b;
  if (dir.includes("w")) {
    const nx = Math.min(x + dx, x + cx - min);
    cx += x - nx;
    x = nx;
  }
  if (dir.includes("e")) cx = Math.max(min, cx + dx);
  if (dir.includes("n")) {
    const ny = Math.min(y + dy, y + cy - min);
    cy += y - ny;
    y = ny;
  }
  if (dir.includes("s")) cy = Math.max(min, cy + dy);
  return { x, y, cx, cy };
}

