/**
 * Builders for one style list entry (a font, fill, border or xf) from an existing
 * entry's source text. Untouched children and attributes are copied byte for byte;
 * a changed child is replaced in place or inserted in the schema's order.
 */
import { indexXml } from "@ooxml-editor/opc-patch";
import { escapeAttr, local } from "./a1.js";
import { setAttr } from "./patch.js";

/** An ARGB colour as Excel writes it ("FFRRGGBB"). */
export type Argb = string;

export interface FontChange {
  name?: string;
  size?: number;
  color?: Argb;
  underline?: boolean;
}

export type BorderStyle = "thin" | "medium" | "thick" | "dashed" | "dotted" | "double" | "hair";
export interface BorderSide {
  style: BorderStyle;
  color?: Argb;
}
/** Per side: a line, null to clear it, undefined to keep it. */
export interface BorderChange {
  left?: BorderSide | null;
  right?: BorderSide | null;
  top?: BorderSide | null;
  bottom?: BorderSide | null;
}

export type HAlign = "general" | "left" | "center" | "right" | "fill" | "justify" | "centerContinuous" | "distributed";
export type VAlign = "top" | "center" | "bottom" | "justify" | "distributed";
export interface AlignChange {
  horizontal?: HAlign;
  vertical?: VAlign;
  wrap?: boolean;
  indent?: number;
}

export const BORDER_STYLES: readonly BorderStyle[] = ["thin", "medium", "thick", "dashed", "dotted", "double", "hair"];
export const H_ALIGNS: readonly HAlign[] = ["general", "left", "center", "right", "fill", "justify", "centerContinuous", "distributed"];
export const V_ALIGNS: readonly VAlign[] = ["top", "center", "bottom", "justify", "distributed"];

export const isArgb = (s: string): boolean => /^[0-9A-F]{8}$/.test(s);

interface Parts {
  open: string;
  name: string;
  kids: { local: string; xml: string }[];
}

/** One element's start tag and its child elements (text between them is dropped: style entries hold none). */
function split(xml: string): Parts {
  const idx = indexXml(xml);
  const root = idx.elements[0]!;
  const open = xml.slice(root.start, root.selfClosing ? root.end : root.contentStart).replace(/\s*\/>$/, ">");
  return { open, name: root.name, kids: idx.children(root).map((k) => ({ local: local(k.name), xml: xml.slice(k.start, k.end) })) };
}

const join = (p: Parts) => `${p.open}${p.kids.map((k) => k.xml).join("")}</${p.name}>`;

/** Put `xml` (or remove, xml === null) as the child `name`, keeping the others in place; new ones go in `order`. */
function put(p: Parts, name: string, xml: string | null, order: readonly string[]): void {
  const at = p.kids.findIndex((k) => k.local === name);
  if (at >= 0) {
    if (xml === null) p.kids.splice(at, 1);
    else p.kids[at] = { local: name, xml };
    return;
  }
  if (xml === null) return;
  const rank = order.indexOf(name);
  const next = p.kids.findIndex((k) => order.indexOf(k.local) > rank);
  p.kids.splice(next < 0 ? p.kids.length : next, 0, { local: name, xml });
}

// The order Excel writes CT_Font children in (the schema allows any order).
const FONT_ORDER = ["b", "i", "strike", "condense", "extend", "outline", "shadow", "u", "vertAlign", "sz", "color", "name", "family", "charset", "scheme"];

export function fontXml(base: string, c: FontChange, prefix: string): string {
  const p = split(base);
  if (c.size !== undefined) put(p, "sz", `<${prefix}sz val="${c.size}"/>`, FONT_ORDER);
  if (c.color !== undefined) put(p, "color", `<${prefix}color rgb="${c.color}"/>`, FONT_ORDER);
  if (c.name !== undefined) {
    put(p, "name", `<${prefix}name val="${escapeAttr(c.name)}"/>`, FONT_ORDER);
    // A theme font (scheme) would override the chosen name; its charset is the old font's.
    put(p, "scheme", null, FONT_ORDER);
    put(p, "charset", null, FONT_ORDER);
  }
  if (c.underline !== undefined) put(p, "u", c.underline ? `<${prefix}u/>` : null, FONT_ORDER);
  return join(p);
}

/** Font properties for the toolbar. */
export function fontInfo(xml: string): { name?: string; size?: number; color?: string; underline: boolean } {
  const p = split(xml);
  const attr = (n: string, a: string) => new RegExp(`\\s${a}="([^"]*)"`).exec(p.kids.find((k) => k.local === n)?.xml ?? "")?.[1];
  const u = p.kids.find((k) => k.local === "u");
  const size = attr("sz", "val");
  return { name: attr("name", "val"), size: size === undefined ? undefined : Number(size), color: attr("color", "rgb"), underline: !!u && !/val="none"/.test(u.xml) };
}

export const solidFill = (rgb: Argb, prefix: string) => `<${prefix}fill><${prefix}patternFill patternType="solid"><${prefix}fgColor rgb="${rgb}"/><${prefix}bgColor indexed="64"/></${prefix}patternFill></${prefix}fill>`;
export const noFill = (prefix: string) => `<${prefix}fill><${prefix}patternFill patternType="none"/></${prefix}fill>`;

// CT_Border is a sequence: start (left), end (right), top, bottom, diagonal, vertical, horizontal.
const BORDER_ORDER = ["start", "left", "end", "right", "top", "bottom", "diagonal", "vertical", "horizontal"];

export function borderXml(base: string, c: BorderChange, prefix: string): string {
  const p = split(base);
  const side = (name: string, s: BorderSide | null) => (s ? `<${prefix}${name} style="${s.style}"><${prefix}color ${s.color ? `rgb="${s.color}"` : 'indexed="64"'}/></${prefix}${name}>` : `<${prefix}${name}/>`);
  // A border written with start/end (Strict-style names) keeps them.
  const lname = p.kids.some((k) => k.local === "start") ? "start" : "left";
  const rname = p.kids.some((k) => k.local === "end") ? "end" : "right";
  if (c.left !== undefined) put(p, lname, side(lname, c.left), BORDER_ORDER);
  if (c.right !== undefined) put(p, rname, side(rname, c.right), BORDER_ORDER);
  if (c.top !== undefined) put(p, "top", side("top", c.top), BORDER_ORDER);
  if (c.bottom !== undefined) put(p, "bottom", side("bottom", c.bottom), BORDER_ORDER);
  return join(p);
}

/** The xf with its alignment child changed (CT_Xf: alignment, protection, extLst). */
export function alignXml(xfXml: string, c: AlignChange, prefix: string): string {
  const p = split(xfXml);
  const cur = p.kids.find((k) => k.local === "alignment")?.xml;
  let tag = cur ? cur.replace(/\s*\/>$/, "/>").replace(/^(<[^>]*?)\s*>\s*<\/[^>]+>$/, "$1/>") : `<${prefix}alignment/>`;
  if (c.horizontal !== undefined) tag = setAttr(tag, "horizontal", c.horizontal === "general" ? null : c.horizontal);
  if (c.vertical !== undefined) tag = setAttr(tag, "vertical", c.vertical === "bottom" ? null : c.vertical);
  if (c.wrap !== undefined) tag = setAttr(tag, "wrapText", c.wrap ? "1" : null);
  if (c.indent !== undefined) {
    tag = setAttr(tag, "indent", c.indent > 0 ? String(c.indent) : null);
    // Excel indents only left-, right- or distributed-aligned text.
    const h = /\shorizontal="([^"]*)"/.exec(tag)?.[1];
    if (c.indent > 0 && !["left", "right", "distributed"].includes(h ?? "")) tag = setAttr(tag, "horizontal", "left");
  }
  const empty = /^<[\w:]*alignment\s*\/>$/.test(tag);
  put(p, "alignment", empty ? null : tag, ["alignment", "protection", "extLst"]);
  p.open = setAttr(p.open, "applyAlignment", "1");
  return p.kids.length ? join(p) : p.open.replace(/>$/, "/>");
}

/** Alignment of an xf for the toolbar. */
export function alignInfo(xfXml: string): AlignChange {
  const a = split(xfXml).kids.find((k) => k.local === "alignment")?.xml ?? "";
  const g = (n: string) => new RegExp(`\\s${n}="([^"]*)"`).exec(a)?.[1];
  return { horizontal: (g("horizontal") ?? "general") as HAlign, vertical: (g("vertical") ?? "bottom") as VAlign, wrap: /^(1|true)$/.test(g("wrapText") ?? ""), indent: Number(g("indent") ?? 0) };
}
