/**
 * Paragraph and character formatting beyond B/I/U (f3): style, alignment, spacing,
 * indent; font, size, colour, highlight. Each function returns the paragraph's new
 * source; only the one property element changes (setChild keeps the schema order),
 * so the L11 keys pp:<prop> / rp:<prop> declare exactly what was done.
 */
import type { XmlIndex } from "@ooxml-editor/opc-patch";
import { EditRefused, markRPr, restyleRange, rPrOf, RPR_ORDER, setChild, setPPrChild, type Para, type Wrap } from "./para.js";
import { escapeXmlAttr } from "./xml-text.js";

export type ParaProp = "pStyle" | "jc" | "spacing" | "ind";
export type CharProp = "rFonts" | "sz" | "color" | "highlight";
export const PARA_PROPS: readonly ParaProp[] = ["pStyle", "jc", "spacing", "ind"];
export const CHAR_PROPS: readonly CharProp[] = ["rFonts", "sz", "color", "highlight"];

/** Values each property takes ("" or null removes it / that attribute). */
export interface ParaValues {
  pStyle: string;
  jc: "left" | "center" | "right" | "both" | "";
  /** Twips (before/after), and line in 240ths of a line (lineRule auto) or twips (exact / atLeast). */
  spacing: { before?: number | null; after?: number | null; line?: number | null; lineRule?: "auto" | "exact" | "atLeast" | null };
  /** Twips; firstLine and hanging exclude each other. */
  ind: { left?: number | null; right?: number | null; firstLine?: number | null; hanging?: number | null };
}
export interface CharValues {
  rFonts: string;
  /** Font size in half-points ("" removes it). */
  sz: number | "";
  /** RRGGBB, or "" to remove. */
  color: string;
  /** ST_HighlightColor name (yellow, green, …), or "" to remove. */
  highlight: string;
}

export const HIGHLIGHTS = ["yellow", "green", "cyan", "magenta", "blue", "red", "darkBlue", "darkCyan", "darkGreen", "darkMagenta", "darkRed", "darkYellow", "darkGray", "lightGray", "black", "white"];
const JC = new Set(["left", "center", "right", "both"]);

const twip = (v: unknown, what: string, min = 0): string => {
  const n = Number(v);
  if (!Number.isInteger(n) || n < min || n > 31680) throw new EditRefused(`${what}: a whole number of twips from ${min} to 31680`);
  return String(n);
};

/** An element's start tag with attributes set (null removes one); other attributes stay as written. */
export function withAttrs(elSrc: string | null, name: string, attrs: Record<string, string | null | undefined>): string {
  let tag = elSrc ? /^<[^>]*>/.exec(elSrc)![0].replace(/\s*\/?>$/, "") : `<${name}`;
  for (const [k, v] of Object.entries(attrs)) {
    if (v === undefined) continue;
    const re = new RegExp(`\\s${k}\\s*=\\s*("[^"]*"|'[^']*')`);
    tag = tag.replace(re, "");
    if (v !== null) tag += ` ${k}="${escapeXmlAttr(v)}"`;
  }
  return /^<[\w:]+$/.test(tag) ? "" : tag + "/>";
}

function directChild(para: Para, name: string): string | null {
  const e = para.pPr && para.idx.children(para.pPr).find((k) => k.name === name);
  return e ? para.src.slice(e.start, e.end) : null;
}

/** Set one w:pPr child of the paragraph. */
export function setParaProp<P extends ParaProp>(para: Para, prop: P, value: ParaValues[P]): string {
  switch (prop) {
    case "pStyle": {
      const v = value as string;
      if (v && !/^[^\s"<>&]{1,253}$/.test(v)) throw new EditRefused("not a style id");
      return setPPrChild(para, "w:pStyle", v ? `<w:pStyle w:val="${escapeXmlAttr(v)}"/>` : "");
    }
    case "jc": {
      const v = value as string;
      if (v && !JC.has(v)) throw new EditRefused("alignment is left, center, right or both");
      return setPPrChild(para, "w:jc", v ? `<w:jc w:val="${v}"/>` : "");
    }
    case "spacing": {
      const v = value as ParaValues["spacing"];
      const rule = v.lineRule === undefined ? undefined : v.lineRule;
      if (rule && !["auto", "exact", "atLeast"].includes(rule)) throw new EditRefused("line rule is auto, exact or atLeast");
      const attrs = {
        "w:before": v.before == null ? v.before : twip(v.before, "space before"),
        "w:after": v.after == null ? v.after : twip(v.after, "space after"),
        "w:line": v.line == null ? v.line : twip(v.line, "line spacing", 1),
        "w:lineRule": rule,
      };
      return setPPrChild(para, "w:spacing", withAttrs(directChild(para, "w:spacing"), "w:spacing", attrs));
    }
    case "ind": {
      const v = value as ParaValues["ind"];
      const attrs: Record<string, string | null | undefined> = {
        "w:left": v.left == null ? v.left : twip(v.left, "left indent"),
        "w:right": v.right == null ? v.right : twip(v.right, "right indent"),
        "w:firstLine": v.firstLine == null ? v.firstLine : twip(v.firstLine, "first line"),
        "w:hanging": v.hanging == null ? v.hanging : twip(v.hanging, "hanging"),
      };
      // Word writes w:start/w:end in newer files; the same indent under the other names would be read twice.
      const old = directChild(para, "w:ind");
      if (old && /\sw:start\s*=/.test(old) && attrs["w:left"] !== undefined) (attrs["w:start"] = attrs["w:left"], delete attrs["w:left"]);
      if (old && /\sw:end\s*=/.test(old) && attrs["w:right"] !== undefined) (attrs["w:end"] = attrs["w:right"], delete attrs["w:right"]);
      if (attrs["w:firstLine"]) attrs["w:hanging"] = null;
      if (attrs["w:hanging"]) attrs["w:firstLine"] = null;
      return setPPrChild(para, "w:ind", withAttrs(old, "w:ind", attrs));
    }
  }
  throw new Error(`unknown paragraph property ${prop as string}`);
}

/** The w:rPr child (or children: sz with szCs) a character property writes. */
function charElement<P extends CharProp>(prop: P, value: CharValues[P]): string {
  switch (prop) {
    case "rFonts": {
      const v = String(value).trim();
      if (!v) return "";
      if (v.length > 31) throw new EditRefused("font name: at most 31 characters");
      const a = escapeXmlAttr(v);
      return `<w:rFonts w:ascii="${a}" w:hAnsi="${a}" w:eastAsia="${a}" w:cs="${a}"/>`;
    }
    case "sz": {
      if (value === "") return "";
      const n = Number(value);
      if (!Number.isInteger(n) || n < 2 || n > 3276) throw new EditRefused("font size: 1 to 1638 points, in half points");
      return `<w:sz w:val="${n}"/>`;
    }
    case "color": {
      const v = String(value);
      if (!v) return "";
      if (!/^[0-9A-Fa-f]{6}$/.test(v)) throw new EditRefused("colour: six hex digits");
      return `<w:color w:val="${v.toUpperCase()}"/>`;
    }
    case "highlight": {
      const v = String(value);
      if (!v) return "";
      if (!HIGHLIGHTS.includes(v)) throw new EditRefused("not a highlight colour");
      return `<w:highlight w:val="${v}"/>`;
    }
  }
  throw new Error(`unknown character property ${prop as string}`);
}

/** Set a character property on the text [a, b) of the paragraph. */
export function setCharProp<P extends CharProp>(para: Para, a: number, b: number, prop: P, value: CharValues[P], freshId?: () => string, wrap?: Wrap): string {
  const insert = charElement(prop, value);
  return restyleRange(para, a, b, (_run, rPrSrc) => {
    let next = setChild(rPrSrc || "<w:rPr/>", `w:${prop}`, prop === "sz" ? (insert ? insert : "") : insert, RPR_ORDER);
    if (prop === "sz") next = setChild(next, "w:szCs", insert ? insert.replace("<w:sz ", "<w:szCs ") : "", RPR_ORDER);
    return next === (rPrSrc || "<w:rPr/>") ? null : next;
  }, freshId, wrap);
}

/** The paragraph with a page-break run at its end; the run copies the last run's w:rPr (none: the mark's). */
export function appendPageBreak(para: Para): string {
  const last = para.segs[para.segs.length - 1];
  const r = `<w:r>${last ? rPrOf(para, last.run) : markRPr(para)}<w:br w:type="page"/></w:r>`;
  const { src, p } = para;
  if (p.selfClosing) return src.replace(/\s*\/>$/, ">") + r + "</w:p>";
  return src.slice(0, p.contentEnd) + r + src.slice(p.contentEnd);
}

/** Paragraph styles the file defines: id, name, and whether it is the default. */
export interface StyleInfo {
  id: string;
  name: string;
  isDefault: boolean;
}
export function paragraphStyles(styles: XmlIndex | null): StyleInfo[] {
  if (!styles) return [];
  const out: StyleInfo[] = [];
  for (const st of styles.elements.filter((e) => e.name === "w:style" && e.attributes["w:type"] === "paragraph")) {
    const id = st.attributes["w:styleId"];
    if (!id) continue;
    const nm = styles.children(st).find((k) => k.name === "w:name")?.attributes["w:val"] ?? id;
    out.push({ id, name: nm, isDefault: /^(1|true|on)$/.test(st.attributes["w:default"] ?? "") });
  }
  return out;
}

/** The shortlist a style picker leads with (Word's built-in names), each with its id in this file or null. */
export function quickStyles(all: StyleInfo[]): { label: string; id: string | null }[] {
  const by = (n: string) => all.find((s) => s.name.toLowerCase() === n)?.id ?? null;
  return [
    { label: "Normal", id: all.find((s) => s.isDefault)?.id ?? by("normal") },
    { label: "Title", id: by("title") },
    { label: "Heading 1", id: by("heading 1") },
    { label: "Heading 2", id: by("heading 2") },
    { label: "Heading 3", id: by("heading 3") },
  ];
}


