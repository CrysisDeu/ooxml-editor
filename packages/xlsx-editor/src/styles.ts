/**
 * Style allocation in styles.xml. Existing <xf>, <font> and <numFmt> entries are
 * never rewritten: a new combination is appended (or an identical existing entry
 * reused), and the cell's s= points at it. One StyleBook serves one save, so
 * several cells can get new styles without overlapping edits.
 */
import type { OpcPackage, TextEdit, XmlElementSpan, XmlIndex } from "@ooxml-editor/opc-patch";
import { escapeAttr, local } from "./a1.js";
import { setAttr } from "./patch.js";
import { alignInfo, alignXml, borderXml, fontInfo, fontXml, noFill, solidFill, type AlignChange, type BorderChange, type FontChange } from "./style-xml.js";

// Excel built-in number formats the editor can map to.
export const BUILTIN_NUMFMT: Record<string, number> = {
  general: 0, "0": 1, "0.00": 2, "#,##0": 3, "#,##0.00": 4, "0%": 9, "#,##0%": 9, "0.00%": 10, "0.00e+00": 11,
  "mm-dd-yy": 14, "m/d/yyyy": 14, "mm/dd/yyyy": 14, "m/d/yy": 14, "d-mmm-yy": 15, "d-mmm": 16, "mmm-yy": 17,
  "h:mm am/pm": 18, "h:mm:ss am/pm": 19, "h:mm": 20, "h:mm:ss": 21, "m/d/yyyy h:mm": 22, "mm/dd/yyyy h:mm": 22, "@": 49,
};

/** The small set the toolbar offers, as Excel built-in ids. */
export const TOOLBAR_FORMATS = { general: 0, number2: 2, percent: 9, date: 14 } as const;
export type ToolbarFormat = keyof typeof TOOLBAR_FORMATS;

export interface StyleChange {
  /** Number format code (mapped to a built-in id when possible) or a built-in id. */
  numFmt?: string | number;
  bold?: boolean;
  italic?: boolean;
  quotePrefix?: boolean;
  font?: FontChange;
  /** A solid fill colour (ARGB), or null for no fill. */
  fill?: string | null;
  border?: BorderChange;
  align?: AlignChange;
}

/** One style list of styles.xml (fills, borders): its element, entries and the entries a save appends. */
interface List {
  el?: XmlElementSpan;
  items: XmlElementSpan[];
  added: string[];
}

const prefixOf = (el: XmlElementSpan) => (el.name.includes(":") ? el.name.slice(0, el.name.indexOf(":") + 1) : "");
const startTag = (idx: XmlIndex, el: XmlElementSpan) => idx.text.slice(el.start, el.selfClosing ? el.end : el.contentStart);
const src = (idx: XmlIndex, el: XmlElementSpan) => idx.text.slice(el.start, el.end);
const on = (el: XmlElementSpan | undefined) => !!el && !/^(0|false)$/i.test(el.attributes.val ?? "1");

const XF_ATTRS = new Set(["numFmtId", "fontId", "fillId", "borderId", "xfId", "quotePrefix", "pivotButton", "applyNumberFormat", "applyFont", "applyFill", "applyBorder", "applyAlignment", "applyProtection"]);

/** A style this styles part cannot express (the session turns it into a RefusedEdit). */
export class StyleRefused extends Error {}

export class StyleBook {
  private idx!: XmlIndex;
  private root!: XmlElementSpan;
  private cellXfs!: XmlElementSpan;
  private xfs: XmlElementSpan[] = [];
  private fontsEl?: XmlElementSpan;
  private fonts: XmlElementSpan[] = [];
  private numFmtsEl?: XmlElementSpan;
  private numFmtDefs: XmlElementSpan[] = [];
  private readonly newXfs: string[] = [];
  private readonly newFonts: string[] = [];
  private readonly newNumFmts: string[] = [];
  private fills: List = { items: [], added: [] };
  private borders: List = { items: [], added: [] };
  private readonly cache = new Map<string, number>();
  /** Entries in <cellStyleXfs>: the xfId values that exist. */
  private styleXfCount = 0;

  private constructor(readonly part: string) {}

  /** null when the part has no <cellXfs> (nothing to add a style to: the caller refuses or keeps cells unstyled). */
  static async open(pkg: OpcPackage, part: string): Promise<StyleBook | null> {
    const b = new StyleBook(part);
    b.idx = await pkg.indexXml(part);
    b.root = b.idx.elements[0]!;
    const kids = b.idx.children(b.root);
    const cellXfs = kids.find((k) => local(k.name) === "cellXfs");
    if (!cellXfs || cellXfs.selfClosing) return null;
    // shortcut: style entries wrapped in mc:AlternateContent (Hancell) are not copied; formatting is refused.
    if (b.idx.elements.some((e) => local(e.name) === "AlternateContent" && e.start > b.root.start && e.end < b.root.end)) return null;
    b.cellXfs = cellXfs;
    // An mc:AlternateContent in a list is one entry (Hancell writes them: review 6 sweep).
    b.xfs = b.idx.children(cellXfs).filter((k) => local(k.name) === "xf" || local(k.name) === "AlternateContent");
    b.fontsEl = kids.find((k) => local(k.name) === "fonts");
    b.fonts = b.fontsEl && !b.fontsEl.selfClosing ? b.idx.children(b.fontsEl).filter((k) => local(k.name) === "font" || local(k.name) === "AlternateContent") : [];
    b.numFmtsEl = kids.find((k) => local(k.name) === "numFmts");
    b.numFmtDefs = b.numFmtsEl && !b.numFmtsEl.selfClosing ? b.idx.children(b.numFmtsEl).filter((k) => local(k.name) === "numFmt") : [];
    const list = (name: string, item: string): List => {
      const el = kids.find((k) => local(k.name) === name);
      return { el, items: el && !el.selfClosing ? b.idx.children(el).filter((k) => local(k.name) === item || local(k.name) === "AlternateContent") : [], added: [] };
    };
    const styleXfs = kids.find((k) => local(k.name) === "cellStyleXfs");
    b.styleXfCount = styleXfs && !styleXfs.selfClosing ? b.idx.children(styleXfs).filter((k) => local(k.name) === "xf" || local(k.name) === "AlternateContent").length : 0;
    b.fills = list("fills", "fill");
    b.borders = list("borders", "border");
    return b;
  }

  get changed(): boolean {
    return this.newXfs.length + this.newFonts.length + this.newNumFmts.length + this.fills.added.length + this.borders.added.length > 0;
  }

  private xfXml(i: number): string {
    return i < this.xfs.length ? src(this.idx, this.xfs[i]!) : this.newXfs[i - this.xfs.length]!;
  }
  private fontXml(i: number): string {
    return i < this.fonts.length ? src(this.idx, this.fonts[i]!) : this.newFonts[i - this.fonts.length]!;
  }

  /** Bold and italic of a cell style. */
  fontFlags(xf: number): { bold: boolean; italic: boolean } {
    const x = this.xfs[xf] ?? this.xfs[0];
    const fid = Number(x?.attributes.fontId ?? 0);
    const f = this.fonts[fid];
    if (!f) return { bold: false, italic: false };
    const kids = this.idx.children(f);
    return { bold: on(kids.find((k) => local(k.name) === "b")), italic: on(kids.find((k) => local(k.name) === "i")) };
  }

  private numFmtId(fmt: string | number): number {
    if (typeof fmt === "number") return fmt;
    const id = BUILTIN_NUMFMT[fmt.toLowerCase()];
    if (id !== undefined) return id;
    const hit = this.numFmtDefs.find((d) => d.attributes.formatCode === fmt);
    if (hit) return Number(hit.attributes.numFmtId);
    const known = this.newNumFmts.findIndex((x) => x.includes(`formatCode="${escapeAttr(fmt)}"`));
    const ids = [...this.numFmtDefs.map((d) => Number(d.attributes.numFmtId)), ...this.newNumFmts.map((x) => Number(/numFmtId="(\d+)"/.exec(x)![1]))];
    if (known >= 0) return ids[this.numFmtDefs.length + known]!;
    const nid = Math.max(163, ...ids) + 1;
    this.newNumFmts.push(`<${prefixOf(this.root)}numFmt numFmtId="${nid}" formatCode="${escapeAttr(fmt)}"/>`);
    return nid;
  }

  private fontWith(base: number, bold: boolean | undefined, italic: boolean | undefined, more?: FontChange): number {
    // Review 7, finding 10: no <fonts> (calamine writes only numFmts and cellXfs), or a fontId past it.
    if (!this.fontsEl || this.fontsEl.selfClosing || !this.fonts.length) throw new StyleRefused("This workbook's styles part has no fonts (<fonts>); font changes are not supported.");
    if (!Number.isInteger(base) || base < 0 || base >= this.fonts.length + this.newFonts.length) throw new StyleRefused(`This cell's style names font ${base}, which the styles part does not have; font changes are not supported here.`);
    if (more && local(/^<([\w:.-]+)/.exec(this.fontXml(base))![1]!) !== "font") throw new StyleRefused("This cell's font is written in mc:AlternateContent; font changes are not supported here.");
    const xml = this.fontXml(base);
    const p = prefixOf(this.root);
    let open = xml.replace(/^(<[^>]*?)\s*\/>$/, "$1>");
    let inner = xml.endsWith("/>") ? "" : open.slice(open.indexOf(">") + 1, open.lastIndexOf("</"));
    open = open.slice(0, open.indexOf(">") + 1);
    const strip = (name: string) => (inner = inner.replace(new RegExp(`<${p}${name}(\\s[^>]*)?/>|<${p}${name}(\\s[^>]*)?>\\s*</${p}${name}>`, "g"), ""));
    const cur = this.fontFlagsFromXml(xml);
    const b = bold ?? cur.bold;
    const i = italic ?? cur.italic;
    strip("b");
    strip("i");
    // CT_Font order starts with b, i.
    inner = (b ? `<${p}b/>` : "") + (i ? `<${p}i/>` : "") + inner;
    let out = `${open}${inner}</${p}font>`;
    if (more) out = fontXml(out, more, p);
    const all = [...this.fonts.map((f) => src(this.idx, f)), ...this.newFonts];
    const same = all.indexOf(out);
    if (same >= 0) return same;
    if (all.indexOf(xml) === base && b === cur.bold && i === cur.italic && !more) return base;
    this.newFonts.push(out);
    return this.fonts.length + this.newFonts.length - 1;
  }

  private itemXml(l: List, i: number): string {
    return i < l.items.length ? src(this.idx, l.items[i]!) : l.added[i - l.items.length]!;
  }

  /** Index of `xml` in the list, appending it when no entry has the same text. */
  private entryFor(l: List, xml: string): number {
    const all = [...l.items.map((x) => src(this.idx, x)), ...l.added];
    const same = all.indexOf(xml);
    if (same >= 0) return same;
    l.added.push(xml);
    return all.length;
  }

  private fillWith(rgb: string | null): number {
    const p = prefixOf(this.root);
    if (!this.fills.el || this.fills.el.selfClosing || this.fills.items.length < 2) throw new StyleRefused("This workbook's styles part has no fill list (<fills>); fill colours are not supported.");
    if (rgb === null) {
      // Excel's own "no fill" is entry 0 (patternType none).
      const none = [...this.fills.items.map((x) => src(this.idx, x)), ...this.fills.added].findIndex((x) => /patternType="none"/.test(x) && !/gradientFill|Color/.test(x));
      return none >= 0 ? none : this.entryFor(this.fills, noFill(p));
    }
    return this.entryFor(this.fills, solidFill(rgb, p));
  }

  private borderWith(base: number, c: BorderChange): number {
    if (!this.borders.el || this.borders.el.selfClosing || !this.borders.items.length) throw new StyleRefused("This workbook's styles part has no border list (<borders>); borders are not supported.");
    const b = Number.isInteger(base) && base >= 0 && base < this.borders.items.length + this.borders.added.length ? base : 0;
    const xml = this.itemXml(this.borders, b);
    if (local(/^<([\w:.-]+)/.exec(xml)![1]!) !== "border") throw new StyleRefused("This cell's border is written in mc:AlternateContent; borders are not supported here.");
    return this.entryFor(this.borders, borderXml(xml, c, prefixOf(this.root)));
  }

  /** The number format id of a cell style (0 when the style has none). */
  numFmtOf(xf: number): number {
    const x = this.xfs[xf] ?? this.xfs[0];
    return Number(x?.attributes.numFmtId ?? 0);
  }

  /** Font, fill and alignment of a cell style, for the toolbar. */
  formatInfo(xf: number): { font: ReturnType<typeof fontInfo>; fill: string | null; align: AlignChange } {
    const x = this.xfs[xf] ?? this.xfs[0];
    const fid = Number(x?.attributes.fontId ?? 0);
    const f = this.fonts[fid];
    const fill = this.fills.items[Number(x?.attributes.fillId ?? 0)];
    const fillXml = fill ? src(this.idx, fill) : "";
    return {
      font: f && local(f.name) === "font" ? fontInfo(src(this.idx, f)) : { underline: false },
      fill: /patternType="solid"/.test(fillXml) ? /<(?:\w+:)?fgColor\b[^>]*\brgb="([^"]*)"/.exec(fillXml)?.[1] ?? null : null,
      align: x && local(x.name) === "xf" ? alignInfo(src(this.idx, x)) : {},
    };
  }

  private fontFlagsFromXml(xml: string): { bold: boolean; italic: boolean } {
    const flag = (n: string) => {
      const m = new RegExp(`<(?:\\w+:)?${n}(\\s[^>]*)?/?>`).exec(xml);
      return !!m && !/val="(0|false)"/i.test(m[1] ?? "");
    };
    return { bold: flag("b"), italic: flag("i") };
  }

  /** Style index equal to `baseXf` with `change` applied. */
  xfFor(baseXf: number, change: StyleChange): number {
    const key = `${baseXf}|${JSON.stringify(change)}`;
    const hit = this.cache.get(key);
    if (hit !== undefined) return hit;
    const base = baseXf < this.xfs.length + this.newXfs.length ? baseXf : 0;
    let xml = this.xfXml(base);
    const tag0 = /^<[^>]*?(\/?)>/.exec(xml)![0];
    // A new entry takes only the attributes CT_Xf has (f2 sweep: POI picture.xlsx carries a
    // template's ZMIENNA_contentFontsCount, which L13 refuses in a block the save writes).
    let tag = tag0.replace(/\s([A-Za-z_][\w.-]*)\s*=\s*("[^"]*"|'[^']*')/g, (m, n: string) => (XF_ATTRS.has(n) ? m : ""));
    const attr = (name: string) => new RegExp(`\\s${name}="([^"]*)"`).exec(tag)?.[1];
    // A copied xfId past <cellStyleXfs> (POI no_drawing_patriarch: xfId 1-16 of one) names no cell style; the
    // new entry takes Normal (0), which a reader falls back to, or none when there is no cell style at all.
    const xfId = attr("xfId");
    if (xfId !== undefined && !(Number(xfId) < this.styleXfCount)) tag = setAttr(tag, "xfId", this.styleXfCount ? "0" : null);
    if (change.numFmt !== undefined) {
      tag = setAttr(tag, "numFmtId", String(this.numFmtId(change.numFmt)));
      tag = setAttr(tag, "applyNumberFormat", "1");
    }
    if (change.bold !== undefined || change.italic !== undefined || change.font) {
      const fid = this.fontWith(Number(attr("fontId") ?? 0), change.bold, change.italic, change.font);
      tag = setAttr(tag, "fontId", String(fid));
      tag = setAttr(tag, "applyFont", "1");
    }
    if (change.fill !== undefined) {
      tag = setAttr(tag, "fillId", String(this.fillWith(change.fill)));
      tag = setAttr(tag, "applyFill", "1");
    }
    if (change.border) {
      tag = setAttr(tag, "borderId", String(this.borderWith(Number(attr("borderId") ?? 0), change.border)));
      tag = setAttr(tag, "applyBorder", "1");
    }
    if (change.quotePrefix !== undefined) tag = setAttr(tag, "quotePrefix", change.quotePrefix ? "1" : null);
    xml = tag + xml.slice(tag0.length);
    if (change.align) {
      if (local(/^<([\w:.-]+)/.exec(xml)![1]!) !== "xf") throw new StyleRefused("This cell's format is written in mc:AlternateContent; alignment is not supported here.");
      xml = alignXml(xml, change.align, prefixOf(this.root));
    }
    const all = [...this.xfs.map((x) => src(this.idx, x)), ...this.newXfs];
    let index = all.indexOf(xml);
    if (index < 0) {
      this.newXfs.push(xml);
      index = all.length;
    }
    this.cache.set(key, index);
    return index;
  }

  /** Edits for styles.xml and the element to declare, or null when nothing was added. */
  /** The new style entries, with their keys (L11): the plan knows which list entries it adds. */
  edits(): { edits: TextEdit[]; declared: string; append: boolean; keys: string[] } | null {
    if (!this.changed) return null;
    const idx = this.idx;
    const edits: TextEdit[] = [];
    let regions = 0;
    if (this.newNumFmts.length) {
      regions++;
      const items = this.newNumFmts.join("");
      const el = this.numFmtsEl;
      const count = this.numFmtDefs.length + this.newNumFmts.length;
      if (el && !el.selfClosing) {
        edits.push({ start: el.start, end: el.contentStart, insert: setAttr(startTag(idx, el), "count", String(count)) });
        edits.push({ start: el.contentEnd, end: el.contentEnd, insert: items });
      } else if (el) edits.push({ start: el.start, end: el.end, insert: setAttr(startTag(idx, el), "count", String(count)).replace(/\s*\/>$/, ">") + items + `</${el.name}>` });
      else edits.push({ start: this.root.contentStart, end: this.root.contentStart, insert: `<${prefixOf(this.root)}numFmts count="${count}">${items}</${prefixOf(this.root)}numFmts>` });
    }
    if (this.newFonts.length) {
      regions++;
      const el = this.fontsEl!;
      edits.push({ start: el.start, end: el.contentStart, insert: setAttr(startTag(idx, el), "count", String(this.fonts.length + this.newFonts.length)) });
      edits.push({ start: el.contentEnd, end: el.contentEnd, insert: this.newFonts.join("") });
    }
    for (const l of [this.fills, this.borders]) {
      if (!l.added.length) continue;
      regions++;
      const el = l.el!;
      edits.push({ start: el.start, end: el.contentStart, insert: setAttr(startTag(idx, el), "count", String(l.items.length + l.added.length)) });
      edits.push({ start: el.contentEnd, end: el.contentEnd, insert: l.added.join("") });
    }
    if (this.newXfs.length) {
      regions++;
      const el = this.cellXfs;
      edits.push({ start: el.start, end: el.contentStart, insert: setAttr(startTag(idx, el), "count", String(this.xfs.length + this.newXfs.length)) });
      edits.push({ start: el.contentEnd, end: el.contentEnd, insert: this.newXfs.join("") });
    }
    edits.sort((a, b) => a.start - b.start);
    const keys: string[] = [];
    if (this.newNumFmts.length) keys.push("numFmts", ...this.newNumFmts.map((x) => `numFmt:${/numFmtId="(\d+)"/.exec(x)?.[1]}`));
    if (this.newFonts.length) keys.push("fonts", ...this.newFonts.map((_, i) => `font:${this.fonts.length + i}`));
    if (this.fills.added.length) keys.push("fills", ...this.fills.added.map((_, i) => `fill:${this.fills.items.length + i}`));
    if (this.borders.added.length) keys.push("borders", ...this.borders.added.map((_, i) => `border:${this.borders.items.length + i}`));
    if (this.newXfs.length) keys.push("cellXfs", ...this.newXfs.map((_, i) => `xf:${this.xfs.length + i}`));
    return { edits, declared: regions === 1 && this.newXfs.length ? this.cellXfs.name : this.root.name, append: regions === 1, keys };
  }
}
