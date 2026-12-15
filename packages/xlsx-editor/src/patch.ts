/**
 * The XML change list (docs/handover/b2.md "Change-list spec"), applied as
 * range replacements through opc-patch. Nothing is re-serialized: each change
 * replaces the exact source span of one element or one start tag.
 */
import type { OpcPackage, TextEdit, XmlElementSpan, XmlIndex } from "@ooxml-editor/opc-patch";
import { escapeAttr, escapeText, local, parseRange, rangeToA1, type Range } from "./a1.js";
import type { CellValue, CellXml, SheetXml, WorkbookXml } from "./workbook.js";
import { keyOf } from "@ooxml-editor/keys";

export type { DeclaredEdit } from "./declare.js";

/** A dependent formula cell whose cached value changes. <f> is kept byte for byte. */
export interface ValueWrite {
  ref: string;
  value: CellValue;
}

/** The cell the user typed into. */
export interface InputWrite {
  ref: string;
  row: number;
  col: number;
  /** Formula text without "=", already in file syntax; undefined for a constant. */
  formula?: string;
  /** Value to cache; undefined writes no <v> (formula we do not trust, or clear). */
  value?: CellValue;
  /** New style index; undefined keeps the cell's s=. */
  style?: number;
  /** Change only s= and keep the content (bold, number format). */
  styleOnly?: boolean;
}

export interface SheetPlan {
  sheet: SheetXml;
  inputs: InputWrite[];
  writes: ValueWrite[];
  /** Shared-formula followers to turn into plain <f> (the user edited their master). */
  deshare?: Map<string, string>;
}

const prefixOf = (el: XmlElementSpan) => (el.name.includes(":") ? el.name.slice(0, el.name.indexOf(":") + 1) : "");

/** Start-tag source of an element ("<c r="A1" s="2">" or "<c r="A1"/>"). */
const startTag = (idx: XmlIndex, el: XmlElementSpan) => idx.text.slice(el.start, el.selfClosing ? el.end : el.contentStart);

/** Set (value !== null) or remove (value === null) one attribute in a start tag's source. */
export function setAttr(tag: string, name: string, value: string | null): string {
  const re = new RegExp(`\\s+${name.replace(/[.:]/g, "\\$&")}\\s*=\\s*("[^"]*"|'[^']*')`);
  if (value === null) return tag.replace(re, "");
  const attr = ` ${name}="${escapeAttr(value)}"`;
  if (re.test(tag)) return tag.replace(re, attr);
  return tag.replace(/\s*(\/?>)$/, `${attr}$1`);
}

/** Shortest text that reads back as the same number. */
export const numText = (n: number): string => (Object.is(n, -0) ? "0" : String(n));

export function typeAndText(v: CellValue, isFormula: boolean, sharedIndex: (s: string) => number | null): { t: string | null; v: string; inline?: string } {
  switch (v.type) {
    case "number":
      return { t: null, v: numText(v.value) };
    case "bool":
      return { t: "b", v: v.value ? "1" : "0" };
    case "error":
      return { t: "e", v: escapeText(v.value) };
    case "text": {
      if (isFormula) return { t: "str", v: escapeText(v.value) };
      const i = sharedIndex(v.value);
      return i === null ? { t: "inlineStr", v: "", inline: v.value } : { t: "s", v: String(i) };
    }
    default:
      return { t: null, v: "" };
  }
}

const tText = (p: string, s: string) => `<${p}t${/^\s|\s$/.test(s) ? ' xml:space="preserve"' : ""}>${escapeText(s)}</${p}t>`;

/** Shared-string table writer: reuse an existing string, else append. Never reorders. */
export class SharedStrings {
  readonly added: string[] = [];
  private readonly map: Map<string, number>;
  references = 0;
  constructor(private readonly existing: readonly string[] | null) {
    this.map = new Map((existing ?? []).map((s, i) => [s, i] as [string, number]).reverse());
  }
  /** Index for `s`, or null when the package has no sharedStrings part (write inlineStr). */
  index(s: string): number | null {
    if (!this.existing) return null;
    this.references++;
    let i = this.map.get(s);
    if (i === undefined) {
      i = this.existing.length + this.added.length;
      this.added.push(s);
      this.map.set(s, i);
    }
    return i;
  }
}

function rebuildCell(idx: XmlIndex, c: CellXml, opts: { t: string | null; v: string; inline?: string; style?: number; dropFormula: boolean; newFormula?: string; keepValue?: boolean; replaceF?: string }): string {
  const p = prefixOf(c.el);
  let tag = startTag(idx, c.el).replace(/\s*\/>$/, ">");
  if (c.el.selfClosing) tag = tag.endsWith(">") ? tag : tag + ">";
  tag = setAttr(tag, "t", opts.t);
  if (opts.style !== undefined) tag = setAttr(tag, "s", opts.style === 0 ? null : String(opts.style));
  if (!c.hasR) tag = setAttr(tag, "r", c.ref);
  const kids = c.el.selfClosing ? [] : idx.children(c.el);
  let inner = "";
  let fDone = false;
  const valueXml = opts.inline !== undefined ? `<${p}is>${tText(p, opts.inline)}</${p}is>` : opts.v !== "" ? `<${p}v>${opts.v}</${p}v>` : "";
  for (const k of kids) {
    const n = local(k.name);
    if (n === "f") {
      if (opts.dropFormula) continue;
      inner += opts.replaceF ?? idx.text.slice(k.start, k.end);
      fDone = true;
    } else if (n === "v" || n === "is") {
      if (opts.keepValue) inner += idx.text.slice(k.start, k.end);
    } else inner += idx.text.slice(k.start, k.end); // extLst and anything we do not know
  }
  const newF = opts.newFormula !== undefined ? `<${p}f>${escapeText(opts.newFormula)}</${p}f>` : "";
  // Children order in CT_Cell: f, v, is, extLst.
  const extAt = inner.search(new RegExp(`<${p}extLst\\b`));
  const head = fDone ? "" : newF;
  if (!opts.keepValue) {
    if (extAt >= 0) inner = head + inner.slice(0, extAt) + valueXml + inner.slice(extAt);
    else inner = head + inner + valueXml;
  } else inner = head + inner;
  return `${tag}${inner}</${c.el.name}>`;
}

/** New <c> for a cell that had no element. */
function newCell(prefix: string, ref: string, t: string | null, v: string, inline: string | undefined, style: number | undefined, formula: string | undefined): string {
  const attrs = ` r="${ref}"${style ? ` s="${style}"` : ""}${t ? ` t="${t}"` : ""}`;
  const f = formula !== undefined ? `<${prefix}f>${escapeText(formula)}</${prefix}f>` : "";
  const val = inline !== undefined ? `<${prefix}is>${tText(prefix, inline)}</${prefix}is>` : v !== "" ? `<${prefix}v>${v}</${prefix}v>` : "";
  return f || val ? `<${prefix}c${attrs}>${f}${val}</${prefix}c>` : `<${prefix}c${attrs}/>`;
}

/** Text edits for one worksheet part. Returns the edits and the element to declare. */
export function sheetEdits(plan: SheetPlan, sst: SharedStrings): { edits: TextEdit[]; declared: string; keys: string[] } {
  const keys = new Set<string>();
  const { sheet } = plan;
  const idx = sheet.index;
  const out = new Map<string, TextEdit>();
  const replace = (c: CellXml, xml: string) => out.set(c.ref, { start: c.el.start, end: c.el.end, insert: xml });
  const sharedIndex = (s: string) => sst.index(s);

  for (const [ref, formula] of plan.deshare ?? []) {
    const c = sheet.cells.get(ref);
    if (!c?.f) continue;
    const p = prefixOf(c.el);
    replace(c, rebuildCell(idx, c, { t: c.t === "n" ? null : c.t, v: "", dropFormula: false, keepValue: true, replaceF: `<${p}f>${escapeText(formula)}</${p}f>` }));
  }
  for (const w of plan.writes) {
    const c = sheet.cells.get(w.ref);
    if (!c?.f) continue;
    const tv = typeAndText(w.value, true, sharedIndex);
    const p = prefixOf(c.el);
    const replaceF = plan.deshare?.has(w.ref) ? `<${p}f>${escapeText(plan.deshare.get(w.ref)!)}</${p}f>` : undefined;
    replace(c, rebuildCell(idx, c, { ...tv, dropFormula: false, replaceF }));
  }
  let declared = sheet.sheetData.name;
  const extra: TextEdit[] = [];
  const created: InputWrite[] = [];
  for (const inp of [...plan.inputs].sort((x, y) => x.row - y.row || x.col - y.col)) {
    const c = sheet.cells.get(inp.ref);
    if (inp.styleOnly) {
      if (c) {
        if (out.has(c.ref)) throw new Error(`style and content change on ${c.ref} in one step`);
        const tag = startTag(idx, c.el);
        out.set(c.ref, { start: c.el.start, end: c.el.start + tag.length, insert: setAttr(tag, "s", inp.style ? String(inp.style) : null) });
      } else if (inp.style) created.push(inp);
      continue;
    }
    const isFormula = inp.formula !== undefined;
    const tv = inp.value ? typeAndText(inp.value, isFormula, sharedIndex) : { t: null as string | null, v: "" };
    if (c) replace(c, rebuildCell(idx, c, { ...tv, style: inp.style, dropFormula: true, newFormula: inp.formula }));
    else created.push({ ...inp, ...{ _tv: tv } } as InputWrite);
  }
  if (created.length) {
    const p = prefixOf(sheet.sheetData);
    const xmlOf = (inp: InputWrite) => {
      if (inp.styleOnly) return `<${p}c r="${inp.ref}" s="${inp.style}"/>`;
      const tv = (inp as InputWrite & { _tv: { t: string | null; v: string; inline?: string } })._tv;
      return newCell(p, inp.ref, tv.t, tv.v, tv.inline, inp.style, inp.formula);
    };
    const byRow = new Map<number, InputWrite[]>();
    for (const inp of created) byRow.set(inp.row, [...(byRow.get(inp.row) ?? []), inp]);
    for (const [rowNo, list] of byRow) {
      const row = sheet.rows.find((r) => r.r === rowNo);
      if (row) {
        // Each new cell goes before the first existing cell to its right.
        const inserts = new Map<number, string>();
        for (const inp of list) {
          const after = row.cells.find((x) => x.col > inp.col);
          const at = after ? after.el.start : row.el.selfClosing ? -1 : row.el.contentEnd;
          inserts.set(at, (inserts.get(at) ?? "") + xmlOf(inp));
        }
        const spans = row.el.attributes.spans;
        const m = spans ? /^(\d+):(\d+)$/.exec(spans) : null;
        let tag = startTag(idx, row.el);
        // A row with no r= that gains cells gets its address written (f2 sweep, POI InlineString.xlsx):
        // the new row after it carries one, and rows are compared by r.
        if (row.el.attributes.r === undefined) tag = setAttr(tag, "r", String(rowNo));
        if (m) {
          const lo = Math.min(Number(m[1]), ...list.map((x) => x.col)), hi = Math.max(Number(m[2]), ...list.map((x) => x.col));
          tag = setAttr(tag, "spans", `${lo}:${hi}`);
        }
        if (row.el.selfClosing) {
          extra.push({ start: row.el.start, end: row.el.end, insert: tag.replace(/\s*\/>$/, ">") + (inserts.get(-1) ?? "") + `</${row.el.name}>` });
          keys.add(`rowTag:${rowNo}`);
          continue;
        }
        if (tag !== startTag(idx, row.el)) {
          extra.push({ start: row.el.start, end: row.el.contentStart, insert: tag });
          keys.add(`rowTag:${rowNo}`);
        }
        for (const [at, xml] of inserts) extra.push({ start: at, end: at, insert: xml });
      } else {
        // A sheet whose rows are hidden unless written (sheetFormatPr zeroHeight, POI ExcelTables) keeps a new row hidden, as Excel does.
        const fmt = sheet.index.elements.find((e) => local(e.name) === "sheetFormatPr" && e.depth === 1);
        const hidden = /^(1|true)$/.test(fmt?.attributes.zeroHeight ?? "") ? ' hidden="1"' : "";
        const rowXml = `<${p}row r="${rowNo}"${hidden}>${list.map(xmlOf).join("")}</${p}row>`;
        keys.add(`rowTag:${rowNo}`);
        const next = sheet.rows.find((r) => r.r > rowNo);
        if (next) extra.push({ start: next.el.start, end: next.el.start, insert: rowXml });
        else if (sheet.sheetData.selfClosing) extra.push({ start: sheet.sheetData.start, end: sheet.sheetData.end, insert: "\u0000SD" + rowXml });
        else extra.push({ start: sheet.sheetData.contentEnd, end: sheet.sheetData.contentEnd, insert: rowXml });
      }
    }
    // A self-closing <sheetData/> becomes one element holding every new row.
    const sd = extra.filter((e) => e.insert.startsWith("\u0000SD"));
    if (sd.length) {
      const rows = sd.map((e) => e.insert.slice(3)).join("");
      for (const e of sd) extra.splice(extra.indexOf(e), 1);
      extra.push({ start: sheet.sheetData.start, end: sheet.sheetData.end, insert: startTag(idx, sheet.sheetData).replace(/\s*\/>$/, ">") + rows + `</${sheet.sheetData.name}>` });
    }
    // <dimension ref> must cover the new cells.
    const dim = sheet.dimension;
    // A ref with row 0 (POI poc-shared-strings writes rows and cells from 0) is read as it is, so the new cells still extend it.
    const loose = (ref: string): Range | null => {
      const m = /^([A-Z]{1,3})(\d{1,7})(?::([A-Z]{1,3})(\d{1,7}))?$/.exec(ref);
      if (!m) return null;
      const col = (c: string) => [...c].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
      const [r1, c1, r2, c2] = [Number(m[2]), col(m[1]!), Number(m[4] ?? m[2]), col(m[3] ?? m[1]!)];
      return { top: Math.min(r1, r2), left: Math.min(c1, c2), bottom: Math.max(r1, r2), right: Math.max(c1, c2) };
    };
    const cur: Range | null = dim ? (parseRange(dim.attributes.ref ?? "") ?? loose(dim.attributes.ref ?? "")) : null;
    if (dim && cur) {
      const blank = cur.top === 1 && cur.left === 1 && cur.bottom === 1 && cur.right === 1 && sheet.cells.size === 0;
      const rows = created.map((x) => x.row), cols = created.map((x) => x.col);
      const next = blank
        ? { top: Math.min(...rows), left: Math.min(...cols), bottom: Math.max(...rows), right: Math.max(...cols) }
        : { top: Math.min(cur.top, ...rows), left: Math.min(cur.left, ...cols), bottom: Math.max(cur.bottom, ...rows), right: Math.max(cur.right, ...cols) };
      const a = rangeToA1(next);
      if (a !== dim.attributes.ref) {
        extra.push({ start: dim.start, end: dim.selfClosing ? dim.end : dim.contentStart, insert: setAttr(startTag(idx, dim), "ref", a) });
        declared = idx.elements[0]!.name;
        keys.add("dimension");
      }
    }
  }
  // Two edits can touch the same row start tag only through `spans`; merge by keeping the last one per range.
  const edits = [...out.values(), ...extra].sort((a, b) => a.start - b.start || a.end - b.end);
  const merged: TextEdit[] = [];
  for (const e of edits) {
    const last = merged[merged.length - 1];
    if (last && e.start < last.end) throw new Error(`overlapping edits at ${e.start} in ${sheet.part}`);
    if (last && last.start === last.end && e.start === last.start && e.end === e.start) {
      merged[merged.length - 1] = { start: e.start, end: e.end, insert: last.insert + e.insert };
      continue;
    }
    merged.push(e);
  }
  // A cell is keyed by the address it writes (cell:<r>): one whose r= is not its own address
  // (POI invalid_cell_reference.xlsx: r="B" read as B1) is declared by both.
  for (const ref of out.keys()) {
    keys.add(`cell:${ref}`);
    const raw = sheet.cells.get(ref)?.el.attributes.r;
    if (raw !== undefined && raw !== ref) keys.add(`cell:${raw}`);
  }
  for (const c of created) keys.add(`cell:${c.ref}`);
  return { edits: merged, declared, keys: [...keys] };
}

/** Append new strings to sharedStrings.xml and bump count/uniqueCount. */
export async function sharedStringEdits(pkg: OpcPackage, part: string, sst: SharedStrings): Promise<{ edits: TextEdit[]; declared: string; append: true } | null> {
  if (!sst.added.length && !sst.references) return null;
  const idx = await pkg.indexXml(part);
  const root = idx.elements[0]!;
  const p = prefixOf(root);
  let tag = startTag(idx, root);
  if (root.attributes.uniqueCount !== undefined) tag = setAttr(tag, "uniqueCount", String(Number(root.attributes.uniqueCount) + sst.added.length));
  if (root.attributes.count !== undefined) tag = setAttr(tag, "count", String(Number(root.attributes.count) + sst.references));
  const items = sst.added.map((s) => `<${p}si>${tText(p, s)}</${p}si>`).join("");
  if (tag === startTag(idx, root) && !items) return null;
  if (root.selfClosing) return { edits: [{ start: root.start, end: root.end, insert: tag.replace(/\s*\/>$/, ">") + items + `</${root.name}>` }], declared: root.name, append: true };
  const edits: TextEdit[] = [{ start: root.start, end: root.contentStart, insert: tag }];
  if (items) edits.push({ start: root.contentEnd, end: root.contentEnd, insert: items });
  return { edits, declared: root.name, append: true };
}

/**
 * Remove calcChain entries of cells that no longer hold a formula.
 * Throws when that would leave calcChain empty (CT_CalcChain needs one <c>).
 */
export async function calcChainEdits(pkg: OpcPackage, part: string, sheetId: string, refs: ReadonlySet<string>): Promise<{ edits: TextEdit[]; declared: string; keys: string[] } | null> {
  if (!refs.size) return null;
  const idx = await pkg.indexXml(part);
  const root = idx.elements[0]!;
  const entries = idx.children(root).filter((k) => local(k.name) === "c");
  let cur = "";
  const withSheet = entries.map((e) => {
    if (e.attributes.i !== undefined) cur = e.attributes.i;
    return { e, i: cur };
  });
  const drop = new Set(withSheet.filter((x) => x.i === sheetId && refs.has(x.e.attributes.r ?? "")).map((x) => x.e.index));
  if (!drop.size) return null;
  if (drop.size === entries.length) throw new Error("calcChain would become empty");
  const edits: TextEdit[] = [];
  for (let k = 0; k < withSheet.length; k++) {
    const { e, i } = withSheet[k]!;
    if (!drop.has(e.index)) continue;
    edits.push({ start: e.start, end: e.end, insert: "" });
    // The next kept entry inherits `i` from the dropped one when it has none.
    const next = withSheet.slice(k + 1).find((x) => !drop.has(x.e.index));
    if (e.attributes.i !== undefined && next && next.e.attributes.i === undefined && next.i === i) {
      const prevKept = withSheet.slice(0, k).reverse().find((x) => !drop.has(x.e.index));
      if (!prevKept || prevKept.i !== i) edits.push({ start: next.e.start, end: next.e.selfClosing ? next.e.end : next.e.contentStart, insert: setAttr(startTag(idx, next.e), "i", i) });
    }
  }
  const dedup = new Map(edits.map((x) => [x.start, x]));
  return { edits: [...dedup.values()], declared: root.name, keys: entries.filter((e) => dedup.has(e.start)).map((e) => keyOf(idx, e) ?? `cell:${e.attributes.r}`) };
}

/** Set fullCalcOnLoad="1" on <calcPr>, creating it in schema order if absent. */
export function fullCalcEdit(wb: WorkbookXml): { edit: TextEdit; declared: string } | null {
  const idx = wb.workbookIndex;
  if (wb.calcPr) {
    if (wb.calcPr.attributes.fullCalcOnLoad === "1" || wb.calcPr.attributes.fullCalcOnLoad === "true") return null;
    const tag = startTag(idx, wb.calcPr);
    return { edit: { start: wb.calcPr.start, end: wb.calcPr.selfClosing ? wb.calcPr.end : wb.calcPr.contentStart, insert: setAttr(tag, "fullCalcOnLoad", "1") }, declared: wb.calcPr.name };
  }
  const root = idx.elements[0]!;
  const p = prefixOf(root);
  const before = ["sheets", "functionGroups", "externalReferences", "definedNames"];
  const anchor = idx.children(root).filter((k) => before.includes(local(k.name))).pop();
  const at = anchor ? anchor.end : root.contentEnd;
  return { edit: { start: at, end: at, insert: `<${p}calcPr fullCalcOnLoad="1"/>` }, declared: root.name };
}
