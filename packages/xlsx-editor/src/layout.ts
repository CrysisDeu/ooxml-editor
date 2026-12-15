/**
 * Worksheet layout edits: column widths and hidden columns (<cols>), row heights and
 * hidden rows (row start tags), merged cells (<mergeCells>), frozen panes (<pane> in the
 * sheet view). Each planner returns text edits on the sheet part's ORIGINAL text and the
 * L11 keys of the elements it means to change; nothing is read back from a diff.
 */
import type { OpcPackage, TextEdit, XmlElementSpan, XmlIndex } from "@ooxml-editor/opc-patch";
import { escapeAttr, inRange, local, parseRange, rangeToA1, toA1, type Range } from "./a1.js";
import { setAttr } from "./patch.js";
import { RefusedEdit } from "./refused.js";
import { readRels, type SheetXml } from "./workbook.js";

export interface SheetEdit {
  edits: TextEdit[];
  keys: string[];
}

const prefixOf = (el: XmlElementSpan) => (el.name.includes(":") ? el.name.slice(0, el.name.indexOf(":") + 1) : "");
const startTag = (idx: XmlIndex, el: XmlElementSpan) => idx.text.slice(el.start, el.selfClosing ? el.end : el.contentStart);
const num = (s: string | undefined) => (s === undefined ? undefined : Number(s));

/** CT_Worksheet's children in schema order. */
export const WORKSHEET_ORDER = [
  "sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData", "sheetCalcPr", "sheetProtection", "protectedRanges", "scenarios", "autoFilter", "sortState",
  "dataConsolidate", "customSheetViews", "mergeCells", "phoneticPr", "conditionalFormatting", "dataValidations", "hyperlinks", "printOptions", "pageMargins", "pageSetup",
  "headerFooter", "rowBreaks", "colBreaks", "customProperties", "cellWatches", "ignoredErrors", "smartTags", "drawing", "legacyDrawing", "legacyDrawingHF", "drawingHF",
  "picture", "oleObjects", "controls", "webPublishItems", "tableParts", "extLst",
];

export const rootOf = (sheet: SheetXml) => sheet.index.elements[0]!;
export const childOf = (sheet: SheetXml, name: string) => sheet.index.children(rootOf(sheet)).find((k) => local(k.name) === name);

/** Where a new worksheet child `name` goes: before the first child that comes after it in the schema. */
export function insertAt(sheet: SheetXml, name: string): number {
  const rank = WORKSHEET_ORDER.indexOf(name);
  const root = rootOf(sheet);
  for (const k of sheet.index.children(root)) {
    const r = WORKSHEET_ORDER.indexOf(local(k.name));
    // An unknown child (mc:AlternateContent) is passed only when a known one after it comes later.
    if (r > rank) return k.start;
  }
  return root.contentEnd;
}

// ---- columns -----------------------------------------------------------------

interface ColDef {
  min: number;
  max: number;
  /** Start tag without min/max, e.g. `<col width="9" customWidth="1"/>` reduced to its attributes. */
  attrs: Record<string, string>;
  el?: XmlElementSpan;
}

function colsOf(sheet: SheetXml): { el?: XmlElementSpan; defs: ColDef[] } {
  const el = childOf(sheet, "cols");
  if (!el || el.selfClosing) return { el, defs: [] };
  const defs = sheet.index.children(el).filter((k) => local(k.name) === "col").map((k) => {
    const { min, max, ...attrs } = k.attributes;
    return { min: Number(min), max: Number(max ?? min), attrs, el: k };
  });
  return { el, defs };
}

/** Attribute order Excel writes a <col> in. */
const COL_ATTRS = ["min", "max", "width", "style", "hidden", "bestFit", "customWidth", "phonetic", "outlineLevel", "collapsed"];

function colXml(prefix: string, min: number, max: number, attrs: Record<string, string>): string {
  const all: Record<string, string> = { min: String(min), max: String(max), ...attrs };
  const keys = Object.keys(all).sort((a, b) => (COL_ATTRS.indexOf(a) + 1 || 99) - (COL_ATTRS.indexOf(b) + 1 || 99));
  return `<${prefix}col ${keys.map((k) => `${k}="${escapeAttr(all[k]!)}"`).join(" ")}/>`;
}

/** Width of a column Excel shows when no <col> sets one. */
export function defaultColWidth(sheet: SheetXml): number {
  const f = childOf(sheet, "sheetFormatPr")?.attributes;
  const d = num(f?.defaultColWidth);
  if (d !== undefined && Number.isFinite(d)) return d;
  const base = num(f?.baseColWidth) ?? 8;
  // ECMA-376 18.3.1.81: baseColWidth plus padding (5 px of a 7 px digit).
  return Math.round((base + 5 / 7) * 256) / 256;
}

export interface ColRun {
  lo: number;
  hi: number;
  /** Attribute -> value; null removes it. */
  set: Record<string, string | null>;
}

/**
 * Columns lo..hi get `set` (attribute -> value, null removes it). Existing <col> spans
 * are split at lo and hi; columns with no <col> get one (attributes from `fresh`). Every
 * <col> the plan writes or replaces is keyed `col:<min>` (its original min, and the min of
 * each new piece); untouched <col> elements stay byte for byte.
 */
export function setColumns(sheet: SheetXml, lo: number, hi: number, set: Record<string, string | null>, fresh: () => Record<string, string>): SheetEdit {
  return setColumnsMany(sheet, [{ lo, hi, set }], fresh);
}

export function setColumnsMany(sheet: SheetXml, runs: readonly ColRun[], fresh: () => Record<string, string> = () => ({})): SheetEdit {
  for (const r of runs) if (r.lo < 1 || r.hi > 16384 || r.lo > r.hi) throw new RefusedEdit("Pick columns A to XFD.");
  const { el, defs } = colsOf(sheet);
  for (let i = 1; i < defs.length; i++) if (defs[i]!.min <= defs[i - 1]!.max) throw new RefusedEdit("This sheet's column list (<cols>) is out of order or overlaps; column widths cannot be changed here.");
  if (defs.some((d) => !(d.min >= 1 && d.max >= d.min && d.max <= 16384))) throw new RefusedEdit("This sheet's column list (<cols>) has a column outside A:XFD; column widths cannot be changed here.");
  const prefix = prefixOf(el ?? sheet.sheetData);
  const keys = new Set<string>();
  const runAt = (c: number) => runs.find((r) => r.lo <= c && c <= r.hi);
  const defAt = (c: number) => defs.find((d) => d.min <= c && c <= d.max);
  const touched = new Set(defs.filter((d) => runs.some((r) => r.lo <= d.max && r.hi >= d.min)));
  // Elementary intervals between every def and run edge.
  const cuts = new Set<number>();
  for (const d of defs) cuts.add(d.min).add(d.max + 1);
  for (const r of runs) cuts.add(r.lo).add(r.hi + 1);
  const points = [...cuts].sort((x, y) => x - y);
  const out: string[] = [];
  let open: { min: number; max: number; attrs: Record<string, string>; from?: ColDef; run?: ColRun } | null = null;
  const flush = () => {
    if (!open) return;
    out.push(colXml(prefix, open.min, open.max, open.attrs));
    keys.add(`col:${open.min}`);
    open = null;
  };
  const emitted = new Set<ColDef>();
  for (let i = 0; i + 1 < points.length; i++) {
    const a = points[i]!, b = points[i + 1]! - 1;
    const d = defAt(a), r = runAt(a);
    if (d && !touched.has(d)) {
      flush();
      if (!emitted.has(d)) out.push(sheet.index.text.slice(d.el!.start, d.el!.end));
      emitted.add(d);
      continue;
    }
    // A column with no <col> that the run only clears (unhide) needs none.
    if (!d && (!r || Object.values(r.set).every((v) => v === null))) {
      flush();
      continue;
    }
    if (d) keys.add(`col:${d.min}`);
    let attrs = { ...(d ? d.attrs : fresh()) };
    if (r) for (const [k, v] of Object.entries(r.set)) v === null ? delete attrs[k] : (attrs[k] = v);
    if (open && open.max === a - 1 && open.from === d && open.run === r) open.max = b;
    else {
      flush();
      open = { min: a, max: b, attrs, from: d, run: r };
    }
    attrs = {};
  }
  flush();
  const edits: TextEdit[] = [];
  const body = out.join("");
  if (!el) {
    const at = insertAt(sheet, "cols");
    edits.push({ start: at, end: at, insert: `<${prefix}cols>${body}</${prefix}cols>` });
  } else if (el.selfClosing) edits.push({ start: el.start, end: el.end, insert: startTag(sheet.index, el).replace(/\s*\/>$/, ">") + body + `</${el.name}>` });
  else edits.push({ start: el.contentStart, end: el.contentEnd, insert: body });
  // The container is keyed only when it is new: its own tag carries nothing that changes.
  if (!el || el.selfClosing) keys.add("cols");
  return { edits, keys: [...keys] };
}

/** Tables on the sheet, with their ranges. */
export async function tablesOf(pkg: OpcPackage, sheet: SheetXml): Promise<{ name: string; range: Range }[]> {
  const out: { name: string; range: Range }[] = [];
  for (const r of await readRels(pkg, sheet.part)) {
    if (!r.type.endsWith("/table") || r.external || !pkg.entries.some((e) => e.name === r.target)) continue;
    const root = (await pkg.indexXml(r.target)).elements[0]!;
    const range = parseRange(root.attributes.ref ?? "");
    if (range) out.push({ name: root.attributes.displayName ?? root.attributes.name ?? r.target, range });
  }
  return out;
}

// ---- rows ----------------------------------------------------------------------

/** Rows lo..hi get `set` on their start tags (ht, customHeight, hidden); missing rows get an empty <row>. */
export function setRows(sheet: SheetXml, lo: number, hi: number, set: Record<string, string | null>): SheetEdit {
  if (lo < 1 || hi > 1048576 || lo > hi) throw new RefusedEdit("Pick rows 1 to 1048576.");
  if (hi - lo + 1 > 20000) throw new RefusedEdit("Row height and hiding work on at most 20000 rows at a time.");
  const idx = sheet.index;
  const edits: TextEdit[] = [];
  const keys: string[] = [];
  const p = prefixOf(sheet.sheetData);
  const byR = new Map(sheet.rows.map((r) => [r.r, r]));
  const fresh: Record<number, string> = {};
  for (let r = lo; r <= hi; r++) {
    const row = byR.get(r);
    if (row) {
      const tag0 = startTag(idx, row.el);
      let tag = tag0;
      for (const [k, v] of Object.entries(set)) tag = setAttr(tag, k, v);
      // A row with no r= keeps its implied address: write it, so the next row stays where it was.
      if (row.el.attributes.r === undefined) tag = setAttr(tag, "r", String(r));
      if (tag === tag0) continue;
      edits.push({ start: row.el.start, end: row.el.selfClosing ? row.el.end : row.el.contentStart, insert: tag });
      keys.push(`rowTag:${r}`);
    } else {
      let tag = `<${p}row r="${r}"/>`;
      for (const [k, v] of Object.entries(set)) if (v !== null) tag = setAttr(tag, k, v);
      if (tag === `<${p}row r="${r}"/>`) continue;
      fresh[r] = tag;
      keys.push(`rowTag:${r}`);
    }
  }
  // New rows go before the first existing row after them (one insertion per place).
  const at = new Map<number, string>();
  for (const [r, tag] of Object.entries(fresh).map(([r, t]) => [Number(r), t] as const)) {
    const next = sheet.rows.find((x) => x.r > r);
    const pos = next ? next.el.start : sheet.sheetData.selfClosing ? -1 : sheet.sheetData.contentEnd;
    at.set(pos, (at.get(pos) ?? "") + tag);
  }
  for (const [pos, xml] of at) {
    if (pos === -1) edits.push({ start: sheet.sheetData.start, end: sheet.sheetData.end, insert: startTag(idx, sheet.sheetData).replace(/\s*\/>$/, ">") + xml + `</${sheet.sheetData.name}>` });
    else {
      // The next row's own start tag may change too (POI 59021: new row 2 before changed row 3): one edit there.
      const k = edits.findIndex((e) => e.start === pos);
      if (k >= 0) edits[k] = { ...edits[k]!, insert: xml + edits[k]!.insert };
      else edits.push({ start: pos, end: pos, insert: xml });
    }
  }
  return { edits, keys };
}

/** The point height Excel shows for a row. */
export function rowHeightOf(sheet: SheetXml, r: number): number {
  const row = sheet.rows.find((x) => x.r === r);
  const ht = num(row?.el.attributes.ht);
  if (ht !== undefined) return ht;
  return num(childOf(sheet, "sheetFormatPr")?.attributes.defaultRowHeight) ?? 15;
}

// ---- merged cells ---------------------------------------------------------------

export function mergeEdit(sheet: SheetXml, range: Range): SheetEdit {
  const el = childOf(sheet, "mergeCells");
  const idx = sheet.index;
  const ref = rangeToA1(range);
  const count = sheet.merges.length + 1;
  const p = prefixOf(el ?? sheet.sheetData);
  const item = `<${p}mergeCell ref="${ref}"/>`;
  if (!el) {
    const at = insertAt(sheet, "mergeCells");
    return { edits: [{ start: at, end: at, insert: `<${p}mergeCells count="1">${item}</${p}mergeCells>` }], keys: ["mergeCells", `merge:${ref}`] };
  }
  const tag = setAttr(startTag(idx, el), "count", String(count));
  if (el.selfClosing) return { edits: [{ start: el.start, end: el.end, insert: tag.replace(/\s*\/>$/, ">") + item + `</${el.name}>` }], keys: ["mergeCells", `merge:${ref}`] };
  return { edits: [{ start: el.start, end: el.contentStart, insert: tag }, { start: el.contentEnd, end: el.contentEnd, insert: item }], keys: ["mergeCells", `merge:${ref}`] };
}

export function unmergeEdit(sheet: SheetXml, merges: readonly XmlElementSpan[]): SheetEdit {
  const el = childOf(sheet, "mergeCells")!;
  const idx = sheet.index;
  const all = idx.children(el).filter((k) => local(k.name) === "mergeCell");
  const keys = ["mergeCells", ...merges.map((m) => `merge:${m.attributes.ref}`)];
  // CT_MergeCells needs one mergeCell: the last one takes the list with it.
  if (merges.length === all.length) return { edits: [{ start: el.start, end: el.end, insert: "" }], keys };
  const edits: TextEdit[] = [{ start: el.start, end: el.contentStart, insert: setAttr(startTag(idx, el), "count", String(all.length - merges.length)) }];
  for (const m of merges) edits.push({ start: m.start, end: m.end, insert: "" });
  return { edits, keys };
}

export function mergeElementsIn(sheet: SheetXml, range: Range): XmlElementSpan[] {
  const el = childOf(sheet, "mergeCells");
  if (!el || el.selfClosing) return [];
  return sheet.index.children(el).filter((k) => {
    const r = local(k.name) === "mergeCell" ? parseRange(k.attributes.ref ?? "") : null;
    return !!r && r.top <= range.bottom && r.bottom >= range.top && r.left <= range.right && r.right >= range.left;
  });
}

export const overlaps = (a: Range, b: Range) => a.top <= b.bottom && a.bottom >= b.top && a.left <= b.right && a.right >= b.left;
export { inRange };

// ---- frozen panes ---------------------------------------------------------------

/** The sheet view the panes live in: the first one (Excel writes one per workbook view). */
export function sheetViewOf(sheet: SheetXml): XmlElementSpan | undefined {
  const views = childOf(sheet, "sheetViews");
  return views && !views.selfClosing ? sheet.index.children(views).find((k) => local(k.name) === "sheetView") : undefined;
}

export function freezeEdit(sheet: SheetXml, rows: number, cols: number): SheetEdit {
  const view = sheetViewOf(sheet);
  if (!view) throw new RefusedEdit("This sheet has no sheet view (<sheetViews>); freezing panes is not supported for it.");
  if (rows < 0 || cols < 0 || rows >= 1048576 || cols >= 16384) throw new RefusedEdit("Freeze at most 1048575 rows and 16383 columns.");
  const idx = sheet.index;
  const p = prefixOf(view);
  const kids = view.selfClosing ? [] : idx.children(view);
  const pane = kids.find((k) => local(k.name) === "pane");
  const sels = kids.filter((k) => local(k.name) === "selection");
  if (!pane && rows === 0 && cols === 0) throw new RefusedEdit("The panes are not frozen.");
  const keys = [`sheetView:${view.attributes.workbookViewId ?? 0}`];
  if (pane) keys.push("pane");
  // Selections of the old panes go: a selection names a pane that must exist.
  const dropSel = sels.filter((s) => s.attributes.pane !== undefined && s.attributes.pane !== "topLeft");
  for (const s of dropSel) keys.push(`selection:${s.attributes.pane}`);
  let insert = "";
  if (rows || cols) {
    const activePane = rows && cols ? "bottomRight" : rows ? "bottomLeft" : "topRight";
    const top = toA1({ row: rows + 1, col: cols + 1 });
    insert = `<${p}pane${cols ? ` xSplit="${cols}"` : ""}${rows ? ` ySplit="${rows}"` : ""} topLeftCell="${top}" activePane="${activePane}" state="frozen"/>` + `<${p}selection pane="${activePane}" activeCell="${top}" sqref="${top}"/>`;
    keys.push("pane", `selection:${activePane}`);
  }
  const edits: TextEdit[] = [];
  if (view.selfClosing) {
    edits.push({ start: view.start, end: view.end, insert: startTag(idx, view).replace(/\s*\/>$/, ">") + insert + `</${view.name}>` });
  } else {
    // The pane comes first in CT_SheetView; drop the old one and the old panes' selections.
    const at = pane ? pane.start : view.contentStart;
    if (pane) edits.push({ start: pane.start, end: pane.end, insert });
    else edits.push({ start: at, end: at, insert });
    for (const s of dropSel) edits.push({ start: s.start, end: s.end, insert: "" });
  }
  return { edits, keys: [...new Set(keys)] };
}

/** Frozen rows and columns of the sheet (0, 0 when none). */
export function frozenOf(sheet: SheetXml): { rows: number; cols: number } {
  const view = sheetViewOf(sheet);
  const pane = view && !view.selfClosing ? sheet.index.children(view).find((k) => local(k.name) === "pane") : undefined;
  if (!pane || !/^frozen/.test(pane.attributes.state ?? "")) return { rows: 0, cols: 0 };
  return { rows: Number(pane.attributes.ySplit ?? 0), cols: Number(pane.attributes.xSplit ?? 0) };
}
