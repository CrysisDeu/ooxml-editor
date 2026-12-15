/**
 * Auto filter (<autoFilter> and the rows it hides) and data validation lists
 * (<dataValidations>). Planners on the sheet part's original text, with the L11 keys
 * they mean to change, like layout.ts.
 */
import type { TextEdit, XmlElementSpan } from "@ooxml-editor/opc-patch";
import { escapeAttr, escapeText, local, parseRange, rangeToA1, toA1, type Range } from "./a1.js";
import { childOf, insertAt, overlaps, setRows, type SheetEdit } from "./layout.js";
import { setAttr } from "./patch.js";
import { RefusedEdit } from "./refused.js";
import { cachedValue, textOf, type SheetXml } from "./workbook.js";

const prefixOf = (el: XmlElementSpan) => (el.name.includes(":") ? el.name.slice(0, el.name.indexOf(":") + 1) : "");

function combine(...parts: SheetEdit[]): SheetEdit {
  return { edits: parts.flatMap((p) => p.edits), keys: [...new Set(parts.flatMap((p) => p.keys))] };
}

// ---- auto filter ------------------------------------------------------------------

export function filterRange(sheet: SheetXml): Range | null {
  const af = childOf(sheet, "autoFilter");
  return af ? parseRange(af.attributes.ref ?? "") : null;
}

/** The text a filter compares a cell by: its value as the file holds it. */
export function filterText(sheet: SheetXml, sst: readonly string[], row: number, col: number): string {
  const c = sheet.cells.get(toA1({ row, col }));
  if (!c) return "";
  const v = cachedValue(c, sst);
  if (v.type === "number") return c.v?.text.trim() ?? String(v.value);
  if (v.type === "bool") return v.value ? "TRUE" : "FALSE";
  return v.type === "empty" ? "" : String(v.value);
}

/** Rows lo..hi hidden or shown, only where that changes the row. */
function showRows(sheet: SheetXml, rows: readonly number[], hidden: boolean): SheetEdit {
  const out: SheetEdit[] = [];
  for (const r of rows) out.push(setRows(sheet, r, r, { hidden: hidden ? "1" : null }));
  return combine(...out);
}

const isHidden = (sheet: SheetXml, r: number) => /^(1|true)$/.test(sheet.rows.find((x) => x.r === r)?.el.attributes.hidden ?? "");

export function autoFilterOn(sheet: SheetXml, range: Range): SheetEdit {
  if (childOf(sheet, "autoFilter")) throw new RefusedEdit("This sheet already has a filter.");
  if (range.top === range.bottom) throw new RefusedEdit("A filter needs a header row and at least one row below it.");
  for (const m of sheet.merges) if (m.top === range.top && overlaps(m, range)) throw new RefusedEdit("The header row has merged cells; a filter on it is not supported.");
  const p = prefixOf(sheet.sheetData);
  const at = insertAt(sheet, "autoFilter");
  return { edits: [{ start: at, end: at, insert: `<${p}autoFilter ref="${rangeToA1(range)}"/>` }], keys: ["autoFilter"] };
}

/** Remove the filter and show the rows it hid. */
export function autoFilterOff(sheet: SheetXml): SheetEdit {
  const af = childOf(sheet, "autoFilter");
  if (!af) throw new RefusedEdit("This sheet has no filter.");
  const r = parseRange(af.attributes.ref ?? "");
  const hidden = r ? Array.from({ length: r.bottom - r.top }, (_, i) => r.top + 1 + i).filter((x) => isHidden(sheet, x)) : [];
  const edits: TextEdit[] = [{ start: af.start, end: af.end, insert: "" }];
  // A sortState that belongs with the filter's rows stays (it is the sheet's own); only the filter goes.
  return combine({ edits, keys: ["autoFilter"] }, showRows(sheet, hidden, false));
}

interface FilterColumn {
  colId: number;
  values: string[];
  blank: boolean;
}

/** The filter's columns, or a refusal when one uses rules this editor cannot evaluate. */
function readColumns(sheet: SheetXml, af: XmlElementSpan): FilterColumn[] {
  const idx = sheet.index;
  const out: FilterColumn[] = [];
  for (const fc of af.selfClosing ? [] : idx.children(af)) {
    if (local(fc.name) !== "filterColumn") continue;
    const kids = idx.children(fc);
    const filters = kids.find((k) => local(k.name) === "filters");
    if (kids.length !== 1 || !filters || filters.attributes.calendarType !== undefined) throw new RefusedEdit("The filter uses rules other than a list of values (custom, top 10, colour or date filters); changing it is not supported here.");
    const vals = filters.selfClosing ? [] : idx.children(filters);
    if (vals.some((v) => local(v.name) !== "filter")) throw new RefusedEdit("The filter uses date groups; changing it is not supported here.");
    out.push({ colId: Number(fc.attributes.colId), values: vals.map((v) => v.attributes.val ?? ""), blank: /^(1|true)$/.test(filters.attributes.blank ?? "") });
  }
  return out;
}

/**
 * Show only rows whose cell in column `col` is one of `values` (an empty string is a
 * blank cell); `values === null` clears that column's filter. Every row of the filter
 * range is then shown or hidden from all of its column filters.
 */
export function filterBy(sheet: SheetXml, sst: readonly string[], col: number, values: readonly string[] | null, numberFormatOk: (row: number, col: number) => boolean): SheetEdit {
  const af = childOf(sheet, "autoFilter");
  if (!af) throw new RefusedEdit("Turn the filter on first.");
  const r = parseRange(af.attributes.ref ?? "");
  if (!r) throw new RefusedEdit("The filter's range cannot be read.");
  if (col < r.left || col > r.right) throw new RefusedEdit("That column is outside the filter.");
  const cols = readColumns(sheet, af).filter((c) => c.colId !== col - r.left);
  if (values !== null) {
    for (let row = r.top + 1; row <= r.bottom; row++) if (!numberFormatOk(row, col)) throw new RefusedEdit(`${toA1({ row, col })} shows a formatted number; Excel filters on the formatted text, which this editor does not compute, so the filter is refused.`);
    const uniq = [...new Set(values)];
    cols.push({ colId: col - r.left, values: uniq.filter((v) => v !== ""), blank: uniq.includes("") });
    cols.sort((a, b) => a.colId - b.colId);
  }
  const p = prefixOf(af);
  const colXml = (c: FilterColumn) =>
    `<${p}filterColumn colId="${c.colId}">` + (c.values.length ? `<${p}filters${c.blank ? ' blank="1"' : ""}>${c.values.map((v) => `<${p}filter val="${escapeAttr(v)}"/>`).join("")}</${p}filters>` : `<${p}filters${c.blank ? ' blank="1"' : ""}/>`) + `</${p}filterColumn>`;
  const idx = sheet.index;
  const keep = af.selfClosing ? [] : idx.children(af).filter((k) => local(k.name) !== "filterColumn");
  const tag = idx.text.slice(af.start, af.selfClosing ? af.end : af.contentStart).replace(/\s*\/>$/, ">");
  const body = cols.map(colXml).join("") + keep.map((k) => idx.text.slice(k.start, k.end)).join("");
  const xml = body ? `${tag}${body}</${af.name}>` : tag.replace(/>$/, "/>");
  const show: number[] = [], hide: number[] = [];
  for (let row = r.top + 1; row <= r.bottom; row++) {
    const visible = cols.every((c) => {
      const t = filterText(sheet, sst, row, r.left + c.colId);
      return t === "" ? c.blank : c.values.some((v) => v.toLowerCase() === t.toLowerCase());
    });
    if (visible === isHidden(sheet, row)) (visible ? show : hide).push(row);
  }
  return combine({ edits: [{ start: af.start, end: af.end, insert: xml }], keys: ["autoFilter"] }, showRows(sheet, show, false), showRows(sheet, hide, true));
}

/** Drop every column filter (the filter stays on) and show the rows of its range. */
export function clearAllFilters(sheet: SheetXml): SheetEdit {
  const af = childOf(sheet, "autoFilter");
  const r = af ? parseRange(af.attributes.ref ?? "") : null;
  if (!af || !r) throw new RefusedEdit("This sheet has no filter.");
  const idx = sheet.index;
  const cols = af.selfClosing ? [] : idx.children(af).filter((k) => local(k.name) === "filterColumn");
  const hidden = Array.from({ length: r.bottom - r.top }, (_, i) => r.top + 1 + i).filter((x) => isHidden(sheet, x));
  if (!cols.length && !hidden.length) throw new RefusedEdit("No column of the filter is filtered.");
  return combine({ edits: cols.map((c) => ({ start: c.start, end: c.end, insert: "" })), keys: cols.length ? ["autoFilter"] : [] }, showRows(sheet, hidden, false));
}

/** Distinct values of a filter column, for the filter menu ("" = blanks). */
export function filterValues(sheet: SheetXml, sst: readonly string[], col: number): string[] {
  const r = filterRange(sheet);
  if (!r) return [];
  const seen = new Map<string, string>();
  for (let row = r.top + 1; row <= r.bottom; row++) {
    const t = filterText(sheet, sst, row, col);
    if (!seen.has(t.toLowerCase())) seen.set(t.toLowerCase(), t);
  }
  return [...seen.values()];
}

// ---- data validation lists ----------------------------------------------------------

export interface ValidationInfo {
  sqref: string;
  type: string;
  /** The list as typed ("a,b,c" or "=$A$1:$A$5"), for type list. */
  list?: string;
}

function dvElements(sheet: SheetXml): { box?: XmlElementSpan; items: XmlElementSpan[] } {
  const box = childOf(sheet, "dataValidations");
  return { box, items: box && !box.selfClosing ? sheet.index.children(box).filter((k) => local(k.name) === "dataValidation") : [] };
}

const sqrefRanges = (sqref: string) => sqref.trim().split(/\s+/).map(parseRange).filter((r): r is Range => !!r);

/** Data validations in the sheet's extLst (Excel 2010: lists on another sheet) cover these ranges. */
function x14Ranges(sheet: SheetXml): Range[] {
  const idx = sheet.index;
  return idx.elements.filter((e) => local(e.name) === "sqref" && local(idx.elements[e.parent]?.name ?? "") === "dataValidation").flatMap((e) => sqrefRanges(textOf(idx, e)));
}

export function validationAt(sheet: SheetXml, row: number, col: number): ValidationInfo | null {
  for (const dv of dvElements(sheet).items) {
    if (!sqrefRanges(dv.attributes.sqref ?? "").some((r) => r.top <= row && row <= r.bottom && r.left <= col && col <= r.right)) continue;
    const f1 = sheet.index.children(dv).find((k) => local(k.name) === "formula1");
    const t = f1 ? textOf(sheet.index, f1) : "";
    return { sqref: dv.attributes.sqref ?? "", type: dv.attributes.type ?? "none", list: dv.attributes.type === "list" ? (/^".*"$/s.test(t) ? t.slice(1, -1).replace(/""/g, '"') : "=" + t) : undefined };
  }
  return null;
}

/** The <formula1> text for a list typed as "a,b,c" or "=Sheet!$A$1:$A$5". */
export function listFormula(list: string): string {
  const t = list.trim();
  if (!t) throw new RefusedEdit("Type the list's items, separated by commas (or a range such as =$A$1:$A$5).");
  if (t.startsWith("=")) {
    const f = t.slice(1).trim();
    if (!f || /[{}"]/.test(f)) throw new RefusedEdit("A list source is a range or a name, e.g. =$A$1:$A$5.");
    return f;
  }
  const items = t.split(",").map((x) => x.trim());
  if (items.some((x) => !x)) throw new RefusedEdit("An item of the list is empty.");
  const f = `"${items.join(",").replace(/"/g, '""')}"`;
  // Excel's limit for a typed list.
  if (f.length - 2 > 255) throw new RefusedEdit("A typed list holds at most 255 characters; put the items in cells and use a range.");
  return f;
}

function dvXml(p: string, sqref: string, formula1: string): string {
  return `<${p}dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="${escapeAttr(sqref)}"><${p}formula1>${escapeText(formula1)}</${p}formula1></${p}dataValidation>`;
}

export function addValidation(sheet: SheetXml, range: Range, list: string): SheetEdit {
  const f = listFormula(list);
  const { box, items } = dvElements(sheet);
  for (const dv of items) if (sqrefRanges(dv.attributes.sqref ?? "").some((r) => overlaps(r, range))) throw new RefusedEdit(`The cells already have a validation rule (${dv.attributes.sqref}); edit or remove it instead.`);
  if (x14Ranges(sheet).some((r) => overlaps(r, range))) throw new RefusedEdit("The cells have an Excel 2010 validation rule (in the sheet's extensions); changing it is not supported here.");
  const sqref = rangeToA1(range);
  const p = prefixOf(box ?? sheet.sheetData);
  const item = dvXml(p, sqref, f);
  const keys = ["dataValidations", `dv:${sqref}`];
  if (!box) {
    const at = insertAt(sheet, "dataValidations");
    return { edits: [{ start: at, end: at, insert: `<${p}dataValidations count="1">${item}</${p}dataValidations>` }], keys };
  }
  const idx = sheet.index;
  const tag = setAttr(idx.text.slice(box.start, box.selfClosing ? box.end : box.contentStart), "count", String(items.length + 1));
  if (box.selfClosing) return { edits: [{ start: box.start, end: box.end, insert: tag.replace(/\s*\/>$/, ">") + item + `</${box.name}>` }], keys };
  return { edits: [{ start: box.start, end: box.contentStart, insert: tag }, { start: box.contentEnd, end: box.contentEnd, insert: item }], keys };
}

function dvAt(sheet: SheetXml, row: number, col: number): { box: XmlElementSpan; items: XmlElementSpan[]; dv: XmlElementSpan } {
  const { box, items } = dvElements(sheet);
  const dv = items.find((d) => sqrefRanges(d.attributes.sqref ?? "").some((r) => r.top <= row && row <= r.bottom && r.left <= col && col <= r.right));
  if (!box || !dv) throw new RefusedEdit("The cell has no validation rule.");
  return { box, items, dv };
}

const dvKey = (items: XmlElementSpan[], dv: XmlElementSpan) => {
  const same = items.filter((d) => d.attributes.sqref === dv.attributes.sqref);
  const k = same.indexOf(dv);
  return k > 0 ? `dv:${dv.attributes.sqref}#${k}` : `dv:${dv.attributes.sqref}`;
};

/** Change the items of the list rule that covers (row, col); its other settings stay. */
export function editValidation(sheet: SheetXml, row: number, col: number, list: string): SheetEdit {
  const f = listFormula(list);
  const { items, dv } = dvAt(sheet, row, col);
  if (dv.attributes.type !== "list") throw new RefusedEdit(`The cell's rule is a ${dv.attributes.type ?? "custom"} rule, not a list; remove it and add a list instead.`);
  const idx = sheet.index;
  const f1 = idx.children(dv).find((k) => local(k.name) === "formula1");
  if (!f1) throw new RefusedEdit("The list rule has no formula to change.");
  const p = prefixOf(f1);
  return { edits: [{ start: f1.start, end: f1.end, insert: `<${p}formula1>${escapeText(f)}</${p}formula1>` }], keys: [dvKey(items, dv)] };
}

/** Remove the rule that covers (row, col), for all of its cells. */
export function removeValidation(sheet: SheetXml, row: number, col: number): SheetEdit {
  const { box, items, dv } = dvAt(sheet, row, col);
  const idx = sheet.index;
  // CT_DataValidations holds at least one rule: the last one takes the list with it.
  if (items.length === 1) return { edits: [{ start: box.start, end: box.end, insert: "" }], keys: ["dataValidations", dvKey(items, dv)] };
  const tag = setAttr(idx.text.slice(box.start, box.contentStart), "count", String(items.length - 1));
  return { edits: [{ start: box.start, end: box.contentStart, insert: tag }, { start: dv.start, end: dv.end, insert: "" }], keys: ["dataValidations", dvKey(items, dv)] };
}
