/**
 * Insert and delete rows or columns as range replacements. Everything in the
 * package that points at a moved cell moves with it; whatever this module does
 * not know how to move makes it refuse with CannotMove, before anything is written.
 *
 * Moved: cells (r=), rows (r=, spans=), formulas on every sheet (shared formulas
 * that would change are written out as plain formulas), array-formula ranges,
 * merges, dimension, conditional formatting (sqref and rule formulas), data
 * validation (sqref and formula1/2), hyperlinks, selections and panes,
 * protected ranges, ignored errors, autoFilter/sortState (rows only), row and
 * column page breaks, <cols> (columns), x14 extension sqref/f, defined names,
 * calcChain.
 * Refused: drawings, comments, tables, pivot tables, controls, OLE objects,
 * custom views, scenarios, a chart or pivot cache that reads the sheet,
 * 3-D references across the sheet, cutting through an array formula, data tables.
 */
import type { OpcPackage, TextEdit, XmlElementSpan, XmlIndex } from "@ooxml-editor/opc-patch";
import { escapeText, local, parseRange, PIVOT_CACHE_PART, rangeToA1, toA1 } from "./a1.js";
import { setAttr, type DeclaredEdit } from "./patch.js";
import { KeyedEdits, keyAround, keyAs } from "./declare.js";
import { keyOf } from "@ooxml-editor/keys";
import { dropCalcChain, mergeParts } from "./calc-chain.js";
import { planAnchors } from "./anchors.js";
import { planNotesMove } from "./notes-move.js";
import { planChartRefs } from "./chart-refs.js";
import { planTablesMove, planXmlCellsMove } from "./tables-move.js";
import { CannotMove, MAX_COL, MAX_ROW, shiftFormula, shiftIndex, shiftRefList, shiftSpan, translateFormula, type StructOp } from "./refs.js";
import { readRels, textOf, type CellXml, type SheetXml, type WorkbookXml } from "./workbook.js";

export { CannotMove, type StructOp } from "./refs.js";

const startTag = (idx: XmlIndex, el: XmlElementSpan) => idx.text.slice(el.start, el.selfClosing ? el.end : el.contentStart);
const prefixOf = (el: XmlElementSpan) => (el.name.includes(":") ? el.name.slice(0, el.name.indexOf(":") + 1) : "");

const REFUSE_ELEMENTS: Record<string, string> = {
  legacyDrawingHF: "header/footer pictures",
  oleObjects: "embedded objects",
  controls: "form controls",
  customSheetViews: "custom views",
  scenarios: "scenarios",
  cellWatches: "cell watches",
  dataConsolidate: "data consolidation",
  webPublishItems: "web publish items",
  smartTags: "smart tags",
};
const REFUSE_RELS: [RegExp, string][] = [
  [/\/threadedComment$/, "threaded comments"],
  [/\/pivotTable$/, "pivot tables"],
  [/\/(ctrlProp|control)$/, "form controls"],
  [/\/oleObject$/, "embedded objects"],
];

/** Elements (outside sheetData) whose ref-list attribute moves; if all of it is deleted the element goes. */
const REMOVABLE = new Set(["mergeCell", "conditionalFormatting", "dataValidation", "hyperlink", "protectedRange", "ignoredError"]);
/** Elements whose attribute moves but that must stay: clamp instead of removing. */
const CLAMP = new Set(["selection", "pane", "sheetView"]);
const FORMULA_CHILDREN = new Set(["formula", "formula1", "formula2"]);

export interface FormulaFix {
  sheet: string;
  ref: string;
  text: string;
}

export interface StructPlan {
  /** Per part: edits and the element to declare. */
  parts: Map<string, { edits: TextEdit[]; declared: string; keys?: string[] }>;
  /** Formula text of every formula cell after the op (for the engine). */
  formulas: FormulaFix[];
  /** Defined names after the op (for the engine). */
  names: { name: string; scope: number | null; text: string }[];
  /** Where each surviving cell of the op sheet went: old ref -> new ref. */
  moved: Map<string, string>;
  /** Cells of the op sheet that were deleted. */
  deleted: Set<string>;
  /** New cell lists per sheet (for the engine's watch list). */
  cellsAfter: Map<string, string[]>;
  /** New position -> the cell XML that ends up there (for value writes). */
  cellAt: Map<string, { sheet: SheetXml; cell: CellXml }>;
  /** Parts to take out of the package (the calcChain when its last entry goes). */
  remove: string[];
}

function moveCell(c: CellXml, op: StructOp): { row: number; col: number } | null {
  if (op.axis === "row") {
    const r = shiftIndex(c.row, op);
    return r === null ? null : { row: r, col: c.col };
  }
  const k = shiftIndex(c.col, op);
  return k === null ? null : { row: c.row, col: k };
}

/** Check everything that makes the op unsafe. Throws CannotMove. */
export async function checkMovable(pkg: OpcPackage, wb: WorkbookXml, sheet: SheetXml, op: StructOp): Promise<void> {
  const what = op.axis === "row" ? "rows" : "columns";
  for (const el of sheet.index.children(sheet.index.elements[0]!)) {
    const why = REFUSE_ELEMENTS[local(el.name)];
    if (why) throw new CannotMove(`This sheet has ${why}; inserting or deleting ${what} would leave them in the wrong place.`);
    if (local(el.name) === "autoFilter" && op.axis === "col") throw new CannotMove("This sheet has a filter; inserting or deleting columns would break its column numbers.");
  }
  for (const r of await readRels(pkg, sheet.part)) {
    const hit = REFUSE_RELS.find(([re]) => re.test(r.type));
    if (hit) throw new CannotMove(`This sheet has ${hit[1]}; inserting or deleting ${what} is not supported for it yet.`);
  }
  for (const el of sheet.index.elements) {
    const n = local(el.name);
    if (n === "slicerList" || n === "tableSlicerCache") throw new CannotMove(`This sheet has slicers; inserting or deleting ${what} is not supported for it yet.`);
  }
  const quoted = new RegExp(`(^|[^\\w.])('${sheet.name.replace(/'/g, "''").replace(/[.*+?^${}()|[\]\\]/g, "\\$&")}'|${sheet.name.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")})!`, "i");
  for (const e of pkg.entries) {
    // Charts follow the op (chart-refs.ts); a chart sheet's own XML naming the sheet is still refused.
    if (/^xl\/chartsheets\/[^/]+\.xml$/i.test(e.name)) {
      const t = await pkg.readText(e.name);
      for (const m of t.matchAll(/<(?:\w+:)?f>([\s\S]*?)<\/(?:\w+:)?f>/g)) if (quoted.test(m[1]!.replace(/&apos;/g, "'"))) throw new CannotMove(`A chart uses data on "${sheet.name}"; inserting or deleting ${what} would leave the chart pointing at the wrong cells.`);
    }
    if (PIVOT_CACHE_PART.test(e.name)) {
      const t = await pkg.readText(e.name);
      if (new RegExp(`sheet="${sheet.name.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")}"`, "i").test(t)) throw new CannotMove(`A pivot table reads data from "${sheet.name}"; inserting or deleting ${what} is not supported then.`);
    }
  }
  // Review 8, finding 13: an address past XFD1048576 (read as the address it implies) has no
  // place to move to.
  for (const e of sheet.index.elements) {
    const m = local(e.name) === "c" || local(e.name) === "row" ? /^([A-Z]+)?(\d+)$/.exec(e.attributes.r ?? "") : null;
    if (!m) continue;
    const col = m[1] ? [...m[1]].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) : 1;
    if (Number(m[2]) > MAX_ROW || col > MAX_COL) throw new CannotMove(`This sheet has a cell past the last column or row (${e.attributes.r}); inserting or deleting rows or columns is not supported for it.`);
  }
  const lim = op.axis === "row" ? MAX_ROW : MAX_COL;
  for (const c of sheet.cells.values()) {
    const at = op.axis === "row" ? c.row : c.col;
    if (!op.delete && at >= op.at && at + op.count > lim) throw new CannotMove(`Cells would be pushed off the sheet.`);
    if (c.f?.t === "dataTable") throw new CannotMove("This sheet has a what-if data table; it cannot be moved safely.");
    if (c.f?.t === "array" && c.f.ref) {
      const r = parseRange(c.f.ref)!;
      const [lo, hi] = op.axis === "row" ? [r.top, r.bottom] : [r.left, r.right];
      const last = op.at + op.count - 1;
      const cuts = op.delete ? lo <= last && hi >= op.at && !(lo >= op.at && hi <= last) : op.at > lo && op.at <= hi;
      if (cuts) throw new CannotMove(`The array formula in ${c.f.ref} would be cut in two.`);
    }
  }
  void wb;
}

/** Text of every formula of a sheet as Excel sees it (shared followers expanded). */
export function effectiveFormulas(sheet: SheetXml): Map<string, string> {
  const masters = new Map<string, CellXml>();
  for (const c of sheet.cells.values()) if (c.f?.t === "shared" && c.f.text && c.f.si !== undefined) masters.set(c.f.si, c);
  const out = new Map<string, string>();
  for (const c of sheet.cells.values()) {
    if (!c.f) continue;
    if (c.f.t === "shared" && !c.f.text) {
      const m = c.f.si !== undefined ? masters.get(c.f.si) : undefined;
      if (m) out.set(c.ref, translateFormula(m.f!.text, c.row - m.row, c.col - m.col));
      continue;
    }
    out.set(c.ref, c.f.text);
  }
  return out;
}

interface CellChange {
  newRef?: string;
  /** Replacement for the <f> element, written as a plain formula. */
  fText?: string;
  /** Array formula: new text and ref, keep t="array". */
  array?: { text: string; ref: string };
  remove?: boolean;
}

function rebuildMoved(idx: XmlIndex, c: CellXml, ch: CellChange, value?: { t: string | null; v: string }): string {
  let tag = startTag(idx, c.el).replace(/\s*\/>$/, ">");
  if (ch.newRef) tag = setAttr(tag, "r", ch.newRef);
  else if (!c.hasR) tag = setAttr(tag, "r", c.ref);
  if (value) tag = setAttr(tag, "t", value.t);
  const p = prefixOf(c.el);
  let inner = "";
  for (const k of c.el.selfClosing ? [] : idx.children(c.el)) {
    const n = local(k.name);
    if (n === "f" && ch.array) inner += setAttr(startTag(idx, k), "ref", ch.array.ref).replace(/\s*\/>$/, ">") + escapeText(ch.array.text) + `</${k.name}>`;
    else if (n === "f" && ch.fText !== undefined) inner += `<${p}f>${escapeText(ch.fText)}</${p}f>`;
    else if (n === "v" && value) inner += value.v !== "" ? `<${p}v>${value.v}</${p}v>` : "";
    else inner += idx.text.slice(k.start, k.end);
  }
  if (value && value.v !== "" && !c.v) inner += `<${p}v>${value.v}</${p}v>`;
  return `${tag}${inner}</${c.el.name}>`;
}

export interface ValueSource {
  /** New cell value text for a formula cell at its NEW position, or undefined to keep its <v>. */
  (sheet: string, newRef: string, cell: CellXml): { t: string | null; v: string } | undefined;
}

/** Edits for the op. `values` is consulted for formula cells after the move. */
export async function planStructural(pkg: OpcPackage, wb: WorkbookXml, op: StructOp, values?: ValueSource): Promise<StructPlan> {
  const sheet = wb.sheets.find((s) => s.name === op.sheet);
  if (!sheet) throw new CannotMove(`"${op.sheet}" is not a worksheet`);
  await checkMovable(pkg, wb, sheet, op);
  const order = wb.allSheetNames;
  const parts: StructPlan["parts"] = new Map();
  // Pictures, shapes and charts follow the op (anchors.ts).
  const anchors = await planAnchors(pkg, sheet, op);
  if (anchors) parts.set(anchors.part, { edits: anchors.edits, declared: anchors.declared, keys: anchors.keys });
  // Notes follow too (notes-move.ts).
  for (const m of await planNotesMove(pkg, sheet, op)) parts.set(m.part, { edits: m.edits, declared: m.declared, keys: m.keys });
  for (const c of await planChartRefs(pkg, wb, op)) parts.set(c.part, { edits: c.edits, declared: c.declared, keys: c.keys });
  for (const t of await planTablesMove(pkg, sheet, op)) parts.set(t.part, { edits: t.edits, declared: t.declared, keys: t.keys });
  for (const t of await planXmlCellsMove(pkg, sheet, op)) parts.set(t.part, { edits: t.edits, declared: t.declared, keys: t.keys });
  const formulas: FormulaFix[] = [];
  const moved = new Map<string, string>();
  const deleted = new Set<string>();
  const cellsAfter = new Map<string, string[]>();
  const cellAt = new Map<string, { sheet: SheetXml; cell: CellXml }>();

  for (const sh of wb.sheets) {
    const isOp = sh === sheet;
    const idx = sh.index;
    const K = new KeyedEdits();
    const edits = K.edits;
    const eff = effectiveFormulas(sh);
    const after = new Map<string, string>(); // old ref -> new formula text
    for (const [ref, text] of eff) after.set(ref, shiftFormula(text, op, { formulaSheet: sh.name, sheetOrder: order }));
    // Shared groups: keep a group only when nothing in it moves or changes.
    const groups = new Map<string, CellXml[]>();
    for (const c of sh.cells.values()) if (c.f?.t === "shared" && c.f.si !== undefined) groups.set(c.f.si, [...(groups.get(c.f.si) ?? []), c]);
    const deshare = new Set<string>();
    for (const [si, members] of groups) {
      const changes = members.some((m) => (isOp && (moveCell(m, op)?.row !== m.row || moveCell(m, op)?.col !== m.col)) || after.get(m.ref) !== eff.get(m.ref));
      if (changes) deshare.add(si);
    }
    const list: string[] = [];
    const changes = new Map<string, CellChange>();
    for (const c of sh.cells.values()) {
      const ch: CellChange = {};
      let newRef = c.ref;
      if (isOp) {
        const to = moveCell(c, op);
        if (!to) {
          deleted.add(c.ref);
          ch.remove = true;
          changes.set(c.ref, ch);
          continue;
        }
        newRef = toA1(to);
        moved.set(c.ref, newRef);
        if (newRef !== c.ref) ch.newRef = newRef;
      }
      if (c.f) {
        const text = after.get(c.ref);
        if (c.f.t === "array" && c.f.ref && text !== undefined) {
          const nl = isOp ? shiftRefList(c.f.ref, op) : c.f.ref;
          if (nl === null) throw new CannotMove(`The array formula in ${c.f.ref} would be deleted only in part.`);
          if (text !== c.f.text || nl !== c.f.ref) ch.array = { text, ref: nl };
        } else if (c.f.t === "shared" && c.f.si !== undefined && deshare.has(c.f.si) && text !== undefined) ch.fText = text;
        else if (text !== undefined && text !== c.f.text && c.f.t !== "shared") ch.fText = text;
        if (text !== undefined) formulas.push({ sheet: sh.name, ref: newRef, text });
      }
      list.push(newRef);
      cellAt.set(`${sh.name}!${newRef}`, { sheet: sh, cell: c });
      if (ch.newRef || ch.fText !== undefined || ch.array) changes.set(c.ref, ch);
    }
    cellsAfter.set(sh.name, list);

    // Rows.
    let outsideChanged = false;
    for (const row of sh.rows) {
      if (isOp && op.axis === "row") {
        const r0 = shiftIndex(row.r, op);
        // An empty row pushed past the last row goes, as in Excel (rows with cells were
        // refused above): review 6 sweep, Hancell files format rows up to 1048576.
        const r = r0 !== null && r0 > MAX_ROW && r0 > row.r ? null : r0;
        if (r === null) {
          K.push({ start: row.el.start, end: row.el.end, insert: "" }, keyOf(idx, row.el), ...row.cells.map((c) => keyOf(idx, c.el)));
          for (const c of row.cells) changes.delete(c.ref);
          continue;
        }
        if (r !== row.r || !row.el.attributes.r) {
          const tag = setAttr(startTag(idx, row.el), "r", String(r));
          K.push({ start: row.el.start, end: row.el.selfClosing ? row.el.end : row.el.contentStart, insert: tag }, keyOf(idx, row.el), keyAs(idx, row.el, tag));
        }
      } else if (isOp && op.axis === "col" && row.el.attributes.spans) {
        const m = /^(\d+):(\d+)$/.exec(row.el.attributes.spans);
        if (m) {
          const s = shiftSpan(Number(m[1]), Number(m[2]), op);
          const tag = setAttr(startTag(idx, row.el), "spans", s ? `${s[0]}:${s[1]}` : null);
          if (tag !== startTag(idx, row.el)) K.push({ start: row.el.start, end: row.el.selfClosing ? row.el.end : row.el.contentStart, insert: tag }, keyOf(idx, row.el));
        }
      }
      for (const c of row.cells) {
        const ch = changes.get(c.ref);
        const val = values && c.f && !ch?.remove ? values(sh.name, ch?.newRef ?? c.ref, c) : undefined;
        if (!ch && !val) continue;
        if (ch?.remove) {
          K.push({ start: c.el.start, end: c.el.end, insert: "" }, keyOf(idx, c.el));
          continue;
        }
        K.push({ start: c.el.start, end: c.el.end, insert: rebuildMoved(idx, c, ch ?? {}, val) }, keyOf(idx, c.el), `cell:${ch?.newRef ?? c.ref}`);
      }
    }

    // Everything outside sheetData.
    const sd = sh.sheetData;
    const removed: XmlElementSpan[] = [];
    const planned = new Map<number, string | null>(); // element index -> planned start tag (null: removed), for keyAs
    const inside = (e: XmlElementSpan, outer: XmlElementSpan) => e.start >= outer.start && e.end <= outer.end;
    const counts = new Map<XmlElementSpan, number>(); // parent -> removed children
    for (const el of idx.elements) {
      if (el.depth === 0 || inside(el, sd) || removed.some((r) => inside(el, r))) continue;
      const n = local(el.name);
      if (isOp) {
        let tag = startTag(idx, el);
        const tag0 = tag;
        let remove = false;
        // Selections and panes are left as they are: they are view state, any cell is
        // valid there, and the harness has no key for them (docs/handover/b5.md).
        if (CLAMP.has(n)) continue;
        for (const a of ["ref", "sqref", "activeCell", "topLeftCell"]) {
          const v = el.attributes[a];
          if (v === undefined || (a === "ref" && n === "definedName")) continue;
          if (n === "dimension") continue;
          let nv: string | null;
          try {
            nv = shiftRefList(v, op);
          } catch (e) {
            if (n === "hyperlink" || n === "selection" || n === "pane" || n === "sheetView") continue;
            throw e;
          }
          if (nv === null) {
            if (REMOVABLE.has(n)) remove = true;
            else if (CLAMP.has(n)) nv = toA1({ row: op.axis === "row" ? Math.max(1, op.at - 1) : 1, col: op.axis === "col" ? Math.max(1, op.at - 1) : 1 });
            else throw new CannotMove(`The ${n} range ${v} would be deleted entirely.`);
          }
          // A merge that shrinks to one cell is no merge: Excel treats B10:B10 as a broken record.
          if (nv !== null && n === "mergeCell") {
            const r = parseRange(nv);
            if (r && r.top === r.bottom && r.left === r.right) {
              remove = true;
              nv = null;
            }
          }
          if (nv !== null) tag = setAttr(tag, a, nv);
        }
        if (remove) {
          removed.push(el);
          planned.set(el.index, null);
          K.push({ start: el.start, end: el.end, insert: "" }, keyAround(idx, el), keyOf(idx, idx.elements[el.parent]!));
          const parent = idx.elements[el.parent]!;
          counts.set(parent, (counts.get(parent) ?? 0) + 1);
          outsideChanged = true;
          continue;
        }
        if (n === "brk" && el.attributes.id !== undefined) {
          const parentName = local(idx.elements[el.parent]!.name);
          if ((parentName === "rowBreaks" && op.axis === "row") || (parentName === "colBreaks" && op.axis === "col")) {
            const id = shiftIndex(Number(el.attributes.id), op);
            if (id === null) {
              removed.push(el);
              K.push({ start: el.start, end: el.end, insert: "" }, keyOf(idx, el), keyOf(idx, idx.elements[el.parent]!));
              const parent = idx.elements[el.parent]!;
              counts.set(parent, (counts.get(parent) ?? 0) + 1);
              outsideChanged = true;
              continue;
            }
            tag = setAttr(tag, "id", String(id));
          }
        }
        if (n === "col" && op.axis === "col") {
          const s = shiftSpan(Number(el.attributes.min), Number(el.attributes.max), op);
          if (!s) {
            removed.push(el);
            K.push({ start: el.start, end: el.end, insert: "" }, keyOf(idx, el), keyOf(idx, idx.elements[el.parent]!));
            // An emptied <cols> goes too: the schema wants at least one <col> (review 10 sweep, roo numeric-link.xlsx).
            const parent = idx.elements[el.parent]!;
            counts.set(parent, (counts.get(parent) ?? 0) + 1);
            outsideChanged = true;
            continue;
          }
          tag = setAttr(setAttr(tag, "min", String(s[0])), "max", String(Math.min(s[1], MAX_COL)));
        }
        if (tag !== tag0) {
          planned.set(el.index, tag);
          K.push({ start: el.start, end: el.selfClosing ? el.end : el.contentStart, insert: tag }, keyAround(idx, el), keyAs(idx, el, tag, planned));
          outsideChanged = true;
        }
      }
      // Formula text in conditional formatting, data validation and x14 extensions.
      const parentName = el.parent >= 0 ? local(idx.elements[el.parent]!.name) : "";
      const isFormula = (FORMULA_CHILDREN.has(n) && (parentName === "cfRule" || parentName === "dataValidation")) || el.name === "xm:f";
      if (isFormula && !el.selfClosing) {
        const text = textOf(idx, el);
        const nt = shiftFormula(text, op, { formulaSheet: sh.name, sheetOrder: order });
        if (nt !== text) {
          K.push({ start: el.contentStart, end: el.contentEnd, insert: escapeText(nt) }, keyAround(idx, el));
          outsideChanged = true;
        }
      }
      if (isOp && el.name === "xm:sqref" && !el.selfClosing) {
        const text = textOf(idx, el);
        const nt = shiftRefList(text, op);
        if (nt === null) throw new CannotMove("A conditional format or validation from a newer Excel would be deleted entirely.");
        if (nt !== text) {
          K.push({ start: el.contentStart, end: el.contentEnd, insert: nt }, keyAround(idx, el));
          outsideChanged = true;
        }
      }
    }
    // Parent counts after removals; an emptied container goes too.
    for (const [parent, gone] of counts) {
      const kids = idx.children(parent).length;
      if (kids - gone <= 0) {
        edits.splice(0, edits.length, ...edits.filter((e) => !(e.start >= parent.start && e.end <= parent.end)));
        K.push({ start: parent.start, end: parent.end, insert: "" }, keyAround(idx, parent));
        continue;
      }
      const tag = startTag(idx, parent);
      let nt = tag;
      if (parent.attributes.count !== undefined) nt = setAttr(nt, "count", String(Number(parent.attributes.count) - gone));
      if (parent.attributes.manualBreakCount !== undefined) nt = setAttr(nt, "manualBreakCount", String(Math.max(0, Number(parent.attributes.manualBreakCount) - gone)));
      if (nt !== tag) K.push({ start: parent.start, end: parent.contentStart, insert: nt }, keyAround(idx, parent));
    }
    // <dimension> from the cells that remain.
    if (isOp && sh.dimension) {
      const rows: number[] = [], cols: number[] = [];
      for (const r of list) {
        const m = /^([A-Z]+)(\d+)$/.exec(r)!;
        let c = 0;
        for (const ch of m[1]!) c = c * 26 + ch.charCodeAt(0) - 64;
        cols.push(c);
        rows.push(Number(m[2]));
      }
      // A reduce, not Math.min(...): spreading 100 000 cells overflows the stack (POI bug62181.xlsx).
      const lo = (a: number[]) => a.reduce((x, y) => (y < x ? y : x)), hi = (a: number[]) => a.reduce((x, y) => (y > x ? y : x));
      const ref = rows.length ? rangeToA1({ top: lo(rows), left: lo(cols), bottom: hi(rows), right: hi(cols) }) : "A1";
      if (ref !== sh.dimension.attributes.ref) {
        K.push({ start: sh.dimension.start, end: sh.dimension.selfClosing ? sh.dimension.end : sh.dimension.contentStart, insert: setAttr(startTag(idx, sh.dimension), "ref", ref) }, "dimension");
        outsideChanged = true;
      }
    }
    if (edits.length) {
      edits.sort((a, b) => a.start - b.start || a.end - b.end);
      for (let i = 1; i < edits.length; i++) if (edits[i]!.start < edits[i - 1]!.end) throw new CannotMove(`internal: overlapping edits in ${sh.part}`);
      // The op itself (review 4, finding 1): the harness compares every moved cell with its source.
      if (isOp) K.key(`shift:${op.axis}:${op.at}:${op.delete ? -op.count : op.count}`);
      parts.set(sh.part, { edits, declared: outsideChanged ? idx.elements[0]!.name : sd.name, keys: [...K.keys] });
    }
  }

  // Defined names.
  const names: StructPlan["names"] = [];
  const WK = new KeyedEdits();
  const wbEdits = WK.edits;
  const wIdx = wb.workbookIndex;
  for (const el of wIdx.elements) {
    if (local(el.name) !== "definedName" || el.selfClosing) continue;
    const text = textOf(wIdx, el);
    const scope = el.attributes.localSheetId !== undefined ? Number(el.attributes.localSheetId) : null;
    const nt = shiftFormula(text, op, { formulaSheet: null, sheetOrder: order });
    if (nt !== text) {
      WK.push({ start: el.contentStart, end: el.contentEnd, insert: escapeText(nt) }, keyOf(wIdx, el));
      names.push({ name: el.attributes.name ?? "", scope, text: nt });
    }
  }
  if (wbEdits.length) {
    const dn = wIdx.elements.find((e) => local(e.name) === "definedNames")!;
    parts.set(wb.workbookPart, { edits: wbEdits, declared: dn.name, keys: [...WK.keys] });
  }

  // calcChain: move the op sheet's entries, drop the deleted ones.
  if (wb.calcChainPart) {
    const idx = await pkg.indexXml(wb.calcChainPart);
    const root = idx.elements[0]!;
    const entries = idx.children(root).filter((k) => local(k.name) === "c");
    let cur = "";
    const CK = new KeyedEdits();
    const ccEdits = CK.edits;
    const info = entries.map((e) => {
      if (e.attributes.i !== undefined) cur = e.attributes.i;
      return { e, i: cur };
    });
    const dropped = new Set<number>();
    for (const { e, i } of info) {
      if (i !== sheet.sheetId) continue;
      const r = e.attributes.r ?? "";
      if (deleted.has(r)) dropped.add(e.index);
    }
    // The op deletes the last formula of the workbook: the chain goes (calc-chain.ts).
    if (dropped.size && dropped.size === entries.length) {
      const d = await dropCalcChain(pkg, wb);
      mergeParts(parts, d.parts);
      return { parts, formulas, names, moved, deleted, cellsAfter, cellAt, remove: d.remove };
    }
    for (let k = 0; k < info.length; k++) {
      const { e, i } = info[k]!;
      if (dropped.has(e.index)) {
        CK.push({ start: e.start, end: e.end, insert: "" }, keyOf(idx, e));
        continue;
      }
      let tag = startTag(idx, e);
      const t0 = tag;
      if (i === sheet.sheetId) {
        const to = moved.get(e.attributes.r ?? "");
        if (to && to !== e.attributes.r) tag = setAttr(tag, "r", to);
      }
      // An entry that inherited `i` from a dropped one must now say it.
      if (e.attributes.i === undefined) {
        const prev = info.slice(0, k).reverse().find((x) => !dropped.has(x.e.index));
        if (!prev || prev.i !== i) tag = setAttr(tag, "i", i);
      }
      // The entry as planned: its new ref on the same sheet (i).
      if (tag !== t0) CK.push({ start: e.start, end: e.selfClosing ? e.end : e.contentStart, insert: tag }, keyOf(idx, e), `cell:${/\br="([^"]*)"/.exec(tag)?.[1] ?? e.attributes.r}@${i}`);
    }
    if (ccEdits.length) parts.set(wb.calcChainPart, { edits: ccEdits, declared: root.name, keys: [...CK.keys] });
  }
  return { parts, formulas, names, moved, deleted, cellsAfter, cellAt, remove: [] };
}

export function declaredFrom(parts: StructPlan["parts"]): DeclaredEdit[] {
  return [...parts.entries()].map(([part, p]) => ({ part, element: p.declared }));
}
