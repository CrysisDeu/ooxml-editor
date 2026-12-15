/**
 * One editing session on one .xlsx: edit cells, paste, styles, insert/delete
 * rows and columns; recalculate with the engine; write the change list through
 * opc-patch; undo and redo. Every action is one history step.
 */
import { openPackage, type OpcPackage, type TextEdit } from "@ooxml-editor/opc-patch";
import { colName, inRange, parseA1, parseRange, rangeToA1, toA1, type Range } from "./a1.js";
import { type CellRefIn, type EditOutcome, type Engine, type EngineOp } from "./engine.js";
import { calcChainEdits, fullCalcEdit, sharedStringEdits, SharedStrings, sheetEdits, typeAndText, type DeclaredEdit, type InputWrite, type SheetPlan } from "./patch.js";
import { CannotMove, effectiveFormulas, planStructural, type StructOp, type ValueSource } from "./structural.js";
import { planSheetOp, type SheetAction } from "./sheets.js";
import { declare, Intents } from "./declare.js";
import { currentRegion, planSort, type SortOptions } from "./sort.js";
import { planNote, readNotes, type NoteOp } from "./notes.js";
export type { NoteOp } from "./notes.js";
import { addValidation, autoFilterOff, autoFilterOn, clearAllFilters, editValidation, filterBy, filterRange, filterValues, removeValidation, validationAt, type ValidationInfo } from "./data-tools.js";
export type { ValidationInfo } from "./data-tools.js";
export type { SortOptions } from "./sort.js";
import { defaultColWidth, freezeEdit, frozenOf, mergeEdit, mergeElementsIn, overlaps, setColumns, setColumnsMany, setRows, tablesOf, unmergeEdit, type SheetEdit } from "./layout.js";

/** Edits for one part, with what they intend (keys, append-only). */
export interface PartEdits {
  edits: TextEdit[];
  declared: string;
  keys?: string[];
  append?: boolean;
}
import { addRemoveEntries } from "./package-io.js";
import { dropCalcChain } from "./calc-chain.js";
import { withStylesPart } from "./styles-part.js";
import { translateFormula } from "./refs.js";
import { StyleBook, StyleRefused, TOOLBAR_FORMATS, type StyleChange, type ToolbarFormat } from "./styles.js";
import { bordersAt, checkAlign, checkBorder, checkColor, checkFont, type FormatRequest } from "./format.js";
export type { FormatRequest, BorderRequest } from "./format.js";
import { classify, formulaReasons, constantNames, type UntrustReason } from "./trust.js";
import { cachedValue, cellKey, mergeAt, readWorkbook, sameValue, type CellValue, type CellXml, type SheetXml, type WorkbookXml } from "./workbook.js";

import { RefusedEdit } from "./refused.js";
export { RefusedEdit };

export interface EditResult {
  bytes: Uint8Array;
  /** The edit set to declare to the round-trip harness, one element per part. */
  editSet: DeclaredEdit[];
  /** The (first) cell written; the merge anchor when the user picked a merged cell. */
  cell: { sheet: string; ref: string };
  /** What the step was, for the status line. */
  action: string;
  /** Formula cells whose cached value we rewrote, "Sheet!A1". */
  recalculated: string[];
  /** Formula cells the engine says changed but we left alone (not trusted). */
  skipped: string[];
  fullCalcOnLoad: boolean;
  timings: { engineMs: number; patchMs: number };
  /** Sheet actions only: ZIP entries added / removed (the harness L1 reports these). */
  addedParts?: string[];
  removedParts?: string[];
  /** Sheet actions only: tab order afterwards. */
  sheetOrder?: string[];
}

export type { SheetAction } from "./sheets.js";

/** One cell of an input step. `style` forces s=; `force` forces the written value (fill, replace). */
export interface CellInput {
  ref: string;
  input: string;
  style?: number;
  force?: CellValue;
}

export interface FindOptions {
  matchCase?: boolean;
  /** The whole cell must equal the query. */
  wholeCell?: boolean;
  /** Search formula text too (as "=..."). Off by default: values only. */
  inFormulas?: boolean;
  /** findAll: only this sheet. */
  sheet?: string;
}

function matcher(query: string, opt: FindOptions): RegExp {
  const q = query.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  return new RegExp(opt.wholeCell ? `^${q}$` : q, opt.matchCase ? "" : "i");
}

function searchText(c: CellXml, sst: readonly string[], eff: Map<string, string>, inFormulas: boolean): string | null {
  if (c.f) return inFormulas && eff.has(c.ref) ? "=" + eff.get(c.ref) : null;
  const v = cachedValue(c, sst);
  if (v.type === "text") return v.value;
  if (v.type === "number") return c.v?.text.trim() ?? String(v.value);
  if (v.type === "bool") return v.value ? "TRUE" : "FALSE";
  return null;
}

/**
 * After a step that deletes something (a sheet, rows, columns): does this formula now
 * read a deleted reference, directly (#REF! in its text) or through a defined name
 * whose text now holds #REF!? Excel shows #REF! for such a cell.
 */
function readsDeletedRef(formula: string | undefined, refNames: ReadonlySet<string>): boolean {
  if (!formula) return false;
  const f = formula.replace(/"(?:[^"]|"")*"/g, '""');
  if (/#REF!/i.test(f)) return true;
  for (const m of f.matchAll(/(?<![\w.!$])([A-Za-z_\\][\w.]*)(?![\w.(!])/g)) if (refNames.has(m[1]!.toUpperCase())) return true;
  return false;
}

/** Names whose text holds #REF! once `changed` (new texts) is applied over the workbook's names. */
function namesWithRefError(wb: WorkbookXml, changed: readonly { name: string; text: string }[]): Set<string> {
  const text = new Map(wb.definedNames.map((d) => [d.name.toUpperCase(), d.text]));
  for (const c of changed) text.set(c.name.toUpperCase(), c.text);
  return new Set([...text].filter(([, t]) => /#REF!/i.test(t)).map(([n]) => n));
}

/**
 * The value to cache for a formula cell after a deleting step, or "untrusted".
 * An error the engine produced is never trusted as is: it becomes #REF! when the
 * formula reads a deleted reference, otherwise the cell keeps its cached value.
 */
function afterDelete(got: CellValue, cached: CellValue, formula: string | undefined, refNames: ReadonlySet<string>): CellValue | "untrusted" {
  if (got.type !== "error") return got;
  if (readsDeletedRef(formula, refNames)) return { type: "error", value: "#REF!" };
  if (cached.type === "error" && cached.value === got.value) return got;
  return "untrusted";
}

/** The engine's own errors, never a value a file holds as such. */
const engineOwnError = (v: CellValue) => v.type === "error" && /^#(ERROR!|NAME\?|N\/IMPL!|CIRC!)$/.test(v.value);

/** The input that reproduces a value, forcing text to stay text. */
function inputFor(v: CellValue): { input: string; force?: CellValue } {
  if (v.type === "number") return { input: String(v.value) };
  if (v.type === "bool") return { input: v.value ? "TRUE" : "FALSE" };
  if (v.type === "text") return { input: "'" + v.value, force: v };
  if (v.type === "error") return { input: v.value, force: v };
  return { input: "" };
}

interface State {
  bytes: Uint8Array;
  /** Engine steps from the opened file to this state. */
  ops: EngineOp[];
  untrusted: Map<string, UntrustReason[]>;
}

export type { ToolbarFormat } from "./styles.js";

// Functions Excel stores with the _xlfn. prefix (added after Excel 2007).
const XLFN = new Set(
  ("AGGREGATE BINOM.DIST CEILING.MATH CEILING.PRECISE CHISQ.DIST CONCAT CONFIDENCE.NORM COVARIANCE.P COVARIANCE.S DAYS " +
    "ERF.PRECISE EXPON.DIST F.DIST FILTER FLOOR.MATH FLOOR.PRECISE FORECAST.LINEAR GAMMA.DIST IFNA IFS ISOWEEKNUM LAMBDA LET " +
    "LOGNORM.DIST MAXIFS MINIFS MODE.MULT MODE.SNGL NETWORKDAYS.INTL NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV PERCENTILE.EXC " +
    "PERCENTILE.INC POISSON.DIST QUARTILE.EXC QUARTILE.INC RANDARRAY RANK.AVG RANK.EQ SEQUENCE SORT SORTBY STDEV.P STDEV.S " +
    "SWITCH T.DIST T.INV TEXTJOIN UNIQUE VAR.P VAR.S WEIBULL.DIST WORKDAY.INTL XLOOKUP XMATCH XOR TEXTBEFORE TEXTAFTER TEXTSPLIT " +
    "VSTACK HSTACK TAKE DROP CHOOSECOLS CHOOSEROWS TOCOL TOROW WRAPCOLS WRAPROWS EXPAND").split(" "),
);

/** IronCalc's formula text in file syntax: add _xlfn. where Excel stores it. */
export function toFileFormula(content: string): string {
  const f = content.replace(/^=/, "");
  let out = "";
  let last = 0;
  for (const m of f.matchAll(/"(?:[^"]|"")*"|(?<![\w.])([A-Za-z][\w.]*)(?=\()/g)) {
    if (!m[1]) continue;
    if (XLFN.has(m[1].toUpperCase())) {
      out += f.slice(last, m.index) + "_xlfn." + m[1];
      last = m.index! + m[1].length;
    }
  }
  return out + f.slice(last);
}

const normFormula = (s: string) => s.replace(/^=/, "").replace(/_xl(fn|ws)\./gi, "").replace(/\s+/g, "").toUpperCase();

function localValue(input: string): CellValue {
  if (/^[-+]?(\d+\.?\d*|\.\d+)([eE][-+]?\d+)?$/.test(input.trim())) return { type: "number", value: Number(input) };
  if (/^(TRUE|FALSE)$/i.test(input.trim())) return { type: "bool", value: input.trim().toUpperCase() === "TRUE" };
  return { type: "text", value: input.startsWith("'") ? input.slice(1) : input };
}

function watchList(wb: WorkbookXml, sheets: readonly string[], extra: readonly CellRefIn[]): CellRefIn[] {
  const out: CellRefIn[] = [];
  const seen = new Set<string>();
  const add = (sheet: string, ref: string, formula?: boolean) => {
    const k = cellKey(sheet, ref);
    if (seen.has(k) || !sheets.includes(sheet)) return;
    seen.add(k);
    out.push(formula ? { sheet, ref, formula } : { sheet, ref });
  };
  for (const sh of wb.sheets) for (const c of sh.cells.values()) add(sh.name, c.ref, !!c.f);
  for (const e of extra) add(e.sheet, e.ref);
  return out;
}

const splitKey = (k: string): [string, string] => {
  const i = k.lastIndexOf("!");
  return [k.slice(0, i), k.slice(i + 1)];
};

/** Most cells one style or paste step may touch. */
export const MAX_CELLS_PER_STEP = 20000;

export class XlsxEditSession {
  private states: State[];
  private at = 0;
  private values: Record<string, CellValue> | null;
  private engineSheets: string[] | null;
  /** Why the engine is not used, when it is not. */
  engineProblem: string | null = null;
  /** How long the engine took to open the file (load + full evaluate), ms. */
  readonly engineOpenMs: number;

  private constructor(
    bytes: Uint8Array,
    private engine: Engine | null,
    open: { sheetNames: string[]; values: Record<string, CellValue> } | null,
    problem: string | null,
    untrusted: Map<string, UntrustReason[]>,
    openMs: number,
  ) {
    this.states = [{ bytes, ops: [], untrusted }];
    this.values = open?.values ?? null;
    this.engineSheets = open?.sheetNames ?? null;
    this.engineProblem = problem;
    this.engineOpenMs = openMs;
  }

  static async open(bytes: Uint8Array, engine: Engine | null): Promise<XlsxEditSession> {
    // p-xlsx: a file that cannot open throws; the host says why with openProblem (open-problem.ts), which the
    // demo's viewer page also uses: importing it here would put it in a chunk both bundles load (view-only loads none).
    let wb: WorkbookXml;
    try {
      wb = await readWorkbook(await openPackage(bytes));
    } catch (e) {
      engine?.dispose();
      throw e;
    }
    let open: { sheetNames: string[]; values: Record<string, CellValue> } | null = null;
    let problem: string | null = engine ? null : "no formula engine";
    const t0 = performance.now();
    if (engine) {
      try {
        open = await engine.open(bytes, watchList(wb, wb.sheets.map((s) => s.name), []));
      } catch (e) {
        problem = (e as Error).message;
        engine.dispose();
        engine = null;
      }
    }
    const openMs = performance.now() - t0;
    const report = classify(wb, open?.values ?? null, open?.sheetNames ?? null);
    return new XlsxEditSession(bytes, engine, open, problem, report.untrusted, openMs);
  }

  get bytes(): Uint8Array {
    return this.states[this.at]!.bytes;
  }
  get originalBytes(): Uint8Array {
    return this.states[0]!.bytes;
  }
  get canUndo(): boolean {
    return this.at > 0;
  }
  get canRedo(): boolean {
    return this.at < this.states.length - 1;
  }
  get engineReady(): boolean {
    return !!this.engine && !this.engineProblem;
  }
  /** Formula cells marked "not recalculated", with reasons. */
  get untrusted(): ReadonlyMap<string, readonly UntrustReason[]> {
    return this.states[this.at]!.untrusted;
  }

  private dropEngine(e: unknown): void {
    this.engineProblem = (e as Error).message;
    this.engine?.dispose();
    this.engine = null;
    this.values = null;
  }

  /** Text for the edit box: the formula ("=A1*2") or the value as typed. */
  async contentFor(sheet: string, ref: string): Promise<string> {
    if (this.engine && this.engineSheets?.includes(sheet)) {
      try {
        return await this.engine.content(sheet, ref);
      } catch (e) {
        this.dropEngine(e);
      }
    }
    const wb = await readWorkbook(await openPackage(this.bytes));
    const c = wb.sheets.find((s) => s.name === sheet)?.cells.get(ref);
    if (!c) return "";
    if (c.f?.text) return "=" + c.f.text;
    const v = c.t === "s" ? wb.sst[Number(c.v?.text)] : c.t === "inlineStr" ? c.is?.text : c.v?.text;
    return v ?? "";
  }

  /** Bold / italic of a cell, for toggling. */
  async fontFlags(sheet: string, ref: string): Promise<{ bold: boolean; italic: boolean }> {
    const pkg = await openPackage(this.bytes);
    const wb = await readWorkbook(pkg);
    if (!wb.stylesPart) return { bold: false, italic: false };
    const c = wb.sheets.find((s) => s.name === sheet)?.cells.get(ref);
    return (await StyleBook.open(pkg, wb.stylesPart))?.fontFlags(c?.s ?? 0) ?? { bold: false, italic: false };
  }

  private async engineApply(op: EngineOp, watch: () => CellRefIn[]): Promise<EditOutcome | null> {
    if (!this.engine || !this.engineSheets) return null;
    try {
      return await this.engine.apply(op, watch());
    } catch (e) {
      this.dropEngine(e);
      return null;
    }
  }

  private markAllUntrusted(wb: WorkbookXml, untrusted: Map<string, UntrustReason[]>, remap?: (k: string) => string | null): void {
    for (const sh of wb.sheets)
      for (const c of sh.cells.values()) {
        if (!c.f) continue;
        const k = remap ? remap(cellKey(sh.name, c.ref)) : cellKey(sh.name, c.ref);
        if (k) untrusted.set(k, [...new Set([...(untrusted.get(k) ?? []), "engine-unavailable" as const])]);
      }
  }

  private commit(st: State, bytes: Uint8Array, values: Record<string, CellValue> | null): void {
    this.states = this.states.slice(0, this.at + 1);
    this.states.push({ ...st, bytes });
    this.at++;
    if (values) this.values = values;
  }

  private sheetOf(wb: WorkbookXml, name: string): SheetXml {
    const sheet = wb.sheets.find((s) => s.name === name);
    if (!sheet) throw new RefusedEdit(`"${name}" is not a worksheet`);
    return sheet;
  }

  /** Edit one cell. */
  async edit(sheetName: string, ref: string, input: string): Promise<EditResult> {
    return this.editCells(sheetName, [{ ref, input }], "edit");
  }

  /**
   * Paste a block of text (tab-separated, as Excel and Google Sheets copy it)
   * with its top-left at `topLeft`. One history step.
   */
  async paste(sheetName: string, topLeft: string, tsv: string): Promise<EditResult> {
    const a = parseA1(topLeft);
    if (!a) throw new RefusedEdit(`bad cell reference ${topLeft}`);
    const grid = parseTsv(tsv);
    if (!grid.length) throw new RefusedEdit("The clipboard has no text to paste.");
    const cells: { ref: string; input: string }[] = [];
    for (let r = 0; r < grid.length; r++)
      for (let c = 0; c < grid[r]!.length; c++) {
        if (a.row + r > 1048576 || a.col + c > 16384) throw new RefusedEdit("The paste does not fit on the sheet.");
        cells.push({ ref: toA1({ row: a.row + r, col: a.col + c }), input: grid[r]![c]! });
      }
    if (cells.length > MAX_CELLS_PER_STEP) throw new RefusedEdit(`Paste is limited to ${MAX_CELLS_PER_STEP} cells.`);
    return this.editCells(sheetName, cells, `paste ${grid.length}×${Math.max(...grid.map((r) => r.length))}`);
  }

  private async editCells(sheetName: string, cellsIn: CellInput[], action: string): Promise<EditResult> {
    const pkg = await openPackage(this.bytes);
    const wb = await readWorkbook(pkg);
    const sheet = this.sheetOf(wb, sheetName);
    const seen = new Set<string>();
    const cells: (CellInput & { row: number; col: number })[] = [];
    for (const c of cellsIn) {
      let a = parseA1(c.ref);
      if (!a) throw new RefusedEdit(`bad cell reference ${c.ref}`);
      const merge = mergeAt(sheet, a.row, a.col);
      if (merge && (a.row !== merge.top || a.col !== merge.left)) {
        if (cellsIn.length > 1) continue; // a paste over a merge fills its anchor only
        a = { row: merge.top, col: merge.left };
      }
      const ref = toA1(a);
      if (seen.has(ref)) continue;
      seen.add(ref);
      cells.push({ ...c, ref, row: a.row, col: a.col });
    }
    for (const c of sheet.cells.values()) {
      const r = c.f?.t === "array" && c.f.ref ? parseRange(c.f.ref) : null;
      if (r) for (const x of cells) if (inRange(r, x)) throw new RefusedEdit(`${x.ref} is part of the array formula in ${c.ref}; array formulas cannot be edited here`);
    }
    const deshare = await this.deshareFor(sheet, cells.map((c) => c.ref));

    const state = this.states[this.at]!;
    const untrusted = new Map(state.untrusted);
    const op: EngineOp = { kind: "inputs", sheet: sheetName, cells: cells.map(({ ref, input }) => ({ ref, input })) };
    const t0 = performance.now();
    const outcome = this.engineSheets?.includes(sheetName)
      ? await this.engineApply(op, () => watchList(wb, this.engineSheets!, cells.map((c) => ({ sheet: sheetName, ref: c.ref }))))
      : null;
    const engineMs = performance.now() - t0;
    if (!outcome) this.markAllUntrusted(wb, untrusted);
    const t1 = performance.now();

    const styles = wb.stylesPart ? await StyleBook.open(pkg, wb.stylesPart) : null;
    const names = constantNames(wb);
    const inputs: InputWrite[] = [];
    for (const c of cells) {
      const key = cellKey(sheetName, c.ref);
      const old = sheet.cells.get(c.ref);
      const isFormula = c.input.startsWith("=") && c.input.length > 1;
      const io = outcome?.inputs[key];
      let formula: string | undefined;
      let value: CellValue | undefined;
      untrusted.delete(key);
      if (c.input === "") value = undefined;
      else if (isFormula) {
        formula = io ? toFileFormula(io.content) : c.input.slice(1);
        const reasons = formulaReasons(formula, names);
        if (!outcome) reasons.push("engine-unavailable");
        const got = outcome?.values[key];
        if (got?.type === "error" && /^#(ERROR!|NAME\?|N\/IMPL!|CIRC!)$/.test(got.value)) reasons.push("engine-error");
        if (reasons.length) untrusted.set(key, [...new Set(reasons)]);
        else value = got;
      } else value = outcome?.values[key] ?? localValue(c.input);
      if (c.force) {
        value = c.force;
        formula = undefined;
        untrusted.delete(key);
      }
      let style: number | undefined;
      if (c.style !== undefined) {
        if (c.style !== (old?.s ?? 0)) style = c.style;
        inputs.push({ ref: c.ref, row: c.row, col: c.col, formula, value, style });
        continue;
      }
      const before = io?.styleBefore;
      const after = io?.styleAfter ?? (c.input.startsWith("'") ? { numFmt: "general", quotePrefix: true } : undefined);
      if (!c.force && styles && after && (!before || before.numFmt !== after.numFmt || before.quotePrefix !== after.quotePrefix) && (after.quotePrefix || after.numFmt.toLowerCase() !== "general")) {
        style = styles.xfFor(old?.s ?? 0, { numFmt: after.numFmt, ...(after.quotePrefix ? { quotePrefix: true } : {}) });
      }
      inputs.push({ ref: c.ref, row: c.row, col: c.col, formula, value, style });
    }

    const plans = new Map<string, SheetPlan>();
    const planFor = (name: string): SheetPlan => {
      let p = plans.get(name);
      if (!p) {
        p = { sheet: this.sheetOf(wb, name), writes: [], inputs: [] };
        plans.set(name, p);
      }
      return p;
    };
    const recalculated: string[] = [];
    const skipped: string[] = [];
    const inputKeys = new Set(cells.map((c) => cellKey(sheetName, c.ref)));
    if (outcome && this.values) {
      for (const [k, v] of Object.entries(outcome.values)) {
        if (inputKeys.has(k)) continue;
        const prev = this.values[k];
        if (prev && sameValue(prev, v)) continue;
        const [shName, r] = splitKey(k);
        const c = wb.sheets.find((s) => s.name === shName)?.cells.get(r);
        if (!c?.f) continue;
        // An error of the engine's own is not a value to write (f2 sweep: a sort in POI 51710 got #CIRC!).
        if (engineOwnError(v)) untrusted.set(k, [...new Set([...(untrusted.get(k) ?? []), "engine-error" as const])]);
        if (untrusted.has(k)) {
          skipped.push(k);
          continue;
        }
        planFor(shName).writes.push({ ref: r, value: v });
        recalculated.push(k);
      }
    }
    const own = planFor(sheetName);
    own.inputs = inputs;
    own.deshare = deshare;
    const removedFormulas = new Set(cells.filter((c) => sheet.cells.get(c.ref)?.f && (c.force || !(c.input.startsWith("=") && c.input.length > 1))).map((c) => c.ref));
    const out = await this.write(pkg, wb, plans, styles, removedFormulas, sheet, untrusted.size > 0 || !outcome);
    const patchMs = performance.now() - t1;
    this.commit({ ...state, ops: [...state.ops, op], untrusted }, out.bytes, outcome?.values ?? null);
    return { bytes: out.bytes, editSet: out.editSet, cell: { sheet: sheetName, ref: cells[0]?.ref ?? "" }, action, recalculated, skipped, fullCalcOnLoad: out.fullCalc, timings: { engineMs, patchMs }, removedParts: out.removed };
  }

  /** Followers to rewrite as plain formulas when the master of their shared formula is edited. */
  private async deshareFor(sheet: SheetXml, refs: string[]): Promise<Map<string, string> | undefined> {
    let out: Map<string, string> | undefined;
    for (const ref of refs) {
      const old = sheet.cells.get(ref);
      if (!(old?.f?.t === "shared" && old.f.ref && old.f.si !== undefined)) continue;
      const followers = [...sheet.cells.values()].filter((c) => c !== old && c.f?.t === "shared" && c.f.si === old.f!.si && !c.f.text && !refs.includes(c.ref));
      if (!followers.length) continue;
      if (!this.engine) throw new RefusedEdit(`${ref} is the master of a shared formula; editing it needs the formula engine`);
      try {
        const own = await this.engine.content(sheet.name, ref);
        if (/_xl(fn|ws)\./i.test(old.f.text) || normFormula(own) !== normFormula(old.f.text)) throw new RefusedEdit(`${ref} is the master of a shared formula the engine does not read back exactly`);
        out ??= new Map();
        for (const c of followers) out.set(c.ref, toFileFormula(await this.engine.content(sheet.name, c.ref)));
      } catch (e) {
        if (e instanceof RefusedEdit) throw e;
        this.dropEngine(e);
        throw new RefusedEdit(`could not read the shared formula: ${(e as Error).message}`);
      }
    }
    return out;
  }

  /** Apply sheet plans, extra part edits, shared strings, styles, calcChain and fullCalcOnLoad, then save. */
  private async write(
    pkg: OpcPackage,
    wb: WorkbookXml,
    plans: Map<string, SheetPlan>,
    styles: StyleBook | null,
    removedFormulas: Set<string>,
    sheet: SheetXml,
    fullCalc: boolean,
    extra?: Map<string, PartEdits>,
  ): Promise<{ bytes: Uint8Array; editSet: DeclaredEdit[]; fullCalc: boolean; removed: string[] }> {
    const intents = new Intents();
    const originals = new Map<string, string>();
    const removed: string[] = [];
    const edit = async (part: string, edits: TextEdit[]) => {
      if (!originals.has(part)) originals.set(part, await pkg.readText(part));
      await pkg.editPart(part, edits);
    };
    const sst = new SharedStrings(wb.sstPart ? wb.sst : null);
    for (const plan of plans.values()) {
      const { edits, keys } = sheetEdits(plan, sst);
      if (!edits.length) continue;
      await edit(plan.sheet.part, edits);
      intents.keys(plan.sheet.part, keys);
    }
    for (const [part, p] of extra ?? []) {
      if (!p.edits.length) continue;
      await edit(part, p.edits);
      // Keys come with the plan (review 3, finding 10); none means nothing inside may change.
      intents.keys(part, p.keys ?? []);
      // Only insertions: declare append-only when they all land at the end (declare() checks the prefix).
      if (p.append ?? p.edits.every((e) => e.start === e.end)) intents.append(part);
    }
    if (wb.sstPart) {
      const s = await sharedStringEdits(pkg, wb.sstPart, sst);
      if (s) {
        await edit(wb.sstPart, s.edits);
        intents.append(wb.sstPart);
      }
    }
    const st = styles?.edits();
    if (st && wb.stylesPart) {
      await edit(wb.stylesPart, st.edits);
      intents.keys(wb.stylesPart, st.keys);
      if (st.append) intents.append(wb.stylesPart);
    }
    if (removedFormulas.size && wb.calcChainPart) {
      let cc;
      try {
        cc = await calcChainEdits(pkg, wb.calcChainPart, sheet.sheetId, removedFormulas);
      } catch (e) {
        if ((e as Error).message !== "calcChain would become empty") throw e;
        // The last formula of the workbook goes: so does the chain (calc-chain.ts).
        const d = await dropCalcChain(pkg, wb);
        for (const [part, p] of d.parts) {
          await edit(part, p.edits);
          intents.keys(part, p.keys);
        }
        removed.push(...d.remove);
      }
      if (cc) {
        await edit(wb.calcChainPart, cc.edits);
        intents.keys(wb.calcChainPart, cc.keys);
      }
    }
    if (fullCalc) {
      // workbook.xml may already carry moved defined names: index its current text.
      const wbNow = originals.has(wb.workbookPart) ? await readWorkbook(pkg) : wb;
      const fc = fullCalcEdit(wbNow);
      if (fc) {
        await edit(wb.workbookPart, [fc.edit]);
        intents.key(wb.workbookPart, "calcPr");
      }
    }
    const order = pkg.entries.map((e) => e.name);
    const editSet: DeclaredEdit[] = [];
    for (const part of pkg.editedParts) editSet.push(declare(part, originals.get(part)!, await pkg.readText(part), intents.for(part)));
    editSet.sort((a, b) => order.indexOf(a.part) - order.indexOf(b.part));
    return { bytes: await addRemoveEntries(await pkg.save(), [], removed), editSet, fullCalc, removed };
  }

  /** Font, fill, alignment of a cell (its style), for the toolbar. */
  async cellFormat(sheet: string, ref: string): Promise<ReturnType<StyleBook["formatInfo"]> | null> {
    const pkg = await openPackage(this.bytes);
    const wb = await readWorkbook(pkg);
    if (!wb.stylesPart) return null;
    const c = wb.sheets.find((s) => s.name === sheet)?.cells.get(ref);
    return (await StyleBook.open(pkg, wb.stylesPart))?.formatInfo(c?.s ?? 0) ?? null;
  }

  /**
   * Copy the formats of `from` onto `to` (format painter): the source block's cell
   * styles are tiled over the target, as Excel does. Values stay. One history step.
   */
  async copyFormat(sheetName: string, from: Range, to: Range): Promise<EditResult> {
    const pkg = await openPackage(this.bytes);
    const wb = await readWorkbook(pkg);
    const sheet = this.sheetOf(wb, sheetName);
    const h = from.bottom - from.top + 1, w = from.right - from.left + 1;
    // A one-cell target takes the whole source block, as in Excel.
    const t = to.top === to.bottom && to.left === to.right ? { top: to.top, left: to.left, bottom: Math.min(1048576, to.top + h - 1), right: Math.min(16384, to.left + w - 1) } : to;
    if ((t.bottom - t.top + 1) * (t.right - t.left + 1) > MAX_CELLS_PER_STEP) throw new RefusedEdit(`Formatting is limited to ${MAX_CELLS_PER_STEP} cells at a time.`);
    const inputs: InputWrite[] = [];
    for (let r = t.top; r <= t.bottom; r++)
      for (let c = t.left; c <= t.right; c++) {
        const srcRef = toA1({ row: from.top + ((r - t.top) % h), col: from.left + ((c - t.left) % w) });
        const style = sheet.cells.get(srcRef)?.s ?? 0;
        const ref = toA1({ row: r, col: c });
        if (style === (sheet.cells.get(ref)?.s ?? 0)) continue;
        inputs.push({ ref, row: r, col: c, style, styleOnly: true });
      }
    if (!inputs.length) throw new RefusedEdit("Nothing to change: the cells already have that format.");
    const t1 = performance.now();
    const state = this.states[this.at]!;
    const out = await this.write(pkg, wb, new Map([[sheetName, { sheet, writes: [], inputs }]]), null, new Set(), sheet, false);
    this.commit({ ...state }, out.bytes, null);
    return { bytes: out.bytes, editSet: out.editSet, cell: { sheet: sheetName, ref: toA1({ row: t.top, col: t.left }) }, action: "copy format", recalculated: [], skipped: [], fullCalcOnLoad: false, timings: { engineMs: 0, patchMs: performance.now() - t1 } };
  }

  /** Bold, italic, a number format, font, fill, borders or alignment on every cell of `range` (one sheet). */
  async setStyle(sheetName: string, range: Range, change: FormatRequest): Promise<EditResult> {
    let pkg = await openPackage(this.bytes);
    let wb = await readWorkbook(pkg);
    this.sheetOf(wb, sheetName);
    // No styles part (POI 56278, 59021): the step starts from one Excel's defaults (styles-part.ts).
    const added = wb.stylesPart ? null : await withStylesPart(this.bytes, wb);
    if (added) {
      pkg = await openPackage(added.bytes);
      wb = await readWorkbook(pkg);
    }
    const sheet = this.sheetOf(wb, sheetName);
    if (!wb.stylesPart) throw new RefusedEdit("This workbook has no styles part; formatting is not supported.");
    const n = (range.bottom - range.top + 1) * (range.right - range.left + 1);
    if (n > MAX_CELLS_PER_STEP) throw new RefusedEdit(`Formatting is limited to ${MAX_CELLS_PER_STEP} cells at a time.`);
    const t1 = performance.now();
    const styles = await StyleBook.open(pkg, wb.stylesPart);
    if (!styles) throw new RefusedEdit("This workbook's styles part has no cell formats (cellXfs), or wraps them in mc:AlternateContent; formatting is not supported.");
    const sc: StyleChange = {};
    if (change.bold !== undefined) sc.bold = change.bold;
    if (change.italic !== undefined) sc.italic = change.italic;
    if (change.format !== undefined) sc.numFmt = TOOLBAR_FORMATS[change.format];
    if (change.font) sc.font = checkFont(change.font);
    if (change.fill !== undefined) sc.fill = change.fill === null ? null : checkColor(change.fill);
    if (change.align) sc.align = checkAlign(change.align);
    if (change.border) checkBorder(change.border);
    const inputs: InputWrite[] = [];
    for (let r = range.top; r <= range.bottom; r++)
      for (let c = range.left; c <= range.right; c++) {
        const ref = toA1({ row: r, col: c });
        const cell = sheet.cells.get(ref);
        let style: number;
        try {
          const bc = change.border ? bordersAt(change.border, range, r, c) : null;
          style = styles.xfFor(cell?.s ?? 0, bc && Object.keys(bc).length ? { ...sc, border: bc } : sc);
        } catch (e) {
          throw e instanceof StyleRefused ? new RefusedEdit(e.message) : e;
        }
        if (style === (cell?.s ?? 0)) continue;
        inputs.push({ ref, row: r, col: c, style, styleOnly: true });
      }
    if (!inputs.length) throw new RefusedEdit("Nothing to change: the cells already have that style.");
    const state = this.states[this.at]!;
    const plans = new Map<string, SheetPlan>([[sheetName, { sheet, writes: [], inputs }]]);
    const out = await this.write(pkg, wb, plans, styles, new Set(), sheet, false);
    if (added) out.editSet = [...added.editSet, ...out.editSet.filter((e) => e.part !== added.part)];
    this.commit({ ...state }, out.bytes, null);
    const what = change.format ? `format ${change.format}` : change.bold !== undefined ? (change.bold ? "bold" : "not bold") : change.italic !== undefined ? (change.italic ? "italic" : "not italic") : change.font ? "font" : change.fill !== undefined ? "fill" : change.border ? `borders ${change.border.preset}` : "alignment";
    return { bytes: out.bytes, editSet: out.editSet, cell: { sheet: sheetName, ref: toA1({ row: range.top, col: range.left }) }, action: what, recalculated: [], skipped: [], fullCalcOnLoad: false, timings: { engineMs: 0, patchMs: performance.now() - t1 }, addedParts: added ? [added.part] : undefined };
  }

  /** Insert or delete rows or columns. Refuses (RefusedEdit) anything it cannot move safely. */
  async structural(op: StructOp): Promise<EditResult> {
    const pkg = await openPackage(this.bytes);
    const wb = await readWorkbook(pkg);
    const sheet = this.sheetOf(wb, op.sheet);
    if (op.count < 1 || op.at < 1) throw new RefusedEdit("Nothing to insert or delete.");
    const state = this.states[this.at]!;
    let plan;
    try {
      plan = await planStructural(pkg, wb, op);
    } catch (e) {
      if (e instanceof CannotMove) throw new RefusedEdit(e.message);
      // A relationship to a part the file does not have (review 5, finding 15): refuse with the reason.
      const missing = /^no part (.*)$/.exec((e as Error).message);
      if (missing) throw new RefusedEdit(`This workbook refers to ${missing[1]}, which is not in the file; rows and columns cannot be inserted or deleted here.`);
      throw e;
    }
    const moved = plan.moved;
    const deleted = plan.deleted;
    // "Not recalculated" marks follow their cells.
    const remap = (k: string): string | null => {
      const [s, r] = splitKey(k);
      if (s !== op.sheet) return k;
      if (deleted.has(r)) return null;
      return `${s}!${moved.get(r) ?? r}`;
    };
    const untrusted = new Map<string, UntrustReason[]>();
    for (const [k, v] of state.untrusted) {
      const nk = remap(k);
      if (nk) untrusted.set(nk, v);
    }
    const eop: EngineOp = { kind: "struct", op, formulas: plan.formulas, names: plan.names };
    const cellsAfter = plan.cellsAfter;
    const watch = () => [...cellsAfter].flatMap(([s, refs]) => (this.engineSheets?.includes(s) ? refs.map((ref) => ({ sheet: s, ref })) : []));
    const t0 = performance.now();
    const outcome = await this.engineApply(eop, watch);
    const engineMs = performance.now() - t0;
    if (!outcome) this.markAllUntrusted(wb, untrusted, remap);
    const t1 = performance.now();
    const recalculated: string[] = [];
    const skipped: string[] = [];
    const newFormula = new Map(plan.formulas.map((f) => [`${f.sheet}!${f.ref}`, f.text]));
    const refNames = namesWithRefError(wb, plan.names);
    const values: ValueSource | undefined = outcome
      ? (sh, ref, cell) => {
          const k = `${sh}!${ref}`;
          let got = outcome.values[k];
          if (!got) return undefined;
          const cached = cachedValue(cell, wb.sst);
          if (op.delete) {
            const v = afterDelete(got, cached, newFormula.get(k), refNames);
            if (v === "untrusted") {
              untrusted.set(k, ["engine-error"]);
              skipped.push(k);
              return undefined;
            }
            got = v;
          }
          if (sameValue(cached, got)) return undefined;
          // An error of the engine's own (a function it lacks, a formula it cannot read) is not a
          // value to write (a20 sweep: IronCalc's DVAR tests got #N/IMPL! over a cached #REF!).
          if (engineOwnError(got)) {
            untrusted.set(k, ["engine-error"]);
            skipped.push(k);
            return undefined;
          }
          if (untrusted.has(k)) {
            skipped.push(k);
            return undefined;
          }
          recalculated.push(k);
          const tv = typeAndText(got, true, () => null);
          return { t: tv.t, v: tv.v };
        }
      : undefined;
    const full = await planStructural(pkg, wb, op, values);
    const out = await this.write(pkg, wb, new Map(), null, new Set(), sheet, untrusted.size > 0 || !outcome, full.parts);
    const bytes = await addRemoveEntries(out.bytes, [], full.remove);
    this.commit({ ...state, ops: [...state.ops, eop], untrusted }, bytes, outcome?.values ?? null);
    const what = `${op.delete ? "delete" : "insert"} ${op.count} ${op.axis === "row" ? "row" : "column"}${op.count > 1 ? "s" : ""}`;
    const first = op.axis === "row" ? toA1({ row: op.at, col: 1 }) : toA1({ row: 1, col: op.at });
    return { bytes, editSet: out.editSet, cell: { sheet: op.sheet, ref: first }, action: what, recalculated, skipped, fullCalcOnLoad: out.fullCalc, timings: { engineMs, patchMs: performance.now() - t1 }, removedParts: full.remove };
  }

  /** Add, rename, delete or move a sheet. */
  async sheetAction(action: SheetAction): Promise<EditResult> {
    const pkg = await openPackage(this.bytes);
    const wb = await readWorkbook(pkg);
    const state = this.states[this.at]!;
    let plan;
    try {
      plan = await planSheetOp(pkg, wb, action);
    } catch (e) {
      if (e instanceof CannotMove) throw new RefusedEdit(e.message);
      const missing = /^no part (.*)$/.exec((e as Error).message);
      if (missing) throw new RefusedEdit(`This workbook refers to ${missing[1]}, which is not in the file; this sheet action is not supported here.`);
      throw e;
    }
    const oldName = action.kind === "add" ? null : action.sheet;
    const newNameOf = (n: string): string | null => (oldName && n.toUpperCase() === oldName.toUpperCase() ? (action.kind === "rename" ? action.to : action.kind === "delete" ? null : n) : n);
    const untrusted = new Map<string, UntrustReason[]>();
    for (const [k, v] of state.untrusted) {
      const [s, r] = splitKey(k);
      const ns = newNameOf(s);
      if (ns !== null) untrusted.set(`${ns}!${r}`, v);
    }
    const worksheetsAfter = wb.sheets.map((s) => newNameOf(s.name)).filter((n): n is string => n !== null);
    if (action.kind === "add") worksheetsAfter.push(plan.target);
    const order = plan.order.filter((n) => worksheetsAfter.includes(n));
    const eop: EngineOp = { kind: "sheet", action, order, added: action.kind === "add" ? plan.target : undefined, formulas: plan.formulas.map((f) => ({ ...f, sheet: newNameOf(f.sheet) ?? f.sheet })), names: plan.names };
    const watch = () => wb.sheets.flatMap((s) => {
      const ns = newNameOf(s.name);
      return ns === null ? [] : [...s.cells.keys()].map((ref) => ({ sheet: ns, ref }));
    });
    const t0 = performance.now();
    const outcome = await this.engineApply(eop, watch);
    const engineMs = performance.now() - t0;
    if (outcome) this.engineSheets = worksheetsAfter;
    else this.markAllUntrusted(wb, untrusted, (k) => {
      const [s, r] = splitKey(k);
      const ns = newNameOf(s);
      return ns === null ? null : `${ns}!${r}`;
    });
    const t1 = performance.now();
    const recalculated: string[] = [];
    const skipped: string[] = [];
    const newFormula = new Map(eop.formulas.map((f) => [`${f.sheet}!${f.ref}`, f.text]));
    const refNames = namesWithRefError(wb, plan.names);
    const values: ValueSource | undefined = outcome
      ? (sh, ref, cell) => {
          const ns = newNameOf(sh);
          if (ns === null) return undefined;
          const k = `${ns}!${ref}`;
          let got = outcome.values[k];
          if (!got) return undefined;
          const cached = cachedValue(cell, wb.sst);
          if (action.kind === "delete") {
            const v = afterDelete(got, cached, newFormula.get(k), refNames);
            if (v === "untrusted") {
              untrusted.set(k, ["engine-error"]);
              skipped.push(k);
              return undefined;
            }
            got = v;
          }
          if (sameValue(cached, got)) return undefined;
          // An error of the engine's own (a function it lacks, a formula it cannot read) is not a
          // value to write (a20 sweep: IronCalc's DVAR tests got #N/IMPL! over a cached #REF!).
          if (engineOwnError(got)) {
            untrusted.set(k, ["engine-error"]);
            skipped.push(k);
            return undefined;
          }
          if (untrusted.has(k)) {
            skipped.push(k);
            return undefined;
          }
          recalculated.push(k);
          const tv = typeAndText(got, true, () => null);
          return { t: tv.t, v: tv.v };
        }
      : undefined;
    const full = await planSheetOp(pkg, wb, action, values);
    const out = await this.write(pkg, wb, new Map(), null, new Set(), wb.sheets[0]!, untrusted.size > 0 || !outcome, full.parts);
    const bytes = await addRemoveEntries(out.bytes, full.add, full.remove);
    this.commit({ ...state, ops: [...state.ops, eop], untrusted }, bytes, outcome?.values ?? null);
    const what = action.kind === "rename" ? `rename "${action.sheet}" to "${action.to}"` : action.kind === "move" ? `move "${action.sheet}" to position ${action.to + 1}` : action.kind === "add" ? `add sheet "${full.target}"` : `delete sheet "${action.sheet}"`;
    return {
      bytes, editSet: out.editSet, cell: { sheet: full.target, ref: "A1" }, action: what, recalculated, skipped, fullCalcOnLoad: out.fullCalc,
      timings: { engineMs, patchMs: performance.now() - t1 }, addedParts: full.add.map((a) => a.name), removedParts: full.remove, sheetOrder: full.order,
    };
  }

  /** Worksheet and chartsheet names in tab order. */
  async sheetNames(): Promise<string[]> {
    return (await readWorkbook(await openPackage(this.bytes))).allSheetNames;
  }

  /**
   * Fill down (copy the top row of `range` into the rows below) or right (the left
   * column into the columns to its right). A one-row (one-column) range copies the
   * row above (column to the left), as Excel does. Formulas move their relative
   * references; values and the cell style are copied. One history step.
   */
  async fill(sheetName: string, range: Range, dir: "down" | "right"): Promise<EditResult> {
    const wb = await readWorkbook(await openPackage(this.bytes));
    const sheet = this.sheetOf(wb, sheetName);
    let r = { ...range };
    if (dir === "down" && r.top === r.bottom) {
      if (r.top === 1) throw new RefusedEdit("There is no row above to fill down from.");
      r = { ...r, top: r.top - 1 };
    }
    if (dir === "right" && r.left === r.right) {
      if (r.left === 1) throw new RefusedEdit("There is no column to the left to fill from.");
      r = { ...r, left: r.left - 1 };
    }
    const n = (r.bottom - r.top + 1) * (r.right - r.left + 1);
    if (n > MAX_CELLS_PER_STEP) throw new RefusedEdit(`Fill is limited to ${MAX_CELLS_PER_STEP} cells.`);
    const eff = effectiveFormulas(sheet);
    const cells: CellInput[] = [];
    const srcs = dir === "down" ? Array.from({ length: r.right - r.left + 1 }, (_, i) => ({ row: r.top, col: r.left + i })) : Array.from({ length: r.bottom - r.top + 1 }, (_, i) => ({ row: r.top + i, col: r.left }));
    for (const s of srcs) {
      const src = sheet.cells.get(toA1(s));
      const text = src?.f ? eff.get(src.ref) : undefined;
      const value = src && !src.f ? cachedValue(src, wb.sst) : null;
      const targets = dir === "down" ? Array.from({ length: r.bottom - r.top }, (_, i) => ({ row: r.top + 1 + i, col: s.col })) : Array.from({ length: r.right - r.left }, (_, i) => ({ row: s.row, col: r.left + 1 + i }));
      for (const t of targets) {
        const ref = toA1(t);
        const style = src?.s ?? 0;
        if (text !== undefined) cells.push({ ref, input: "=" + translateFormula(text, t.row - s.row, t.col - s.col), style });
        else if (!value || value.type === "empty") cells.push({ ref, input: "", style });
        else cells.push({ ref, ...inputFor(value), style });
      }
    }
    if (!cells.length) throw new RefusedEdit("Select more than one row (fill down) or column (fill right).");
    return this.editCells(sheetName, cells, `fill ${dir}`);
  }

  /** Cells whose value (or formula, if asked) contains `query`, in sheet order then row order. */
  async findAll(query: string, opt: FindOptions = {}): Promise<{ sheet: string; ref: string; text: string }[]> {
    if (!query) return [];
    const wb = await readWorkbook(await openPackage(this.bytes));
    const out: { sheet: string; ref: string; text: string }[] = [];
    const m = matcher(query, opt);
    for (const sh of wb.sheets) {
      if (opt.sheet && sh.name !== opt.sheet) continue;
      const eff = effectiveFormulas(sh);
      const cells = [...sh.cells.values()].sort((a, b) => a.row - b.row || a.col - b.col);
      for (const c of cells) {
        const text = searchText(c, wb.sst, eff, !!opt.inFormulas);
        if (text !== null && m.test(text)) out.push({ sheet: sh.name, ref: c.ref, text });
      }
    }
    return out;
  }

  /** Replace every match on one sheet. One history step. */
  async replaceAll(sheetName: string, query: string, replacement: string, opt: FindOptions = {}): Promise<EditResult & { replaced: number }> {
    if (!query) throw new RefusedEdit("Type something to find.");
    const wb = await readWorkbook(await openPackage(this.bytes));
    const sheet = this.sheetOf(wb, sheetName);
    const eff = effectiveFormulas(sheet);
    const m = matcher(query, opt);
    const cells: CellInput[] = [];
    for (const c of sheet.cells.values()) {
      const text = searchText(c, wb.sst, eff, !!opt.inFormulas);
      if (text === null || !m.test(text)) continue;
      const next = opt.wholeCell ? replacement : text.replace(new RegExp(m.source, m.flags.includes("g") ? m.flags : m.flags + "g"), () => replacement);
      if (next === text) continue;
      if (c.f) cells.push({ ref: c.ref, input: next });
      else {
        const old = cachedValue(c, wb.sst);
        // A text cell stays text even when the new text looks like a number.
        cells.push(old.type === "text" ? { ref: c.ref, ...inputFor({ type: "text", value: next }) } : { ref: c.ref, input: next });
      }
    }
    if (!cells.length) throw new RefusedEdit(`No cell on "${sheetName}" contains "${query}"${opt.inFormulas ? "" : " (formulas were not searched)"}.`);
    const res = await this.editCells(sheetName, cells, `replace ${cells.length}`);
    return { ...res, replaced: cells.length };
  }

  /**
   * One step that edits only the sheet part's layout (columns, rows, merges, panes, filters,
   * validation): no values change, so the engine is not asked. `hidesRows`: the step hides or
   * shows rows, which SUBTOTAL and AGGREGATE read; those formulas are marked not recalculated
   * and Excel recalculates them on open.
   */
  private async layoutStep(sheetName: string, action: string, ref: string, plan: (sheet: SheetXml, wb: WorkbookXml, pkg: OpcPackage) => SheetEdit | Promise<SheetEdit>, hidesRows = false): Promise<EditResult> {
    const pkg = await openPackage(this.bytes);
    const wb = await readWorkbook(pkg);
    const sheet = this.sheetOf(wb, sheetName);
    const t1 = performance.now();
    const e = await plan(sheet, wb, pkg);
    if (!e.edits.length) throw new RefusedEdit("Nothing to change.");
    const state = this.states[this.at]!;
    const untrusted = new Map(state.untrusted);
    if (hidesRows)
      for (const sh of wb.sheets) {
        if (![...sh.cells.values()].some((c) => c.f)) continue;
        const eff = effectiveFormulas(sh);
        for (const c of sh.cells.values()) {
          const f = c.f ? eff.get(c.ref) ?? c.f.text : "";
          if (/\b(SUBTOTAL|AGGREGATE)\s*\(/i.test(f)) untrusted.set(cellKey(sh.name, c.ref), [...new Set([...(untrusted.get(cellKey(sh.name, c.ref)) ?? []), "hidden-rows" as const])]);
        }
      }
    const fullCalc = untrusted.size > state.untrusted.size;
    const out = await this.write(pkg, wb, new Map(), null, new Set(), sheet, fullCalc, new Map([[sheet.part, { edits: e.edits, declared: "", keys: e.keys, append: false }]]));
    this.commit({ ...state, untrusted }, out.bytes, null);
    return { bytes: out.bytes, editSet: out.editSet, cell: { sheet: sheetName, ref }, action, recalculated: [], skipped: [], fullCalcOnLoad: out.fullCalc, timings: { engineMs: 0, patchMs: performance.now() - t1 } };
  }

  /** Width of columns lo..hi in Excel's character units (0 < width <= 255). */
  async setColumnWidth(sheetName: string, lo: number, hi: number, width: number): Promise<EditResult> {
    if (!(Number.isFinite(width) && width > 0 && width <= 255)) throw new RefusedEdit("A column width is more than 0 and at most 255.");
    const w = String(Math.round(width * 256) / 256);
    return this.layoutStep(sheetName, `column width ${w}`, toA1({ row: 1, col: lo }), (sh) => setColumns(sh, lo, hi, { width: w, customWidth: "1" }, () => ({})));
  }

  /** Fit columns lo..hi to their longest value. */
  async autoFitColumns(sheetName: string, lo: number, hi: number): Promise<EditResult> {
    return this.layoutStep(sheetName, "auto-fit columns", toA1({ row: 1, col: lo }), async (sh, wb, pkg) => {
      const styles = wb.stylesPart ? await StyleBook.open(pkg, wb.stylesPart) : null;
      const widths = new Map<number, number>();
      for (const c of sh.cells.values()) {
        if (c.col < lo || c.col > hi || mergeAt(sh, c.row, c.col)) continue;
        const v = cachedValue(c, wb.sst);
        const text = v.type === "number" ? c.v?.text.trim() ?? "" : v.type === "empty" ? "" : String(v.value);
        if (!text) continue;
        const size = styles?.formatInfo(c.s).font.size ?? 11;
        // shortcut: width from character count and font size (Excel measures glyphs); upgrade with canvas text metrics in the UI.
        const w = Math.min(255, Math.ceil((Math.max(...text.split("\n").map((l) => l.length)) * size) / 11 + 1.71));
        widths.set(c.col, Math.max(widths.get(c.col) ?? 0, w));
      }
      if (!widths.size) throw new RefusedEdit("The selected columns have no values to fit.");
      let out: SheetEdit = { edits: [], keys: [] };
      // One planner call per run of equal widths keeps the plan on the original text.
      const runs: [number, number, number][] = [];
      for (let col = lo; col <= hi; col++) {
        const w = widths.get(col);
        if (w === undefined) continue;
        const last = runs[runs.length - 1];
        if (last && last[1] === col - 1 && last[2] === w) last[1] = col;
        else runs.push([col, col, w]);
      }
      if (runs.length === 1) out = setColumns(sh, runs[0]![0], runs[0]![1], { width: String(runs[0]![2]), customWidth: "1", bestFit: "1" }, () => ({}));
      else out = setColumnsMany(sh, runs.map(([a, b, w]) => ({ lo: a, hi: b, set: { width: String(w), customWidth: "1", bestFit: "1" } })));
      return out;
    });
  }

  async setColumnsHidden(sheetName: string, lo: number, hi: number, hidden: boolean): Promise<EditResult> {
    return this.layoutStep(sheetName, `${hidden ? "hide" : "unhide"} columns`, toA1({ row: 1, col: lo }), (sh) => setColumns(sh, lo, hi, { hidden: hidden ? "1" : null }, (): Record<string, string> => (hidden ? { width: String(defaultColWidth(sh)) } : {})));
  }

  /** Height of rows lo..hi in points (0 < height <= 409). */
  async setRowHeight(sheetName: string, lo: number, hi: number, height: number): Promise<EditResult> {
    if (!(Number.isFinite(height) && height > 0 && height <= 409)) throw new RefusedEdit("A row height is more than 0 and at most 409 points.");
    const h = String(Math.round(height * 4) / 4);
    return this.layoutStep(sheetName, `row height ${h}`, toA1({ row: lo, col: 1 }), (sh) => setRows(sh, lo, hi, { ht: h, customHeight: "1" }));
  }

  /** Let rows lo..hi fit their content again (Excel and LibreOffice size a row with no custom height). */
  async autoFitRows(sheetName: string, lo: number, hi: number): Promise<EditResult> {
    return this.layoutStep(sheetName, "auto-fit rows", toA1({ row: lo, col: 1 }), (sh) => setRows(sh, lo, hi, { ht: null, customHeight: null }));
  }

  async setRowsHidden(sheetName: string, lo: number, hi: number, hidden: boolean): Promise<EditResult> {
    return this.layoutStep(sheetName, `${hidden ? "hide" : "unhide"} rows`, toA1({ row: lo, col: 1 }), (sh) => setRows(sh, lo, hi, { hidden: hidden ? "1" : null }), true);
  }

  /** Merge a block of cells. Refused when another cell than the top-left holds a value. */
  async merge(sheetName: string, range: Range): Promise<EditResult> {
    return this.layoutStep(sheetName, `merge ${rangeToA1(range)}`, toA1({ row: range.top, col: range.left }), async (sh, _wb, pkg) => {
      if (range.top === range.bottom && range.left === range.right) throw new RefusedEdit("Select more than one cell to merge.");
      if ((range.bottom - range.top + 1) * (range.right - range.left + 1) > 1e7) throw new RefusedEdit("That block is too large to merge.");
      const old = sh.merges.find((m) => overlaps(m, range));
      if (old) throw new RefusedEdit(`The block overlaps the merged cells ${rangeToA1(old)}; unmerge them first.`);
      for (const c of sh.cells.values()) {
        if (c.f?.t === "array" && c.f.ref && overlaps(parseRange(c.f.ref)!, range)) throw new RefusedEdit(`The block overlaps the array formula in ${c.f.ref}.`);
        if (!inRange(range, c) || (c.row === range.top && c.col === range.left)) continue;
        if (c.f || c.v || c.is) throw new RefusedEdit(`Merging keeps only the top-left value, and ${c.ref} has one. Clear the other cells first.`);
      }
      for (const t of await tablesOf(pkg, sh)) if (overlaps(t.range, range)) throw new RefusedEdit(`Cells in the table ${t.name} cannot be merged.`);
      return mergeEdit(sh, range);
    });
  }

  /** Unmerge every merged block that overlaps `range`. */
  async unmerge(sheetName: string, range: Range): Promise<EditResult> {
    return this.layoutStep(sheetName, `unmerge ${rangeToA1(range)}`, toA1({ row: range.top, col: range.left }), (sh) => {
      const els = mergeElementsIn(sh, range);
      if (!els.length) throw new RefusedEdit("No merged cells in the selection.");
      return unmergeEdit(sh, els);
    });
  }

  /** Freeze the top `rows` rows and the left `cols` columns; 0, 0 unfreezes. */
  async freeze(sheetName: string, rows: number, cols: number): Promise<EditResult> {
    if (!Number.isInteger(rows) || !Number.isInteger(cols)) throw new RefusedEdit("Freeze whole rows and columns.");
    const what = rows || cols ? `freeze ${rows} row(s), ${cols} column(s)` : "unfreeze panes";
    return this.layoutStep(sheetName, what, toA1({ row: rows + 1, col: cols + 1 }), (sh) => {
      const cur = frozenOf(sh);
      if (cur.rows === rows && cur.cols === cols) throw new RefusedEdit(rows || cols ? "The panes are already frozen there." : "The panes are not frozen.");
      return freezeEdit(sh, rows, cols);
    });
  }

  async frozen(sheetName: string): Promise<{ rows: number; cols: number }> {
    return frozenOf(this.sheetOf(await readWorkbook(await openPackage(this.bytes)), sheetName));
  }

  /** Sort the rows of a block (one cell: its current region) by one column. One history step. */
  async sort(sheetName: string, range: Range, opt: SortOptions): Promise<EditResult & { range: Range }> {
    const wb = await readWorkbook(await openPackage(this.bytes));
    const sheet = this.sheetOf(wb, sheetName);
    const block = range.top === range.bottom && range.left === range.right ? currentRegion(sheet, { row: range.top, col: range.left }) : range;
    const mine = new Set([...this.untrusted.keys()].filter((k) => splitKey(k)[0] === sheetName).map((k) => splitKey(k)[1]));
    const plan = planSort(wb, sheet, block, opt, mine);
    const res = await this.editCells(sheetName, plan.inputs, `sort ${rangeToA1(block)} by ${colName(opt.col)}${opt.descending ? " (Z-A)" : ""}`);
    return { ...res, range: block };
  }

  /** Turn the auto filter on over `range` (one cell: its current region), or off (null). */
  async autoFilter(sheetName: string, range: Range | null): Promise<EditResult> {
    if (!range) return this.layoutStep(sheetName, "filter off", "A1", (sh) => autoFilterOff(sh), true);
    return this.layoutStep(sheetName, "filter on", toA1({ row: range.top, col: range.left }), (sh) => {
      const r = range.top === range.bottom && range.left === range.right ? currentRegion(sh, { row: range.top, col: range.left }) : range;
      return autoFilterOn(sh, r);
    });
  }

  /** Show only the rows whose value in column `col` is one of `values` ("" = blank); null clears that column. */
  async filterColumn(sheetName: string, col: number, values: readonly string[] | null): Promise<EditResult> {
    return this.layoutStep(sheetName, values ? `filter ${colName(col)}` : `clear filter ${colName(col)}`, toA1({ row: 1, col }), async (sh, wb, pkg) => {
      const styles = wb.stylesPart ? await StyleBook.open(pkg, wb.stylesPart) : null;
      // Excel filters numbers by their formatted text: only General (0) and Text (49) read as written.
      const ok = (row: number, c: number) => {
        const cell = sh.cells.get(toA1({ row, col: c }));
        if (!cell || cachedValue(cell, wb.sst).type !== "number") return true;
        const id = styles?.numFmtOf(cell.s) ?? 0;
        return id === 0 || id === 49;
      };
      return filterBy(sh, wb.sst, col, values, ok);
    }, true);
  }

  /** Clear every column filter and show the rows (the filter stays on). */
  async clearFilters(sheetName: string): Promise<EditResult> {
    const wb = await readWorkbook(await openPackage(this.bytes));
    const sh = this.sheetOf(wb, sheetName);
    const r = filterRange(sh);
    if (!r) throw new RefusedEdit("This sheet has no filter.");
    return this.layoutStep(sheetName, "clear filters", toA1({ row: r.top, col: r.left }), (s2) => clearAllFilters(s2), true);
  }

  async filterRangeOf(sheetName: string): Promise<Range | null> {
    return filterRange(this.sheetOf(await readWorkbook(await openPackage(this.bytes)), sheetName));
  }

  async filterValues(sheetName: string, col: number): Promise<string[]> {
    const wb = await readWorkbook(await openPackage(this.bytes));
    return filterValues(this.sheetOf(wb, sheetName), wb.sst, col);
  }

  async validationAt(sheetName: string, ref: string): Promise<ValidationInfo | null> {
    const a = parseA1(ref);
    if (!a) return null;
    return validationAt(this.sheetOf(await readWorkbook(await openPackage(this.bytes)), sheetName), a.row, a.col);
  }

  /** A dropdown list on every cell of `range`: items "a,b,c", or a source range "=$A$1:$A$5". */
  async addValidation(sheetName: string, range: Range, list: string): Promise<EditResult> {
    return this.layoutStep(sheetName, `dropdown list ${rangeToA1(range)}`, toA1({ row: range.top, col: range.left }), (sh) => addValidation(sh, range, list));
  }

  async editValidation(sheetName: string, ref: string, list: string): Promise<EditResult> {
    const a = parseA1(ref);
    if (!a) throw new RefusedEdit(`bad cell reference ${ref}`);
    return this.layoutStep(sheetName, "edit dropdown list", ref, (sh) => editValidation(sh, a.row, a.col, list));
  }

  async removeValidation(sheetName: string, ref: string): Promise<EditResult> {
    const a = parseA1(ref);
    if (!a) throw new RefusedEdit(`bad cell reference ${ref}`);
    return this.layoutStep(sheetName, "remove dropdown list", ref, (sh) => removeValidation(sh, a.row, a.col));
  }

  /** Add, edit or delete the note (comment) of one cell. One history step. */
  async note(sheetName: string, op: NoteOp): Promise<EditResult> {
    const pkg = await openPackage(this.bytes);
    const wb = await readWorkbook(pkg);
    const sheet = this.sheetOf(wb, sheetName);
    const t1 = performance.now();
    const plan = await planNote(pkg, wb, sheet, op);
    const state = this.states[this.at]!;
    const out = await this.write(pkg, wb, new Map(), null, new Set(), sheet, false, plan.parts);
    // Review 14, finding 5: the note the user wrote, its cell, author and text, declared with the edit (on the notes'
    // comments part, or the sheet when that part is new), so the harness holds the saved note to it.
    if (op.kind !== "delete") {
      const key = `note:${op.ref.toUpperCase()}/${encodeURIComponent(op.kind === "add" ? op.author : "")}/${encodeURIComponent(op.text)}`;
      const on = out.editSet.find((e) => /comments[^/]*\.xml$/i.test(e.part)) ?? out.editSet.find((e) => e.part === sheet.part);
      if (on) on.changed = [...(on.changed ?? []), key];
    }
    const bytes = await addRemoveEntries(out.bytes, plan.add, []);
    this.commit({ ...state }, bytes, null);
    return { bytes, editSet: out.editSet, cell: { sheet: sheetName, ref: op.ref }, action: `${op.kind} note`, recalculated: [], skipped: [], fullCalcOnLoad: false, timings: { engineMs: 0, patchMs: performance.now() - t1 }, addedParts: plan.add.map((a) => a.name), removedParts: [] };
  }

  /** Cell -> note text on a sheet. */
  async notes(sheetName: string): Promise<Map<string, string>> {
    const pkg = await openPackage(this.bytes);
    return readNotes(pkg, this.sheetOf(await readWorkbook(pkg), sheetName));
  }

  /** Move to another history state and bring the engine to the same point. */
  private async goTo(at: number): Promise<Uint8Array> {
    this.at = at;
    const st = this.states[at]!;
    if (this.engine && this.engineSheets) {
      try {
        const wb = await readWorkbook(await openPackage(st.bytes));
        this.engineSheets = wb.sheets.map((s) => s.name);
        this.values = await this.engine.replay(st.ops, watchList(wb, this.engineSheets, []));
      } catch (e) {
        this.dropEngine(e);
      }
    }
    return st.bytes;
  }

  async undo(): Promise<Uint8Array | null> {
    return this.canUndo ? this.goTo(this.at - 1) : null;
  }

  async redo(): Promise<Uint8Array | null> {
    return this.canRedo ? this.goTo(this.at + 1) : null;
  }

  dispose(): void {
    this.engine?.dispose();
    this.engine = null;
  }
}

/** Tab-separated text as Excel and Google Sheets put it on the clipboard (quoted fields allowed). */
export function parseTsv(text: string): string[][] {
  const rows: string[][] = [];
  let row: string[] = [];
  let field = "";
  let quoted = false;
  const t = text.replace(/\r\n?/g, "\n").replace(/\n$/, "");
  for (let i = 0; i < t.length; i++) {
    const ch = t[i]!;
    if (quoted) {
      if (ch === '"' && t[i + 1] === '"') {
        field += '"';
        i++;
      } else if (ch === '"') quoted = false;
      else field += ch;
      continue;
    }
    if (ch === '"' && field === "") quoted = true;
    else if (ch === "\t") {
      row.push(field);
      field = "";
    } else if (ch === "\n") {
      row.push(field);
      rows.push(row);
      row = [];
      field = "";
    } else field += ch;
  }
  if (t.length) {
    row.push(field);
    rows.push(row);
  }
  return rows;
}
