/**
 * IronCalc, used to COMPUTE only. Nothing here writes a file: the package is
 * never serialized with toXlsx(). Runs inside the engine worker in the browser
 * and directly in Node tests.
 */
import { Model } from "@ironcalc/wasm-xlsx";
import { parseA1 } from "./a1.js";
import { clipWholeRanges } from "./clip.js";
import type { CellValue } from "./workbook.js";

export interface CellRefIn {
  sheet: string;
  ref: string;
  /** The file has a formula here (on open: only these are read for whole-range cutting). */
  formula?: boolean;
}
export interface EditInput {
  sheet: string;
  ref: string;
  /** What the user typed: a value, or a formula starting with "=". "" clears. */
  input: string;
}
export interface StyleInfo {
  numFmt: string;
  quotePrefix: boolean;
}
export interface InputOutcome {
  styleBefore: StyleInfo;
  styleAfter: StyleInfo;
  /** IronCalc's normalized content of the cell ("=SUM(A1:A3)", "12", ""). */
  content: string;
}
export interface EditOutcome {
  values: Record<string, CellValue>;
  /** Per typed cell, key "Sheet!A1". */
  inputs: Record<string, InputOutcome>;
  /** Structural ops: formula cells whose text the engine had different from ours (then set to ours). */
  fixed?: number;
}
export interface StructSpec {
  axis: "row" | "col";
  sheet: string;
  at: number;
  count: number;
  delete: boolean;
}
/** One step the engine replays. Style changes are not engine steps. */
export type EngineOp =
  | { kind: "inputs"; sheet: string; cells: { ref: string; input: string }[] }
  | { kind: "struct"; op: StructSpec; formulas: { sheet: string; ref: string; text: string }[]; names: { name: string; scope: number | null; text: string }[] }
  | {
      kind: "sheet";
      action: { kind: "rename"; sheet: string; to: string } | { kind: "move"; sheet: string; to: number } | { kind: "add"; name?: string } | { kind: "delete"; sheet: string };
      /** Worksheet names in order after the action (the engine knows worksheets only). */
      order: string[];
      /** The added sheet's name. */
      added?: string;
      formulas: { sheet: string; ref: string; text: string }[];
      names: { name: string; scope: number | null; text: string }[];
    };

const normF = (s: string) => s.replace(/^=/, "").replace(/_xl(fn|ws)\./gi, "").replace(/@/g, "").replace(/\s+/g, "").replace(/^\+/, "").toUpperCase();

// The wasm API has no raw-number getter. Forcing this format on a cell makes
// getFormattedCellValue return 15 significant digits.
// shortcut: 15 significant digits, Excel writes 17; upgrade with a small
// wasm-bindgen wrapper over ironcalc_base that returns the f64.
const SCI = "0.00000000000000E+00";
const TYPES: Record<number, CellValue["type"]> = { 1: "number", 2: "text", 4: "bool", 16: "error" };

export class IronCalcCore {
  private model: Model;
  private readonly sheetIdx = new Map<string, number>();
  sheetNames: string[];
  /** "Sheet!A1" -> the formula as IronCalc reads it before clip.ts cut it; the engine holds the cut text. */
  private readonly cut = new Map<string, string>();
  /** Largest row and column holding a cell, over every sheet. Only grows (deleted rows keep it). */
  private maxRow = 1;
  private maxCol = 1;

  private constructor(
    private readonly original: Uint8Array,
    /** Every cell of the opened file. */
    private readonly fileCells: readonly CellRefIn[],
  ) {
    this.sheetNames = [];
    this.model = this.load();
  }

  /** The opened file in a fresh model, evaluation paused, whole ranges cut. Not evaluated. */
  private load(): Model {
    const m = Model.fromXlsx(this.original, "workbook", "en", "UTC", "en");
    // Every setUserInput, insertRows... would run a full evaluate otherwise; we evaluate once per step.
    m.pauseEvaluation();
    this.model = m;
    this.refreshSheets();
    this.cut.clear();
    this.maxRow = 1;
    this.maxCol = 1;
    for (const c of this.fileCells) this.grow(c.ref);
    for (const c of this.fileCells) {
      if (!c.formula) continue;
      const s = this.sheetIdx.get(c.sheet);
      const a = parseA1(c.ref);
      if (s !== undefined && a) this.setCut(c.sheet, c.ref, s, a.row, a.col, m.getCellContent(s, a.row, a.col));
    }
    return m;
  }

  private grow(ref: string): boolean {
    const a = parseA1(ref);
    if (!a || (a.row <= this.maxRow && a.col <= this.maxCol)) return false;
    this.maxRow = Math.max(this.maxRow, a.row);
    this.maxCol = Math.max(this.maxCol, a.col);
    return true;
  }

  /**
   * Put `content` (a formula as IronCalc reads it) into the engine, cut by clip.ts
   * when that changes it. Plain values and array formulas are left as they are.
   */
  private setCut(sheet: string, ref: string, s: number, r: number, c: number, content: string): void {
    const key = `${sheet}!${ref}`;
    this.cut.delete(key);
    const clipped = clipWholeRanges(content, this.maxRow + 1, this.maxCol + 1);
    if (clipped === content || this.model.getCellArrayStructure(s, r, c) !== "SingleCell") return;
    this.model.setUserInput(s, r, c, clipped);
    this.cut.set(key, content);
  }

  /** The used area grew past a cut: cut every cut formula again with the new bounds. */
  private recut(): void {
    for (const [key, content] of [...this.cut]) {
      const i = key.lastIndexOf("!");
      const sheet = key.slice(0, i);
      const ref = key.slice(i + 1);
      const s = this.sheetIdx.get(sheet);
      const a = parseA1(ref);
      if (s !== undefined && a) this.setCut(sheet, ref, s, a.row, a.col, content);
    }
  }

  private refreshSheets(): void {
    this.sheetNames = this.model.getWorksheetsProperties().map((p) => p.name);
    this.sheetIdx.clear();
    this.sheetNames.forEach((n, i) => this.sheetIdx.set(n, i));
  }

  /** `cells`: every cell of the file (whole-range cutting reads their formulas and the used area). */
  static open(bytes: Uint8Array, cells: readonly CellRefIn[]): IronCalcCore {
    const core = new IronCalcCore(bytes, cells);
    core.model.evaluate();
    return core;
  }

  private at(sheet: string, ref: string): [number, number, number] {
    const s = this.sheetIdx.get(sheet);
    const a = parseA1(ref);
    if (s === undefined || !a) throw new Error(`no cell ${sheet}!${ref} in the engine`);
    return [s, a.row, a.col];
  }

  /** Typed values of the given cells. Reads from a copy so styles in the live model stay untouched. */
  values(cells: readonly CellRefIn[]): Record<string, CellValue> {
    const copy = Model.fromBytes(this.model.toBytes(), "en");
    try {
      const out: Record<string, CellValue> = {};
      for (const c of cells) {
        const s = this.sheetIdx.get(c.sheet);
        const a = parseA1(c.ref);
        if (s === undefined || !a) continue;
        out[`${c.sheet}!${c.ref}`] = readValue(copy, s, a.row, a.col);
      }
      return out;
    } finally {
      copy.free();
    }
  }

  content(sheet: string, ref: string): string {
    const at = this.at(sheet, ref);
    return this.cut.get(`${sheet}!${ref}`) ?? this.model.getCellContent(...at);
  }

  private style(s: number, r: number, c: number): StyleInfo {
    const st = this.model.getCellStyle(s, r, c).style;
    return { numFmt: st.num_fmt, quotePrefix: !!st.quote_prefix };
  }

  /** Apply one step; returns the values of `watch` afterwards. */
  apply(op: EngineOp, watch: readonly CellRefIn[]): EditOutcome {
    const out = this.step(op, true);
    this.model.evaluate();
    return { ...out, values: this.values(watch) };
  }

  private step(op: EngineOp, report: boolean): Omit<EditOutcome, "values"> {
    const inputs: Record<string, InputOutcome> = {};
    if (op.kind === "inputs") {
      let grew = false;
      for (const c of op.cells) {
        const [s, r, col] = this.at(op.sheet, c.ref);
        const styleBefore = report ? this.style(s, r, col) : { numFmt: "", quotePrefix: false };
        if (c.input !== "" && this.grow(c.ref)) grew = true;
        if (c.input === "") this.model.rangeClearContents(s, r, col, r, col);
        else this.model.setUserInput(s, r, col, c.input);
        const content = this.model.getCellContent(s, r, col);
        this.setCut(op.sheet, c.ref, s, r, col, content);
        if (report) inputs[`${op.sheet}!${c.ref}`] = { styleBefore, styleAfter: this.style(s, r, col), content };
      }
      if (grew) this.recut();
      return { inputs };
    }
    if (op.kind === "sheet") {
      const a = op.action;
      const idx = (n: string) => {
        const i = this.sheetIdx.get(n);
        if (i === undefined) throw new Error(`no sheet ${n} in the engine`);
        return i;
      };
      if (a.kind === "rename") this.model.renameSheet(idx(a.sheet), a.to);
      else if (a.kind === "delete") this.model.deleteSheet(idx(a.sheet));
      else if (a.kind === "add") {
        this.model.newSheet();
        const props = this.model.getWorksheetsProperties();
        this.model.renameSheet(props.length - 1, op.added ?? a.name ?? `Sheet${props.length}`);
      } else {
        const to = op.order.indexOf(a.sheet);
        if (to >= 0) this.model.moveSheet(idx(a.sheet), to);
      }
      this.refreshSheets();
    } else {
      const { axis, sheet, at, count } = op.op;
      const s = this.sheetIdx.get(sheet);
      if (s === undefined) throw new Error(`no sheet ${sheet} in the engine`);
      if (axis === "row") op.op.delete ? this.model.deleteRows(s, at, count) : this.model.insertRows(s, at, count);
      else op.op.delete ? this.model.deleteColumns(s, at, count) : this.model.insertColumns(s, at, count);
      if (!op.op.delete) {
        if (axis === "row") this.maxRow += count;
        else this.maxCol += count;
      }
    }
    // Make the engine hold exactly the formulas the file will hold. IronCalc moves
    // references differently from Excel in a few cases (deleting part of a range,
    // unions, intersections); ours follow Excel. op.formulas lists every formula
    // of the workbook, so the cut map is rebuilt from it.
    let fixed = 0;
    this.cut.clear();
    for (const f of op.formulas) {
      const idx = this.sheetIdx.get(f.sheet);
      const a = parseA1(f.ref);
      if (idx === undefined || !a) continue;
      const want = "=" + f.text.replace(/_xl(fn|ws)\./gi, "");
      if (clipWholeRanges(want, this.maxRow + 1, this.maxCol + 1) !== want) {
        // Cut formulas are always put again (IronCalc moved the cut text, not ours); not counted in `fixed`.
        this.model.setUserInput(idx, a.row, a.col, want);
        this.setCut(f.sheet, f.ref, idx, a.row, a.col, this.model.getCellContent(idx, a.row, a.col));
      } else if (normF(this.model.getCellContent(idx, a.row, a.col)) !== normF(f.text)) {
        this.model.setUserInput(idx, a.row, a.col, want);
        fixed++;
      }
    }
    for (const n of op.names) {
      try {
        this.model.updateDefinedName(n.name, n.scope, n.name, n.scope, n.text);
      } catch {
        /* the engine may not know the name; formulas using it are already untrusted */
      }
    }
    return { inputs, fixed };
  }

  /** Start again from the opened file and apply `ops` in order (undo/redo). */
  replay(ops: readonly EngineOp[], watch: readonly CellRefIn[]): Record<string, CellValue> {
    this.model.free();
    this.model = this.load();
    for (const op of ops) this.step(op, false);
    this.model.evaluate();
    return this.values(watch);
  }

  dispose(): void {
    this.model.free();
  }
}

function readValue(m: Model, s: number, r: number, c: number): CellValue {
  const type = TYPES[m.getCellType(s, r, c)];
  if (type === "number") {
    m.updateRangeStyle({ sheet: s, row: r, column: c, width: 1, height: 1 }, "num_fmt", SCI);
    return { type, value: Number(m.getFormattedCellValue(s, r, c)) };
  }
  const text = m.getFormattedCellValue(s, r, c);
  if (type === "bool") return { type, value: text === "TRUE" };
  if (type === "error") return { type, value: text };
  if (text === "" && m.getCellContent(s, r, c) === "") return { type: "empty", value: null };
  return { type: "text", value: text };
}
