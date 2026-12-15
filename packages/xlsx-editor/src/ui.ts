/**
 * Editing layer over an @silurus/ooxml XlsxViewer, using public members only:
 * getCellAt, getCellViewportRect, selectionState, setSelection, sheetIndex,
 * sheetNames, getViewportOffset, setViewportOffset, goToSheet, getScale,
 * canvasElement, load.
 *
 * Interaction: click selects (the viewer's own selection); double-click, F2 or
 * typing opens an input over the cell. Enter / Shift+Enter commit and move
 * down / up, Tab / Shift+Tab right / left, Escape cancels. While the edit was
 * started by typing, arrow keys commit and move (as in Excel); after F2 or a
 * double-click they move the caret. Ctrl/Cmd+Z undoes, Ctrl/Cmd+Y or
 * Ctrl/Cmd+Shift+Z redoes.
 */
import type { XlsxViewer } from "@silurus/ooxml/xlsx";
import { parseA1, toA1, type Range } from "./a1.js";
import { RefusedEdit, XlsxEditSession, type EditResult, type FindOptions, type FormatRequest, type SheetAction, type ToolbarFormat } from "./session.js";
import { ResizeDrag } from "./ui-resize.js";
import { REASON_TEXT } from "./trust.js";

export interface SaveRecord {
  action: string;
  /** Sheet add/delete: ZIP entries added / removed. */
  addedParts?: string[];
  removedParts?: string[];
  before: Uint8Array;
  after: Uint8Array;
  editSet: EditResult["editSet"];
  cell: EditResult["cell"];
  input: string;
  recalculated: string[];
  skipped: string[];
  fullCalcOnLoad: boolean;
  engineMs: number;
  patchMs: number;
  reloadMs: number;
}

export interface EditorUiOptions {
  /** Element that contains the viewer's container; the overlay is added here. */
  root: HTMLElement;
  /** The viewer's own container element. */
  viewerHost: HTMLElement;
  viewer: XlsxViewer;
  session: XlsxEditSession;
  /** Status line for the user. */
  onStatus?: (text: string, kind: "info" | "warn" | "error") => void;
  onSave?: (rec: SaveRecord) => void;
  onHistoryChange?: (canUndo: boolean, canRedo: boolean) => void;
}

type Mode = "enter" | "edit";

export class XlsxEditorUi {
  private readonly overlay: HTMLDivElement;
  private readonly badgeLayer: HTMLDivElement;
  private input: HTMLInputElement | null = null;
  private editing: { sheet: string; ref: string; mode: Mode } | null = null;
  private busy = false;
  private raf = 0;
  private lastView = "";
  private readonly abort = new AbortController();

  constructor(private readonly o: EditorUiOptions) {
    const root = o.root;
    if (getComputedStyle(root).position === "static") root.style.position = "relative";
    this.badgeLayer = document.createElement("div");
    this.badgeLayer.className = "xlsx-edit-badges";
    Object.assign(this.badgeLayer.style, { position: "absolute", inset: "0", pointerEvents: "none", overflow: "hidden" });
    this.overlay = document.createElement("div");
    this.overlay.className = "xlsx-edit-overlay";
    Object.assign(this.overlay.style, { position: "absolute", left: "0", top: "0", width: "0", height: "0" });
    root.append(this.badgeLayer, this.overlay);
    const sig = { signal: this.abort.signal };
    o.viewerHost.addEventListener("dblclick", (e) => this.onDblClick(e), sig);
    o.viewerHost.addEventListener("keydown", (e) => this.onViewerKey(e), sig);
    document.addEventListener("keydown", (e) => this.onGlobalKey(e), { ...sig, capture: true });
    document.addEventListener("paste", (e) => {
      if (this.editing || (e.target as HTMLElement | null)?.closest?.("input, textarea")) return;
      const text = e.clipboardData?.getData("text/plain");
      if (!text) return;
      e.preventDefault();
      void this.paste(text);
    }, sig);
    this.resize = new ResizeDrag(o.viewer, o.viewerHost, root, sig.signal, (axis, index, size) => {
      void (axis === "col" ? this.run(`col-width:${index}`, () => this.o.session.setColumnWidth(this.sheetName, index, index, size)) : this.run(`row-height:${index}`, () => this.o.session.setRowHeight(this.sheetName, index, index, size)));
    });
    this.tick();
  }

  private readonly resize: ResizeDrag;
  private painterSource: { sheet: string; range: Range } | null = null;

  destroy(): void {
    this.resize.stop();
    this.abort.abort();
    cancelAnimationFrame(this.raf);
    this.overlay.remove();
    this.badgeLayer.remove();
  }

  private status(text: string, kind: "info" | "warn" | "error" = "info") {
    this.o.onStatus?.(text, kind);
  }

  get sheetName(): string {
    return this.o.viewer.sheetNames[this.o.viewer.sheetIndex] ?? "";
  }

  get activeRef(): string | null {
    const a = this.o.viewer.selectionState?.activeCell;
    return a ? toA1(a) : null;
  }

  /** Root-relative rectangle of a cell. getCellViewportRect is relative to the canvas. */
  private cellBox(ref: string): { x: number; y: number; w: number; h: number } | null {
    const r = this.o.viewer.getCellViewportRect(ref);
    if (!r) return null;
    const c = this.o.viewer.canvasElement.getBoundingClientRect();
    const root = this.o.root.getBoundingClientRect();
    return { x: c.left - root.left + r.x, y: c.top - root.top + r.y, w: r.width, h: r.height };
  }

  // ---- badges for "not recalculated" cells -----------------------------------
  private tick = () => {
    const v = this.o.viewer;
    const off = v.getViewportOffset();
    const key = `${v.sheetIndex}|${off.x}|${off.y}|${v.getScale()}|${this.o.session.untrusted.size}|${this.o.root.clientWidth}x${this.o.root.clientHeight}`;
    if (key !== this.lastView) {
      this.lastView = key;
      this.drawBadges();
    }
    this.raf = requestAnimationFrame(this.tick);
  };

  private drawBadges(): void {
    this.badgeLayer.replaceChildren();
    const sheet = this.sheetName;
    const canvas = this.o.viewer.canvasElement.getBoundingClientRect();
    const root = this.o.root.getBoundingClientRect();
    for (const [key, reasons] of this.o.session.untrusted) {
      const sep = key.lastIndexOf("!");
      if (key.slice(0, sep) !== sheet) continue;
      const box = this.cellBox(key.slice(sep + 1));
      if (!box || box.w <= 0) continue;
      if (box.x + box.w < canvas.left - root.left || box.y + box.h < canvas.top - root.top || box.x > canvas.right - root.left || box.y > canvas.bottom - root.top) continue;
      const b = document.createElement("div");
      b.className = "xlsx-not-recalculated";
      b.dataset.cell = key;
      b.title = `Not recalculated: ${reasons.map((r) => REASON_TEXT[r]).join("; ")}. The value shown is the one saved in the file.`;
      Object.assign(b.style, {
        position: "absolute", left: `${box.x + box.w - 9}px`, top: `${box.y}px`, width: "0", height: "0",
        borderTop: "9px solid #e8590c", borderLeft: "9px solid transparent", pointerEvents: "auto",
      });
      this.badgeLayer.append(b);
    }
  }

  // ---- editing ---------------------------------------------------------------
  private onDblClick(e: MouseEvent): void {
    const cell = this.o.viewer.getCellAt(e.clientX, e.clientY);
    if (!cell) return;
    e.preventDefault();
    void this.open(toA1(cell), null, "edit");
  }

  private onViewerKey(e: KeyboardEvent): void {
    if (this.editing || this.busy || e.defaultPrevented || e.ctrlKey || e.metaKey || e.altKey) return;
    const ref = this.activeRef;
    if (!ref) return;
    if (e.key === "F2") {
      e.preventDefault();
      void this.open(ref, null, "edit");
    } else if (e.key === "Enter" || e.key === "Tab") {
      e.preventDefault();
      this.move(ref, e.key === "Tab" ? 0 : e.shiftKey ? -1 : 1, e.key === "Tab" ? (e.shiftKey ? -1 : 1) : 0);
    } else if (e.key === "Delete" || e.key === "Backspace") {
      e.preventDefault();
      void this.commit(this.sheetName, ref, "", 0, 0);
    } else if (e.key.length === 1 || e.key === "Process") {
      e.preventDefault();
      void this.open(ref, e.key === "Process" ? "" : e.key, "enter");
    }
  }

  private onGlobalKey(e: KeyboardEvent): void {
    if (!(e.ctrlKey || e.metaKey) || this.editing) return;
    if ((e.target as HTMLElement | null)?.closest?.("input, textarea, select")) return; // the find box etc. keep their own keys
    const k = e.key.toLowerCase();
    if ((k === "d" || k === "r") && !e.shiftKey && !e.altKey) {
      e.preventDefault();
      void this.fill(k === "d" ? "down" : "right");
    } else if (k === "b" || k === "i") {
      e.preventDefault();
      void this.toggle(k === "b" ? "bold" : "italic");
    } else if (k === "z" && !e.shiftKey) {
      e.preventDefault();
      void this.undo();
    } else if (k === "y" || (k === "z" && e.shiftKey)) {
      e.preventDefault();
      void this.redo();
    }
  }

  private move(ref: string, dr: number, dc: number): void {
    const a = parseA1(ref);
    if (!a) return;
    const next = toA1({ row: Math.max(1, a.row + dr), col: Math.max(1, a.col + dc) });
    this.o.viewer.setSelection(next);
    void this.o.viewer.scrollToCell(next, { align: "nearest" });
    this.focusViewer();
  }

  private focusViewer(): void {
    const f = this.o.viewerHost.querySelector<HTMLElement>("[tabindex]");
    f?.focus({ preventScroll: true });
  }

  /** Open the input over `ref`. initial === null loads the cell's current content. */
  async open(ref: string, initial: string | null, mode: Mode): Promise<void> {
    if (this.busy) return;
    this.close();
    const sheet = this.sheetName;
    this.o.viewer.setSelection(ref);
    const box = this.cellBox(ref);
    if (!box) return;
    // Read the content before the input exists, so keys typed after it appears all land in it.
    const value = initial ?? (await this.o.session.contentFor(sheet, ref));
    const input = document.createElement("input");
    input.type = "text";
    input.className = "xlsx-cell-input";
    input.spellcheck = false;
    input.setAttribute("aria-label", `Edit ${sheet}!${ref}`);
    Object.assign(input.style, {
      position: "absolute", left: `${box.x}px`, top: `${box.y}px`, minWidth: `${Math.max(box.w, 140)}px`, height: `${Math.max(box.h, 20)}px`,
      boxSizing: "border-box", font: "13px system-ui, sans-serif", padding: "0 3px", border: "2px solid #1a73e8", outline: "none", zIndex: "10", background: "#fff",
    });
    this.overlay.append(input);
    this.input = input;
    this.editing = { sheet, ref, mode };
    input.value = value;
    input.focus();
    input.setSelectionRange(input.value.length, input.value.length);
    input.addEventListener("keydown", (e) => this.onInputKey(e));
    input.addEventListener("blur", () => {
      if (this.editing && this.input === input && !this.busy) void this.commitOpen(0, 0);
    });
  }

  private close(): void {
    const input = this.input;
    this.editing = null;
    this.input = null;
    input?.remove(); // after clearing state, so the blur this fires does not commit
  }

  private onInputKey(e: KeyboardEvent): void {
    if (!this.editing || e.isComposing) return;
    const arrows: Record<string, [number, number]> = { ArrowDown: [1, 0], ArrowUp: [-1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] };
    if (e.key === "Escape") {
      e.preventDefault();
      this.close();
      this.focusViewer();
    } else if (e.key === "Enter") {
      e.preventDefault();
      void this.commitOpen(e.shiftKey ? -1 : 1, 0);
    } else if (e.key === "Tab") {
      e.preventDefault();
      void this.commitOpen(0, e.shiftKey ? -1 : 1);
    } else if (arrows[e.key] && this.editing.mode === "enter") {
      e.preventDefault();
      const [dr, dc] = arrows[e.key]!;
      void this.commitOpen(dr, dc);
    }
    e.stopPropagation();
  }

  private async commitOpen(dr: number, dc: number): Promise<void> {
    if (!this.editing || !this.input) return;
    const { sheet, ref } = this.editing;
    const text = this.input.value;
    await this.commit(sheet, ref, text, dr, dc);
  }

  async commit(sheet: string, ref: string, text: string, dr: number, dc: number): Promise<SaveRecord | null> {
    return this.run(text, () => this.o.session.edit(sheet, ref, text), (res) => {
      if (dr || dc) this.move(res.cell.ref, dr, dc);
      else {
        this.o.viewer.setSelection(res.cell.ref);
        this.focusViewer();
      }
    }, ref);
  }

  /** Run one session step: save, redraw, report. Refusals become a status message. */
  private async run(input: string, step: () => Promise<EditResult>, after?: (res: EditResult) => void, selectRef?: string, afterReload?: (res: EditResult) => Promise<void>): Promise<SaveRecord | null> {
    if (this.busy) return null;
    this.busy = true;
    const before = this.o.session.bytes;
    try {
      let res: EditResult;
      try {
        res = await step();
      } catch (e) {
        if (e instanceof RefusedEdit) {
          this.status(e.message, "warn");
          this.close();
          this.focusViewer();
          return null;
        }
        throw e;
      }
      this.close();
      const t0 = performance.now();
      let reloadMs = await this.reload(res.bytes, selectRef);
      if (afterReload) {
        await afterReload(res);
        reloadMs = performance.now() - t0;
      }
      const rec: SaveRecord = {
        before, after: res.bytes, editSet: res.editSet, cell: res.cell, input, action: res.action, recalculated: res.recalculated, skipped: res.skipped,
        fullCalcOnLoad: res.fullCalcOnLoad, engineMs: res.timings.engineMs, patchMs: res.timings.patchMs, reloadMs,
        addedParts: res.addedParts, removedParts: res.removedParts,
      };
      const head = res.action === "edit" ? `${res.cell.sheet}!${res.cell.ref} saved` : `${res.action} at ${res.cell.sheet}!${res.cell.ref} saved`;
      const parts = [head, `${res.recalculated.length} formula cell(s) recalculated`];
      if (res.skipped.length) parts.push(`${res.skipped.length} not recalculated (kept the saved value)`);
      parts.push(`engine ${res.timings.engineMs.toFixed(0)} ms, write ${res.timings.patchMs.toFixed(0)} ms, redraw ${reloadMs.toFixed(0)} ms`);
      if (!this.o.session.engineReady) parts.push(`formula engine off: ${this.o.session.engineProblem}`);
      this.status(parts.join(" · "), res.skipped.length || !this.o.session.engineReady ? "warn" : "info");
      this.o.onSave?.(rec);
      this.o.onHistoryChange?.(this.o.session.canUndo, this.o.session.canRedo);
      after?.(res);
      if (!after) this.focusViewer();
      return rec;
    } catch (e) {
      this.status(`Could not save: ${(e as Error).message}`, "error");
      this.close();
      return null;
    } finally {
      this.busy = false;
    }
  }

  /** The selected block of cells, or a refusal message. Whole rows/columns count for row/column actions. */
  selection(): { kind: "cells" | "rows" | "columns"; range: Range } | string {
    const st = this.o.viewer.selectionState;
    if (!st) return "Select a cell first.";
    if (st.areas.length > 1) return "Select one block of cells (several separate blocks are not supported).";
    const a = st.areas[st.activeAreaIndex] ?? st.areas[0];
    const c = st.activeCell;
    if (!a) return { kind: "cells", range: { top: c.row, left: c.col, bottom: c.row, right: c.col } };
    if (a.kind === "cells") return { kind: "cells", range: { top: a.top, left: a.left, bottom: a.bottom, right: a.right } };
    if (a.kind === "rows") return { kind: "rows", range: { top: a.firstRow, left: 1, bottom: a.lastRow, right: 16384 } };
    if (a.kind === "columns") return { kind: "columns", range: { top: 1, left: a.firstColumn, bottom: 1048576, right: a.lastColumn } };
    return "Select cells, rows or columns (the whole sheet is not supported).";
  }

  private cellsOnly(): Range | null {
    const s = this.selection();
    if (typeof s === "string") {
      this.status(s, "warn");
      return null;
    }
    if (s.kind !== "cells") {
      this.status("Select a block of cells to format (whole rows or columns are not supported yet).", "warn");
      return null;
    }
    return s.range;
  }

  async toggle(flag: "bold" | "italic"): Promise<SaveRecord | null> {
    const r = this.cellsOnly();
    if (!r || this.busy) return null;
    const cur = await this.o.session.fontFlags(this.sheetName, toA1({ row: r.top, col: r.left }));
    const on = !cur[flag];
    return this.run(`${flag}:${on}`, () => this.o.session.setStyle(this.sheetName, r, { [flag]: on }), undefined, undefined);
  }

  async format(fmt: ToolbarFormat): Promise<SaveRecord | null> {
    const r = this.cellsOnly();
    if (!r) return null;
    return this.run(`format:${fmt}`, () => this.o.session.setStyle(this.sheetName, r, { format: fmt }));
  }

  /** Any formatting request on the selected cells (font, fill, borders, alignment). */
  async setFormat(req: FormatRequest, label: string): Promise<SaveRecord | null> {
    const r = this.cellsOnly();
    if (!r) return null;
    return this.run(`format:${label}`, () => this.o.session.setStyle(this.sheetName, r, req));
  }

  async toggleUnderline(): Promise<SaveRecord | null> {
    const r = this.cellsOnly();
    if (!r || this.busy) return null;
    const cur = await this.o.session.cellFormat(this.sheetName, toA1({ row: r.top, col: r.left }));
    return this.setFormat({ font: { underline: !cur?.font.underline } }, "underline");
  }

  /** Format painter: the first press takes the selection's formats, the second paints them on the selection then. */
  async painter(): Promise<SaveRecord | null> {
    const r = this.cellsOnly();
    if (!r) return null;
    if (!this.painterSource) {
      this.painterSource = { sheet: this.sheetName, range: r };
      this.status("Format copied. Select the cells to paint and press the format painter again.");
      return null;
    }
    const src = this.painterSource;
    this.painterSource = null;
    if (src.sheet !== this.sheetName) {
      this.status("The format painter works within one sheet.", "warn");
      return null;
    }
    return this.run("format-painter", () => this.o.session.copyFormat(this.sheetName, src.range, r));
  }

  get painting(): boolean {
    return !!this.painterSource;
  }

  /** The selected columns (lo, hi), or the selected rows. */
  private span(axis: "row" | "col"): [number, number] | null {
    const s = this.selection();
    if (typeof s === "string") {
      this.status(s, "warn");
      return null;
    }
    return axis === "row" ? [s.range.top, s.range.bottom] : [s.range.left, s.range.right];
  }

  async columnWidth(width: number | "auto"): Promise<SaveRecord | null> {
    const sp = this.span("col");
    if (!sp) return null;
    return this.run(`col-width:${width}`, () => (width === "auto" ? this.o.session.autoFitColumns(this.sheetName, sp[0], sp[1]) : this.o.session.setColumnWidth(this.sheetName, sp[0], sp[1], width)));
  }

  async rowHeight(height: number | "auto"): Promise<SaveRecord | null> {
    const sp = this.span("row");
    if (!sp) return null;
    return this.run(`row-height:${height}`, () => (height === "auto" ? this.o.session.autoFitRows(this.sheetName, sp[0], sp[1]) : this.o.session.setRowHeight(this.sheetName, sp[0], sp[1], height)));
  }

  async hide(axis: "row" | "col", hidden: boolean): Promise<SaveRecord | null> {
    const sp = this.span(axis);
    if (!sp) return null;
    return this.run(`${hidden ? "hide" : "unhide"}-${axis}`, () => (axis === "col" ? this.o.session.setColumnsHidden(this.sheetName, sp[0], sp[1], hidden) : this.o.session.setRowsHidden(this.sheetName, sp[0], sp[1], hidden)));
  }

  async merge(on: boolean): Promise<SaveRecord | null> {
    const r = this.cellsOnly();
    if (!r) return null;
    return this.run(on ? "merge" : "unmerge", () => (on ? this.o.session.merge(this.sheetName, r) : this.o.session.unmerge(this.sheetName, r)), undefined, toA1({ row: r.top, col: r.left }));
  }

  /** Freeze at the active cell (rows above, columns left of it), the top row, the first column, or unfreeze. */
  async freeze(kind: "panes" | "row" | "col" | "none"): Promise<SaveRecord | null> {
    const a = this.o.viewer.selectionState?.activeCell ?? { row: 1, col: 1 };
    const [rows, cols] = kind === "panes" ? [a.row - 1, a.col - 1] : kind === "row" ? [1, 0] : kind === "col" ? [0, 1] : [0, 0];
    if (kind === "panes" && !rows && !cols) {
      this.status("Select the cell below and right of the rows and columns to freeze (not A1).", "warn");
      return null;
    }
    return this.run(`freeze:${rows},${cols}`, () => this.o.session.freeze(this.sheetName, rows, cols));
  }

  /** Sort the selection (one cell: its region) by the active cell's column. */
  async sort(descending: boolean, header: boolean): Promise<SaveRecord | null> {
    const s = this.selection();
    if (typeof s === "string" || s.kind !== "cells") {
      this.status(typeof s === "string" ? s : "Select a block of cells to sort.", "warn");
      return null;
    }
    const col = this.o.viewer.selectionState?.activeCell.col ?? s.range.left;
    return this.run(`sort:${descending ? "desc" : "asc"}`, () => this.o.session.sort(this.sheetName, s.range, { col, descending, header }), undefined, toA1({ row: s.range.top, col: s.range.left }));
  }

  /** Turn the filter on over the selection, or off when the sheet has one. */
  async filterToggle(on: boolean): Promise<SaveRecord | null> {
    const r = on ? this.cellsOnly() : null;
    if (on && !r) return null;
    return this.run(on ? "filter-on" : "filter-off", () => this.o.session.autoFilter(this.sheetName, r));
  }

  /** Show only rows whose value in the active cell's column is one of `values` (null: clear that column). */
  async filterBy(values: string[] | null): Promise<SaveRecord | null> {
    const a = this.o.viewer.selectionState?.activeCell;
    if (!a) return null;
    return this.run(values ? "filter-by" : "filter-clear-col", () => this.o.session.filterColumn(this.sheetName, a.col, values));
  }

  async clearFilters(): Promise<SaveRecord | null> {
    return this.run("filter-clear", () => this.o.session.clearFilters(this.sheetName));
  }

  /** Add a dropdown list on the selection, edit the one under the active cell, or remove it (list === ""). */
  async dropdown(list: string): Promise<SaveRecord | null> {
    const r = this.cellsOnly();
    if (!r) return null;
    const ref = toA1({ row: r.top, col: r.left });
    const cur = await this.o.session.validationAt(this.sheetName, ref);
    if (list === "") return this.run("dv-remove", () => this.o.session.removeValidation(this.sheetName, ref));
    return this.run(cur ? "dv-edit" : "dv-add", () => (cur ? this.o.session.editValidation(this.sheetName, ref, list) : this.o.session.addValidation(this.sheetName, r, list)));
  }

  /** Add a note to the active cell, change its text, or delete it (text === ""). */
  async noteAt(text: string, author = "Author"): Promise<SaveRecord | null> {
    const a = this.o.viewer.selectionState?.activeCell;
    if (!a) {
      this.status("Select a cell first.", "warn");
      return null;
    }
    const ref = toA1(a);
    const has = (await this.o.session.notes(this.sheetName)).has(ref);
    const op = !has ? { kind: "add" as const, ref, text, author } : text === "" ? { kind: "delete" as const, ref } : { kind: "edit" as const, ref, text };
    return this.run(`note-${op.kind}`, () => this.o.session.note(this.sheetName, op), undefined, ref);
  }

  /** Insert before / delete the selected rows or columns. */
  async rowsCols(axis: "row" | "col", del: boolean): Promise<SaveRecord | null> {
    const s = this.selection();
    if (typeof s === "string") {
      this.status(s, "warn");
      return null;
    }
    const [at, last] = axis === "row" ? [s.range.top, s.range.bottom] : [s.range.left, s.range.right];
    const count = last - at + 1;
    const keep = axis === "row" ? toA1({ row: at, col: s.kind === "cells" ? s.range.left : 1 }) : toA1({ row: s.kind === "cells" ? s.range.top : 1, col: at });
    return this.run(`${del ? "delete" : "insert"}-${axis}:${at}x${count}`, () => this.o.session.structural({ axis, sheet: this.sheetName, at, count, delete: del }), undefined, keep);
  }

  /** Ctrl+D / Ctrl+R. */
  async fill(dir: "down" | "right"): Promise<SaveRecord | null> {
    const r = this.cellsOnly();
    if (!r) return null;
    const sel = this.o.viewer.selectionState;
    return this.run(`fill-${dir}`, () => this.o.session.fill(this.sheetName, r, dir), () => {
      if (sel) this.o.viewer.setSelection(sel);
      this.focusViewer();
    });
  }

  /** Add, rename, delete or move a sheet; the viewer then shows the sheet the action is about. */
  async sheet(action: SheetAction): Promise<SaveRecord | null> {
    if (this.busy) return null;
    return this.run(`sheet:${action.kind}`, () => this.o.session.sheetAction(action), undefined, undefined, async (res) => {
      const i = this.o.viewer.sheetNames.indexOf(res.cell.sheet);
      if (i >= 0 && i !== this.o.viewer.sheetIndex) await this.o.viewer.goToSheet(i);
    });
  }

  /** Select the next cell whose value (or formula) contains `query`, wrapping around. */
  async findNext(query: string, opt: FindOptions = {}): Promise<{ sheet: string; ref: string } | null> {
    const hits = await this.o.session.findAll(query, opt);
    if (!hits.length) {
      this.status(`"${query}" was not found${opt.inFormulas ? "" : " in values"}.`, "warn");
      return null;
    }
    const names = this.o.viewer.sheetNames;
    const cur = { s: this.o.viewer.sheetIndex, ...(this.o.viewer.selectionState?.activeCell ?? { row: 0, col: 0 }) };
    const key = (h: { sheet: string; ref: string }) => {
      const a = parseA1(h.ref)!;
      return [names.indexOf(h.sheet), a.row, a.col];
    };
    const after = (k: number[]) => k[0]! > cur.s || (k[0] === cur.s && (k[1]! > cur.row || (k[1] === cur.row && k[2]! > cur.col)));
    const next = hits.find((h) => after(key(h))) ?? hits[0]!;
    const si = names.indexOf(next.sheet);
    if (si >= 0 && si !== this.o.viewer.sheetIndex) await this.o.viewer.goToSheet(si);
    this.o.viewer.setSelection(next.ref);
    await this.o.viewer.scrollToCell(next.ref, { align: "nearest" });
    this.status(`Found in ${next.sheet}!${next.ref} (${hits.indexOf(next) + 1} of ${hits.length}).`);
    return next;
  }

  async replaceAll(query: string, replacement: string, opt: FindOptions = {}): Promise<SaveRecord | null> {
    return this.run(`replace:${query}`, () => this.o.session.replaceAll(this.sheetName, query, replacement, opt));
  }

  /** Paste tab-separated text at the top-left of the selection. */
  async paste(text: string): Promise<SaveRecord | null> {
    const s = this.selection();
    if (typeof s === "string") {
      this.status(s, "warn");
      return null;
    }
    const at = toA1({ row: s.range.top, col: s.range.left });
    return this.run(`paste:${text.length} chars`, () => this.o.session.paste(this.sheetName, at, text), undefined, at);
  }

  /** Load new bytes into the viewer and put sheet, scroll and selection back. Returns ms. */
  async reload(bytes: Uint8Array, selectRef?: string): Promise<number> {
    const v = this.o.viewer;
    const sheet = v.sheetIndex;
    const off = v.getViewportOffset();
    const sel = selectRef ?? v.selectionState;
    const t0 = performance.now();
    await v.load(bytes.slice().buffer);
    if (v.sheetIndex !== sheet && sheet < v.sheetCount) await v.goToSheet(sheet);
    await v.setViewportOffset(off);
    if (sel) v.setSelection(sel);
    this.lastView = "";
    return performance.now() - t0;
  }

  async undo(): Promise<void> {
    if (this.busy || !this.o.session.canUndo) return;
    this.busy = true;
    try {
      const b = await this.o.session.undo();
      if (b) {
        const ms = await this.reload(b);
        this.status(`Undone · redraw ${ms.toFixed(0)} ms`);
      }
      this.o.onHistoryChange?.(this.o.session.canUndo, this.o.session.canRedo);
    } finally {
      this.busy = false;
    }
  }

  async redo(): Promise<void> {
    if (this.busy || !this.o.session.canRedo) return;
    this.busy = true;
    try {
      const b = await this.o.session.redo();
      if (b) {
        const ms = await this.reload(b);
        this.status(`Redone · redraw ${ms.toFixed(0)} ms`);
      }
      this.o.onHistoryChange?.(this.o.session.canUndo, this.o.session.canRedo);
    } finally {
      this.busy = false;
    }
  }
}
