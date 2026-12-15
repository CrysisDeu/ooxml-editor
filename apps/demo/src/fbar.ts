/**
 * Excel's formula bar: the Name Box (the active cell; type a cell or range and Enter to go
 * there) and the contents of the active cell. Viewer code: in view-only mode it shows what the
 * viewer read; once editing starts, `setSource` gives it the editor's content (formulas as
 * typed) and the commit, so Enter in the bar saves the cell as typing in the cell does.
 */
import type { XlsxViewer } from "@silurus/ooxml/xlsx";

export interface FormulaSource {
  /** The content as typed (a formula with its "="). */
  read(sheet: string, ref: string): Promise<string>;
  /** Save `text` into the cell, then move down (as Enter in the cell). */
  commit(sheet: string, ref: string, text: string): Promise<unknown>;
}

const A1 = /^\$?([A-Za-z]{1,3})\$?(\d{1,7})$/;
const colName = (c: number) => {
  let s = "";
  for (let n = c; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
};

export function mountFormulaBar(viewer: () => XlsxViewer | null, focusGrid: () => void) {
  const name = document.getElementById("namebox") as HTMLInputElement;
  const fx = document.getElementById("fx") as HTMLInputElement;
  let source: FormulaSource | null = null;
  /** The cell the bar shows, and whether the person changed the text since. */
  let at: { sheet: string; ref: string } | null = null;
  let dirty = false;
  let seq = 0;

  const active = () => {
    const v = viewer();
    const a = v?.selectionState?.activeCell;
    if (!v || !a) return null;
    return { sheet: v.sheetNames[v.sheetIndex] ?? "", ref: `${colName(a.col)}${a.row}` };
  };

  /** The viewer's own reading of the active cell (view-only mode). */
  const viewed = (ref: string) => {
    const ctx = viewer()?.getSelectionContext({ maxCells: 10000 });
    if (!ctx || ctx.kind !== "range") return "";
    const cell = ctx.cells.find((c) => `${colName(c.address.col)}${c.address.row}` === ref);
    if (!cell) return "";
    return cell.formula ? `=${cell.formula.replace(/^=/, "")}` : cell.valueType === "empty" ? "" : cell.displayText;
  };

  async function update(): Promise<void> {
    if (dirty && document.activeElement === fx) return; // the person is typing in the bar
    const cell = active();
    const n = ++seq;
    at = cell;
    dirty = false;
    if (document.activeElement !== name) name.value = cell?.ref ?? "";
    if (!cell) return void (fx.value = "");
    const text = source ? await source.read(cell.sheet, cell.ref).catch(() => "") : viewed(cell.ref);
    if (n === seq && !(dirty && document.activeElement === fx)) fx.value = text;
  }

  async function commit(): Promise<void> {
    const cell = at;
    if (!source || !cell || !dirty) return;
    dirty = false;
    await source.commit(cell.sheet, cell.ref, fx.value);
  }

  fx.addEventListener("input", () => (dirty = true));
  fx.addEventListener("keydown", (e) => {
    e.stopPropagation(); // the grid's own keys (typing starts a cell edit) stay out of the bar
    if (e.isComposing) return;
    if (e.key === "Enter") {
      e.preventDefault();
      void commit().then(focusGrid);
    } else if (e.key === "Escape") {
      e.preventDefault();
      dirty = false;
      void update().then(focusGrid);
    }
  });
  // Leaving the bar keeps what was typed, as Excel does when another cell is clicked.
  fx.addEventListener("blur", () => void commit());

  name.addEventListener("keydown", (e) => {
    e.stopPropagation();
    if (e.isComposing) return;
    if (e.key === "Escape") return void ((name.value = at?.ref ?? ""), focusGrid());
    if (e.key !== "Enter") return;
    e.preventDefault();
    const v = viewer();
    const want = name.value.trim().toUpperCase();
    const parts = want.split(":");
    if (!v || parts.length > 2 || !parts.every((p) => A1.test(p))) {
      name.value = at?.ref ?? "";
      return;
    }
    const range = parts.map((p) => p.replace(/\$/g, "")).join(":");
    v.setSelection(range);
    void v.scrollToCell(parts[0]!.replace(/\$/g, ""), { align: "nearest" }).then(() => (name.blur(), focusGrid(), update()));
  });

  return {
    update: () => void update(),
    setSource(s: FormulaSource | null) {
      source = s;
      fx.readOnly = !s;
      void update();
    },
  };
}
