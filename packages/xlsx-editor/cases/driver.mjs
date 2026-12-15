// Random XLSX edit sequences for the property tests (docs/stories/properties.md): XlsxEditSession,
// as the grid drives it, with IronCalc in-process (test/helpers.ts InProcessEngine): typed values
// and formulas, row and column inserts and deletes, formats, merges, fills, sheets, sort, filter,
// notes, undo and redo. A refused step must leave the bytes as they were.
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import fc from "fast-check";
import { XlsxEditSession } from "../dist/src/session.js";
import { InProcessEngine } from "../dist/test/helpers.js";

const here = path.dirname(fileURLToPath(import.meta.url));
const FIX = path.resolve(here, "../../opc-patch/test/fixtures");
export const FILES = ["xlsx-012-formulas-names.xlsx", "xlsx-003-merged-cells-widths.xlsx", "xlsx-014-sheets-tabs.xlsx", "xlsx-001-number-formats.xlsx", "xlsx-002-cell-borders.xlsx", "xlsx-004-alignment.xlsx", "xlsx-005-fills-font-colour.xlsx", "xlsx-008-frozen-hidden.xlsx", "xlsx-013-rich-text.xlsx"];
export const read = (f) => new Uint8Array(fs.readFileSync(path.join(FIX, f)));

export const A1 = (row, col) => {
  let s = "";
  for (let c = col; c > 0; c = Math.floor((c - 1) / 26)) s = String.fromCharCode(65 + ((c - 1) % 26)) + s;
  return `${s}${row}`;
};
const range = fc.record({ top: fc.integer({ min: 1, max: 14 }), left: fc.integer({ min: 1, max: 8 }), h: fc.integer({ min: 0, max: 2 }), w: fc.integer({ min: 0, max: 2 }) }).map(({ top, left, h, w }) => ({ top, left, bottom: top + h, right: left + w }));
export const input = fc.oneof(
  fc.integer({ min: -100000, max: 100000 }).map(String),
  fc.double({ min: -1e6, max: 1e6, noNaN: true, noDefaultInfinity: true }).map((d) => String(Math.round(d * 1000) / 1000)),
  fc.string({ unit: fc.constantFrom("a", "Z", " ", "&", "<", ">", '"', "'", "中", "文", "é", "1", "😀"), minLength: 1, maxLength: 8 }),
  fc.constantFrom("=SUM(C7:C8)", "=A1*2", '=B2&"x"', "15%", "", "TRUE", "=1/0", "=IF(A1>0,1,2)", "=AVERAGE(B2:B9)", "2026-12-14"),
);
export const command = fc.oneof(
  { weight: 5, arbitrary: fc.record({ k: fc.constant("edit"), row: fc.integer({ min: 1, max: 16 }), col: fc.integer({ min: 1, max: 9 }), input }) },
  { weight: 2, arbitrary: fc.record({ k: fc.constantFrom("rows", "cols"), at: fc.integer({ min: 1, max: 14 }), count: fc.integer({ min: 1, max: 2 }), del: fc.boolean() }) },
  { weight: 2, arbitrary: fc.record({ k: fc.constant("style"), r: range, what: fc.constantFrom("bold", "italic", "fill", "nofill") }) },
  { weight: 1, arbitrary: fc.record({ k: fc.constantFrom("merge", "unmerge"), r: range }) },
  { weight: 1, arbitrary: fc.record({ k: fc.constantFrom("filldown", "fillright"), r: range }) },
  { weight: 1, arbitrary: fc.record({ k: fc.constant("width"), col: fc.integer({ min: 1, max: 9 }), w: fc.integer({ min: 1, max: 60 }) }) },
  { weight: 1, arbitrary: fc.record({ k: fc.constant("height"), row: fc.integer({ min: 1, max: 16 }), h: fc.integer({ min: 5, max: 90 }) }) },
  { weight: 1, arbitrary: fc.record({ k: fc.constant("hide"), axis: fc.constantFrom("row", "col"), at: fc.integer({ min: 1, max: 9 }), on: fc.boolean() }) },
  { weight: 1, arbitrary: fc.record({ k: fc.constant("freeze"), rows: fc.integer({ min: 0, max: 3 }), cols: fc.integer({ min: 0, max: 3 }) }) },
  { weight: 1, arbitrary: fc.record({ k: fc.constant("sheet"), what: fc.constantFrom("add", "rename", "move", "delete"), to: fc.integer({ min: 0, max: 3 }), name: fc.constantFrom("New", "Data 2", "季度", "A'B") }) },
  { weight: 1, arbitrary: fc.record({ k: fc.constant("note"), row: fc.integer({ min: 1, max: 12 }), col: fc.integer({ min: 1, max: 8 }), text: fc.constantFrom("a note", "", "注释 & <x>") }) },
  { weight: 1, arbitrary: fc.record({ k: fc.constant("paste"), row: fc.integer({ min: 1, max: 12 }), col: fc.integer({ min: 1, max: 8 }), tsv: fc.constantFrom("1\t2\n3\t4", "a\tb", "=A1\t9") }) },
  { weight: 2, arbitrary: fc.constantFrom({ k: "undo" }, { k: "redo" }) },
);
export const sequence = (max = 5) => fc.record({ file: fc.constantFrom(...FILES), cmds: fc.array(command, { minLength: 1, maxLength: max }) });

const refused = (e) => ["RefusedEdit", "CannotMove"].includes(e?.name) || ["RefusedEdit", "CannotMove"].includes(e?.constructor?.name);

/** One step on the first sheet. Returns "refused", "noop" or the result. */
async function step(s, c) {
  const names = await s.sheetNames();
  const sheet = names[0];
  switch (c.k) {
    case "edit":
      return s.edit(sheet, A1(c.row, c.col), c.input);
    case "rows":
    case "cols":
      return s.structural({ axis: c.k === "rows" ? "row" : "col", sheet, at: c.at, count: c.count, delete: c.del });
    case "style":
      return s.setStyle(sheet, c.r, c.what === "fill" ? { fill: "FFFFFF00" } : c.what === "nofill" ? { fill: null } : { [c.what]: true });
    case "merge":
      return s.merge(sheet, c.r);
    case "unmerge":
      return s.unmerge(sheet, c.r);
    case "filldown":
    case "fillright":
      return s.fill(sheet, c.r, c.k === "filldown" ? "down" : "right");
    case "width":
      return s.setColumnWidth(sheet, c.col, c.col, c.w);
    case "height":
      return s.setRowHeight(sheet, c.row, c.row, c.h);
    case "hide":
      return c.axis === "row" ? s.setRowsHidden(sheet, c.at, c.at, c.on) : s.setColumnsHidden(sheet, c.at, c.at, c.on);
    case "freeze":
      return s.freeze(sheet, c.rows, c.cols);
    case "sheet": {
      const name = names[Math.min(names.length - 1, c.to)];
      if (c.what === "add") return s.sheetAction({ kind: "add", name: names.includes(c.name) ? undefined : c.name });
      if (c.what === "rename") return s.sheetAction({ kind: "rename", sheet: name, to: c.name });
      if (c.what === "move") return s.sheetAction({ kind: "move", sheet: name, to: Math.min(names.length - 1, c.to) });
      return s.sheetAction({ kind: "delete", sheet: name });
    }
    case "note":
      return s.note(sheet, c.text ? { kind: (await s.notes(sheet)).has(A1(c.row, c.col)) ? "edit" : "add", ref: A1(c.row, c.col), text: c.text, author: "Prop Tester" } : { kind: "delete", ref: A1(c.row, c.col) });
    case "paste":
      return s.paste(sheet, A1(c.row, c.col), c.tsv);
    case "undo":
      return (await s.undo()) ? "undo" : "noop";
    case "redo":
      return (await s.redo()) ? "redo" : "noop";
  }
}

/** Run one sequence. `each(step info)` runs after every step. */
export async function drive(file, cmds, { each } = {}) {
  const orig = read(file);
  const s = await XlsxEditSession.open(orig, new InProcessEngine());
  const log = [];
  for (const c of cmds) {
    const before = s.bytes;
    let r;
    try {
      r = await step(s, c);
    } catch (e) {
      if (!refused(e)) throw e;
      r = "refused";
      if (s.bytes !== before && !(s.bytes.length === before.length && s.bytes.every((x, i) => x === before[i]))) throw new Error(`a refused ${c.k} changed the bytes`);
    }
    log.push({ c, r: typeof r === "string" ? r : "done" });
    if (each) await each({ s, c, r, before });
  }
  return {
    orig,
    s,
    log,
    save: async () => s.bytes,
    undoAll: async () => { while (s.canUndo) await s.undo(); },
    redoAll: async () => { while (s.canRedo) await s.redo(); },
    dispose: () => s.dispose(),
  };
}
