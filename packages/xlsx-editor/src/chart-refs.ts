/**
 * Charts that read a sheet's cells follow a row or column insert or delete on it (p-xlsx).
 *
 * A chart's series name, categories and values are formulas in `c:f` (ECMA-376 Part 1, 21.2.2.65; `cx:f`
 * in a chartEx), such as `Sheet1!$B$2:$B$9`. As Excel does, the references to the sheet move with the op
 * (refs.ts shiftFormula, the rule cell formulas use); a range grows or shrinks when the op is inside it.
 * Declared as `chartrefs:<row|col>:<at>:<n>:<sheet>` on the chart root; the harness replays the op on the
 * original's formulas (roundtrip-harness/src/xlsx-chart-refs.ts) and allows nothing else. The cached
 * values (c:numCache) stay: Excel refreshes them from the cells.
 *
 * Refused: a reference the op deletes whole (Excel writes #REF! into the chart), and a 3-D reference.
 */
import type { OpcPackage, TextEdit } from "@ooxml-editor/opc-patch";
import { CHART_PART, escapeText, local } from "./a1.js";
import { CannotMove, shiftFormula, type StructOp } from "./refs.js";
import { textOf, type WorkbookXml } from "./workbook.js";

export async function planChartRefs(pkg: OpcPackage, wb: WorkbookXml, op: StructOp): Promise<{ part: string; edits: TextEdit[]; declared: string; keys: string[] }[]> {
  const out: { part: string; edits: TextEdit[]; declared: string; keys: string[] }[] = [];
  const n = op.delete ? -op.count : op.count;
  for (const e of pkg.entries) {
    if (e.directory || !CHART_PART.test(e.name)) continue;
    const idx = await pkg.indexXml(e.name);
    const edits: TextEdit[] = [];
    for (const f of idx.elements) {
      if (local(f.name) !== "f" || f.selfClosing) continue;
      const was = textOf(idx, f);
      let now: string;
      try {
        now = shiftFormula(was, op, { formulaSheet: null, sheetOrder: wb.allSheetNames });
      } catch (x) {
        throw x instanceof CannotMove ? new CannotMove(`A chart's data (${was}): ${x.message}; inserting or deleting is not supported then.`) : x;
      }
      if (now === was) continue;
      if (/#REF!/i.test(now) && !/#REF!/i.test(was)) throw new CannotMove(`A chart uses data the op deletes (${was}); Excel would show #REF! in the chart, so it is not supported.`);
      edits.push({ start: f.contentStart, end: f.contentEnd, insert: escapeText(now) });
    }
    if (edits.length) out.push({ part: e.name, edits, declared: idx.elements[0]!.name, keys: [`chartrefs:${op.axis}:${op.at}:${n}:${op.sheet}`] });
  }
  return out;
}
