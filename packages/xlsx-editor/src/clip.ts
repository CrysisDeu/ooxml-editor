/**
 * Whole-column (D:E) and whole-row (1:2) ranges, cut to the used part of the
 * workbook before IronCalc sees them. Engine side only: the file keeps the text
 * the user wrote.
 *
 * Why: IronCalc 0.9.1 (and its main branch, 2026-12) walks all 1,048,576 rows of
 * a whole column for VLOOKUP, MATCH, LOOKUP, COUNTA, MAX and friends, about
 * 200 ms per formula cell. It already cuts these ranges to the sheet's used area
 * for SUMIF/COUNTIF (functions/statistical/if_ifs.rs), but not for these.
 *
 * Only a range that is a whole argument of one of the functions below is cut,
 * and only in an argument where empty cells past the data cannot change the
 * result. The cut keeps one empty row (column) past the data, so an exact
 * lookup of an empty value still finds an empty cell. Functions that count or
 * address empty cells (ROWS, INDEX, COUNTBLANK, OFFSET, ROW) are never cut.
 */
import { colName } from "./a1.js";
import { scanFormula } from "./refs.js";

/** Function -> 0-based argument positions that may be cut ("all" = every argument). */
const CUT: Record<string, readonly number[] | "all"> = {
  VLOOKUP: [1],
  HLOOKUP: [1],
  MATCH: [1],
  LOOKUP: [1, 2],
  COUNT: "all",
  COUNTA: "all",
  MAX: "all",
  MIN: "all",
  MAXA: "all",
  MINA: "all",
  AVERAGE: "all",
  AVERAGEA: "all",
  SUMPRODUCT: "all",
  MEDIAN: "all",
  LARGE: [0],
  SMALL: [0],
};

const NAME_CHAR = /[A-Za-z0-9._]/;

/**
 * `formula` as IronCalc shows it ("=VLOOKUP(A4,$D:$E,2,0)"). `rows` and `cols`
 * are the last row and column a cut range keeps. Returns the text unchanged
 * when nothing is cut.
 */
export function clipWholeRanges(formula: string, rows: number, cols: number): string {
  if (!formula.startsWith("=") || !/:/.test(formula)) return formula;
  const scan = scanFormula(formula);
  const pieces = scan.pieces.filter((p) => p.ref.kind === "cols" || p.ref.kind === "rows");
  if (!pieces.length) return formula;
  const stack: { name: string; arg: number }[] = [];
  const cuts: { start: number; end: number; text: string }[] = [];
  let k = 0;
  const n = formula.length;
  const nextNonSpace = (j: number) => {
    while (j < n && formula[j] === " ") j++;
    return formula[j];
  };
  const prevNonSpace = (j: number) => {
    while (j >= 0 && formula[j] === " ") j--;
    return formula[j];
  };
  for (let i = 0; i < n; ) {
    const p = pieces[k];
    if (p && i === p.start) {
      const top = stack[stack.length - 1];
      const allowed = top && CUT[top.name];
      const whole = ["(", ","].includes(prevNonSpace(i - 1) ?? "") && [",", ")"].includes(nextNonSpace(p.end) ?? "");
      if (top && allowed && whole && (allowed === "all" || allowed.includes(top.arg))) {
        const r = p.ref;
        const body =
          r.kind === "cols"
            ? `${r.a.abs ? "$" : ""}${colName(r.a.n)}$1:${r.b.abs ? "$" : ""}${colName(r.b.n)}$${rows}`
            : r.kind === "rows"
              ? `$A${r.a.abs ? "$" : ""}${r.a.n}:$${colName(cols)}${r.b.abs ? "$" : ""}${r.b.n}`
              : "";
        if (body) cuts.push({ start: p.start, end: p.end, text: p.prefix + body });
      }
      i = p.end;
      k++;
      continue;
    }
    const ch = formula[i]!;
    if (ch === '"' || ch === "'") {
      // A string literal, or a quoted sheet name outside a reference piece.
      let j = i + 1;
      while (j < n && !(formula[j] === ch && formula[j + 1] !== ch)) j += formula[j] === ch ? 2 : 1;
      i = j + 1;
      continue;
    }
    if (ch === "(") {
      let s = i;
      while (s > 0 && NAME_CHAR.test(formula[s - 1]!)) s--;
      stack.push({ name: formula.slice(s, i).toUpperCase().replace(/^_XL(FN|WS)\./, ""), arg: 0 });
    } else if (ch === "{") stack.push({ name: "{", arg: 0 });
    else if (ch === ")" || ch === "}") stack.pop();
    else if (ch === "," && stack.length) stack[stack.length - 1]!.arg++;
    i++;
  }
  if (!cuts.length) return formula;
  let out = "";
  let at = 0;
  for (const c of cuts) {
    out += formula.slice(at, c.start) + c.text;
    at = c.end;
  }
  return out + formula.slice(at);
}
