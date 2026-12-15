/**
 * Review 12, findings 1 and 3: is a formula a save writes one Excel can read?
 *
 * Excel's own documented limits come first (8 192 characters, 64 nested levels, 255 arguments to
 * a function), so a formula past them never reaches a parser or the formula engine. The grammar is
 * fast-formula-parser's (exact-pinned; its dependency parser, which parses without evaluating),
 * not one of ours. It reads neither structured table references (`Table1[[#This Row],[a]]`) nor
 * external ones (`[1]Sheet1!A1`, `'[a.xlsx]S'!A1`): `scan` below only finds those bracket groups
 * (and the limits) and stands each in as `A1`, or drops the external book index, so the grammar
 * still reads the rest; a bracket group it cannot close is left in, and the grammar rejects it.
 * References must lie inside A1:XFD1048576, and a name may not have the shape of a cell (`A0`,
 * `A1..A2`, `XFE1`): Excel reads those as undefined names (#NAME?).
 */
import { createRequire } from "node:module";

interface DepParserT { parse(text: string, position: { sheet: string; row: number; col: number }): unknown }
const FormulaParser = createRequire(import.meta.url)("fast-formula-parser") as { DepParser: new (c: { onVariable: () => null }) => DepParserT };

export const MAX_LENGTH = 8192;
export const MAX_NESTING = 64;
export const MAX_ARGUMENTS = 255;
const MAX_ROW = 1048576, MAX_COL = 16384;

const dep = new FormulaParser.DepParser({ onVariable: () => null });

/** Why Excel cannot read the formula (text without "="), or null when it can. */
export function formulaIssue(f: string): string | null {
  if (f.length > MAX_LENGTH) return `longer than ${MAX_LENGTH} characters`;
  const s = scan(f);
  if (typeof s === "string") return s;
  try {
    dep.parse(s.text, { sheet: "Sheet1", row: 1, col: 1 });
  } catch {
    return "not Excel formula syntax";
  }
  for (const r of s.refs) if (!refInSheet(r)) return `a reference outside A1:XFD1048576 (${r.slice(0, 20)})`;
  return null;
}

/**
 * One pass over the formula outside its strings: the nesting and argument limits, the bracket
 * groups replaced, and each bare operand word that could be a reference (for refInSheet).
 */
function scan(f: string): { text: string; refs: string[] } | string {
  let out = "", depth = 0, braces = 0;
  const args: number[] = [], refs: string[] = [];
  for (let i = 0; i < f.length; ) {
    const c = f[i]!;
    if (c === '"') {
      const j = close(f, i, '"');
      out += f.slice(i, j);
      i = j;
    } else if (c === "'") {
      // A quoted sheet name; an external book in it ('[a.xlsx]S'!) is dropped.
      const j = close(f, i, "'");
      out += f.slice(i, j).replace(/^'([^']*?)\[[^\]]*\]/, "'$1");
      i = j;
    } else if (c === "[") {
      const j = group(f, i);
      if (j < 0) return "unbalanced brackets in a reference";
      const g = f.slice(i, j);
      if (/^\[(?:\d+|'[^']*')\]$/.test(g)) {
        // An external book index or path: [1]Sheet1!A1, [1]!Name.
        i = f[j] === "!" && !/[\w.]$/.test(out) ? j + 1 : j;
      } else {
        // A structured reference: the table name before it goes too.
        out = out.replace(/[\p{L}\p{N}_.\\]*$/u, "") + "A1";
        i = j;
      }
    } else if (c === "(") {
      if (++depth > MAX_NESTING) return `nested deeper than ${MAX_NESTING} levels`;
      args.push(1);
      out += c;
      i++;
    } else if (c === ")") {
      depth--;
      args.pop();
      out += c;
      i++;
    } else if (c === "{" || c === "}") {
      braces += c === "{" ? 1 : -1;
      out += c;
      i++;
    } else if (c === "," && !braces && args.length) {
      if (++args[args.length - 1]! > MAX_ARGUMENTS) return `a function with more than ${MAX_ARGUMENTS} arguments`;
      out += c;
      i++;
    } else {
      const m = /^[$\p{L}\p{N}_.\\:]+/u.exec(f.slice(i, i + 300));
      if (m) {
        const word = m[0];
        // A function name is followed by "(", a sheet by "!": neither is a reference.
        if (f[i + word.length] !== "(" && f[i + word.length] !== "!" && !/[\p{L}\p{N}_.]$/u.test(out)) refs.push(word);
        out += word;
        i += word.length;
      } else {
        out += c;
        i++;
      }
    }
  }
  return { text: out, refs };
}

/** The index after the closing quote at i (a doubled quote is one quote in the text). */
function close(f: string, i: number, q: string): number {
  for (let j = i + 1; j < f.length; j++) {
    if (f[j] === q) {
      if (f[j + 1] === q) j++;
      else return j + 1;
    }
  }
  return f.length;
}

/** The index after the bracket group opening at i, or -1. Inside, `'` escapes the next character
 * (a structured reference's own escape) except in an external path ['file:///…']. */
function group(f: string, i: number): number {
  if (f[i + 1] === "'") {
    const j = f.indexOf("']", i + 2);
    return j < 0 ? -1 : j + 2;
  }
  let n = 0;
  for (let j = i; j < f.length; j++) {
    if (f[j] === "'" && n > 0) j++;
    else if (f[j] === "[") n++;
    else if (f[j] === "]" && --n === 0) return j + 1;
  }
  return -1;
}

const col = (l: string) => [...l.toUpperCase()].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
/** An operand word: a cell, a column or row range, a name. */
function refInSheet(word: string): boolean {
  const parts = word.split(":");
  const cell = /^\$?([A-Za-z]{1,3})\$?(\d+)$/;
  // A name in the shape of a cell: row 0, a column past XFD, or a cell with dots after it.
  for (const p of parts) {
    const m = cell.exec(p);
    if (m && (col(m[1]!) > MAX_COL || Number(m[2]) < 1 || Number(m[2]) > MAX_ROW)) return false;
    if (/^\$?[A-Za-z]{1,3}\$?\d+\./.test(p)) return false;
  }
  if (parts.length === 2) {
    const rows = parts.every((p) => /^\$?\d+$/.test(p)), cols = parts.every((p) => /^\$?[A-Za-z]{1,3}$/.test(p));
    if (rows && parts.some((p) => Number(p.replace("$", "")) < 1 || Number(p.replace("$", "")) > MAX_ROW)) return false;
    if (cols && parts.some((p) => col(p.replace("$", "")) > MAX_COL)) return false;
  }
  return true;
}
