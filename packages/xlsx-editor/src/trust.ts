/**
 * Which formula cells we must NOT recalculate with IronCalc.
 *
 * A cell in this set keeps its cached <v> after an edit, and the editor marks it
 * "not recalculated" and sets fullCalcOnLoad so Excel recomputes it on open.
 * The list comes from the XLSX spike (19,745 POI formula cells compared against
 * Excel's cached values): see docs/handover/b2.md "Wrong-formula policy".
 */
import type { CellValue, WorkbookXml } from "./workbook.js";
import { cachedValue, cellKey, sameValue } from "./workbook.js";

export type UntrustReason =
  | "text-function"
  | "3d-reference"
  | "external-reference"
  | "structured-reference"
  | "constant-name"
  | "dynamic-array"
  | "iterative-calc"
  | "engine-error"
  | "differs-from-file"
  | "engine-unavailable"
  | "volatile"
  | "hidden-rows";

export const REASON_TEXT: Record<UntrustReason, string> = {
  "text-function": "uses TEXT(), which the engine formats differently from Excel",
  "3d-reference": "uses a 3-D reference (Sheet1:Sheet3!A1), not supported by the engine",
  "external-reference": "refers to another workbook",
  "structured-reference": "uses a table reference (Table[Column])",
  "constant-name": "uses a name defined as a constant, which the engine cannot resolve",
  "dynamic-array": "is a dynamic-array formula",
  "iterative-calc": "the workbook uses iterative calculation",
  "engine-error": "the engine returns an error Excel did not",
  "differs-from-file": "the engine's value differs from the value Excel saved",
  "engine-unavailable": "the formula engine is not available for this file",
  "volatile": "uses a volatile function (NOW, TODAY, RAND, OFFSET, INDIRECT...)",
  "hidden-rows": "uses SUBTOTAL or AGGREGATE, whose value depends on hidden rows, which the engine does not model",
};

const VOLATILE = /\b(NOW|TODAY|RAND|RANDBETWEEN|RANDARRAY|OFFSET|INDIRECT|CELL|INFO)\s*\(/i;
const DYNAMIC = /\b(?:_xlfn\.)?(?:_xlws\.)?(FILTER|SORT|SORTBY|UNIQUE|SEQUENCE|RANDARRAY|ANCHORARRAY)\s*\(|\$?[A-Za-z]{1,3}\$?\d+#/i;
const NAME_CONST = /^\s*=?\s*(-?\d+(\.\d+)?([Ee][+-]?\d+)?|"([^"]|"")*"|TRUE|FALSE|\{[^}]*\})\s*$/i;

/** Formula text with string literals blanked, so patterns do not match inside strings. */
export const stripStrings = (f: string): string => f.replace(/"(?:[^"]|"")*"/g, '""');

/** Pattern reasons for one formula text (file syntax, without the leading "="). */
export function formulaReasons(formula: string, constantNames: ReadonlySet<string>): UntrustReason[] {
  const f = stripStrings(formula);
  const out: UntrustReason[] = [];
  if (/(^|[^\w.])TEXT\s*\(/i.test(f)) out.push("text-function");
  if (/(?:'[^']*:[^']*'|[A-Za-z_][\w.]*:[A-Za-z_][\w.]*)!/.test(f.replace(/'(?:[^']|'')*'!/g, (m) => (m.includes(":") ? m : "S!")))) out.push("3d-reference");
  if (/\[\d+\]/.test(f)) out.push("external-reference");
  else if (/[A-Za-z_\\][\w.\\]*\[|\[#(This Row|All|Data|Headers|Totals)\]/i.test(f)) out.push("structured-reference");
  if (DYNAMIC.test(f)) out.push("dynamic-array");
  if (VOLATILE.test(f)) out.push("volatile");
  if (constantNames.size) {
    for (const m of f.replace(/'(?:[^']|'')*'!/g, "S!").matchAll(/(?<![\w.!$])([A-Za-z_\\][\w.]*)(?![\w.(!])/g)) {
      if (constantNames.has(m[1]!.toUpperCase())) {
        out.push("constant-name");
        break;
      }
    }
  }
  return out;
}

export function constantNames(wb: WorkbookXml): Set<string> {
  return new Set(wb.definedNames.filter((d) => NAME_CONST.test(d.text)).map((d) => d.name.toUpperCase()));
}

export interface TrustReport {
  /** key "Sheet!A1" -> reasons; every formula cell we will not rewrite. */
  untrusted: Map<string, UntrustReason[]>;
  formulaCells: number;
}

/**
 * baseline: IronCalc's values right after opening (null when the engine is not
 * available). Compared with each formula cell's cached value.
 */
export function classify(wb: WorkbookXml, baseline: Record<string, CellValue> | null, engineSheets: readonly string[] | null): TrustReport {
  const names = constantNames(wb);
  const untrusted = new Map<string, UntrustReason[]>();
  let formulaCells = 0;
  for (const sh of wb.sheets) {
    const masters = new Map<string, string>();
    for (const c of sh.cells.values()) if (c.f?.t === "shared" && c.f.text && c.f.si !== undefined) masters.set(c.f.si, c.f.text);
    for (const c of sh.cells.values()) {
      if (!c.f) continue;
      formulaCells++;
      const key = cellKey(sh.name, c.ref);
      const text = c.f.text || (c.f.si !== undefined ? masters.get(c.f.si) ?? "" : "");
      const reasons = formulaReasons(text, names);
      if (wb.iterate) reasons.push("iterative-calc");
      if (!baseline || !engineSheets?.includes(sh.name)) reasons.push("engine-unavailable");
      else {
        const got = baseline[key];
        const cached = cachedValue(c, wb.sst);
        // The engine's own errors (a function it lacks, a formula it cannot read, a cycle) are not values
        // to write back, even over a cached error (a20 sweep: IronCalc DVAR tests, #N/A cached).
        if (got && got.type === "error" && /^#(ERROR!|NAME\?|N\/IMPL!|CIRC!)$/.test(got.value) && !(cached.type === "error" && cached.value === got.value)) reasons.push("engine-error");
        else if (got && cached.type !== "empty" && !sameValue(cached, got)) reasons.push("differs-from-file");
      }
      if (reasons.length) untrusted.set(key, [...new Set(reasons)]);
    }
  }
  return { untrusted, formulaCells };
}
