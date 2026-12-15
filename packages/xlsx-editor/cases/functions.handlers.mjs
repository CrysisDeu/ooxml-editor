// Handlers for the Excel function case tables in docs/stories/xlsx.md ("Worksheet functions").
// Each row is one example from the function's page on support.microsoft.com: Microsoft says to
// paste its example table at A1 of a new worksheet, and prints the result of each formula. The
// tables, as printed, are in functions.examples.json (key "<page>#<n>", n = the n-th formula on
// the page); the row's expect cell carries Microsoft's printed result.
//
// Words:
//   actions  example <page>#<n>       put Microsoft's example table in, the way the context says
//   expects  result "<printed text>"  the formula cell's value, in the bytes the editor saves,
//                                     reads as Microsoft printed it (expected.mjs: rounding to the
//                                     printed decimals, $ , % are display, dates are serials)
// Contexts (each a different way a person gets to the same result):
//   paste        the table pasted at Sheet1!A1, one step (what the page tells you to do)
//   type         every cell typed one by one, in reading order (each step recalculates)
//   formula-first  the formula typed first, then the data pasted (the formula recalculates when
//                the cells it reads arrive)
//   rows-above   pasted, then 3 rows inserted above row 1 (references move down, same result)
//   cols-left    pasted, then 2 columns inserted before A (references move right, same result)
//   renamed      pasted, then Sheet1 renamed to "My Data" (same result)
//   undo-redo    pasted, undone, redone (same result)
//   reopen       pasted, saved, opened again, then an unrelated cell (Z200) typed (the engine
//                starts from the saved file; same result)
//   sheet2       the table pasted at A1 of the second sheet instead
//   moved        pasted, then Sheet1 moved after Sheet2 (same result)
//   added-sheet  pasted, then a new sheet added (same result)
//   rows-below   pasted, then 4 rows inserted far below the table, at row 300 (same result)
//   cols-right   pasted, then 3 columns inserted far right of it, at column BH (same result)
//   other-edit   pasted, then a far cell (AZ500) typed and cleared again (same result)
//   rows-back    pasted, 2 rows inserted above row 1, then deleted again (references come back)
//   cols-back    pasted, 2 columns inserted before A, then deleted again
//   history      pasted, a far cell typed, both undone, both redone
//   rename-back  pasted, Sheet1 renamed to "A B" (a name that needs quotes), then back to Sheet1
//   paste-twice  the table pasted, then pasted again over itself (formulas over formulas)
//   sheet-first  pasted, a new sheet added and moved before Sheet1
import assert from "node:assert/strict";
import fs from "node:fs";

let D, E, X, A1;
/** Load the editor's modules and the example tables (gridOf needs them). */
export async function mods() {
  if (!D) {
    D = await import("./story-driver.mjs");
    E = await import("./expected.mjs");
    await D.load();
    A1 = await import("../dist/src/a1.js");
    X = JSON.parse(fs.readFileSync(new URL("./functions.examples.json", import.meta.url), "utf8"));
  }
}

const tsvCell = (c) => (/[\t\n"]/.test(c) ? '"' + c.replace(/"/g, '""') + '"' : c);
const tsv = (grid) => grid.map((r) => r.map(tsvCell).join("\t")).join("\n");

/**
 * Microsoft's table as Excel holds it after the paste: dates in any spelling as dates
 * (expected.mjs asExcelStores); a cell printed as "'=..." is the formula shown as text in the
 * page and typed as a formula when it is the one tested; a criteria cell printed as "=Apple"
 * (database functions) is text, as the page says to type it.
 */
export function gridOf(ex) {
  const grid = ex.grid.map((r) => [...r]);
  while (grid.length < ex.row) grid.push([]);
  while (grid[ex.row - 1].length < ex.col) grid[ex.row - 1].push("");
  const f = new Set(ex.fcells.map(([r, c]) => `${r},${c}`));
  for (let r = 0; r < grid.length; r++)
    for (let c = 0; c < grid[r].length; c++) {
      const v = grid[r][c];
      const isF = f.has(`${r + 1},${c + 1}`);
      if (v.startsWith("'=")) grid[r][c] = isF ? v.slice(1) : v;
      else if (v.startsWith("=") && !isF && /^=(?:"=.*|[A-Za-z][A-Za-z ]*|[<>=]*[\d.]+|[?*~].*)$/.test(v)) grid[r][c] = "'" + v;
      else if (!v.startsWith("=")) grid[r][c] = E.asExcelStores(v);
    }
  for (const [k, v] of Object.entries(ex.cells ?? {})) {
    const a = A1.parseA1(k);
    while (grid.length < a.row) grid.push([]);
    while (grid[a.row - 1].length < a.col) grid[a.row - 1].push("");
    grid[a.row - 1][a.col - 1] = v;
  }
  grid[ex.row - 1][ex.col - 1] = ex.formula;
  return grid;
}

function example(key) {
  const ex = X.examples[key];
  if (!ex) throw new Error(`no example ${key} in functions.examples.json`);
  return { ...ex, grid: X.tables[ex.table] };
}

/** The formula cell's address now (contexts that insert rows or columns move it). */
export const refOf = (st) => A1.toA1({ row: st.ex.row + st.dr, col: st.ex.col + st.dc });

async function paste(st, grid, sheet = st.sheet) {
  const r = await st.s.paste(sheet, "A1", tsv(grid));
  st.last = r;
}

const WAYS = {
  async paste(st, grid) {
    await paste(st, grid);
  },
  async type(st, grid) {
    for (let r = 0; r < grid.length; r++)
      for (let c = 0; c < grid[r].length; c++) {
        if (grid[r][c] === "") continue;
        st.last = await st.s.edit(st.sheet, A1.toA1({ row: r + 1, col: c + 1 }), grid[r][c]);
      }
  },
  async "formula-first"(st, grid, ex) {
    st.last = await st.s.edit(st.sheet, A1.toA1({ row: ex.row, col: ex.col }), ex.formula);
    await paste(st, grid);
  },
  async "rows-above"(st, grid) {
    await paste(st, grid);
    st.last = await st.s.structural({ axis: "row", sheet: st.sheet, at: 1, count: 3, delete: false });
    st.dr = 3;
  },
  async "cols-left"(st, grid) {
    await paste(st, grid);
    st.last = await st.s.structural({ axis: "col", sheet: st.sheet, at: 1, count: 2, delete: false });
    st.dc = 2;
  },
  async renamed(st, grid) {
    await paste(st, grid);
    st.last = await st.s.sheetAction({ kind: "rename", sheet: st.sheet, to: "My Data" });
    st.sheet = "My Data";
  },
  async "undo-redo"(st, grid) {
    await paste(st, grid);
    assert.ok(await st.s.undo(), "undo");
    assert.ok(await st.s.redo(), "redo");
  },
  async sheet2(st, grid) {
    st.sheet = "Sheet2";
    await paste(st, grid);
  },
  async moved(st, grid) {
    await paste(st, grid);
    st.last = await st.s.sheetAction({ kind: "move", sheet: st.sheet, to: 1 });
  },
  async "added-sheet"(st, grid) {
    await paste(st, grid);
    st.last = await st.s.sheetAction({ kind: "add" });
  },
  async "rows-below"(st, grid) {
    await paste(st, grid);
    st.last = await st.s.structural({ axis: "row", sheet: st.sheet, at: 300, count: 4, delete: false });
  },
  async "cols-right"(st, grid) {
    await paste(st, grid);
    st.last = await st.s.structural({ axis: "col", sheet: st.sheet, at: 60, count: 3, delete: false });
  },
  async "other-edit"(st, grid) {
    await paste(st, grid);
    await st.s.edit(st.sheet, "AZ500", "7");
    st.last = await st.s.edit(st.sheet, "AZ500", "");
  },
  async "rows-back"(st, grid) {
    await paste(st, grid);
    await st.s.structural({ axis: "row", sheet: st.sheet, at: 1, count: 2, delete: false });
    st.last = await st.s.structural({ axis: "row", sheet: st.sheet, at: 1, count: 2, delete: true });
  },
  async "cols-back"(st, grid) {
    await paste(st, grid);
    await st.s.structural({ axis: "col", sheet: st.sheet, at: 1, count: 2, delete: false });
    st.last = await st.s.structural({ axis: "col", sheet: st.sheet, at: 1, count: 2, delete: true });
  },
  async history(st, grid) {
    await paste(st, grid);
    await st.s.edit(st.sheet, "AZ500", "7");
    assert.ok(await st.s.undo(), "undo");
    assert.ok(await st.s.undo(), "undo");
    assert.ok(await st.s.redo(), "redo");
    assert.ok(await st.s.redo(), "redo");
  },
  async "rename-back"(st, grid) {
    await paste(st, grid);
    await st.s.sheetAction({ kind: "rename", sheet: st.sheet, to: "A B" });
    st.last = await st.s.sheetAction({ kind: "rename", sheet: "A B", to: st.sheet });
  },
  async "paste-twice"(st, grid) {
    await paste(st, grid);
    await paste(st, grid);
  },
  async "sheet-first"(st, grid) {
    await paste(st, grid);
    const r = await st.s.sheetAction({ kind: "add" });
    const added = (await st.s.sheetNames()).find((n) => n !== "Sheet1" && n !== "Sheet2");
    st.last = await st.s.sheetAction({ kind: "move", sheet: added ?? r.cell.sheet, to: 0 });
  },
  async reopen(st, grid) {
    await paste(st, grid);
    const bytes = st.s.bytes;
    st.s.dispose();
    st.s = await D.openSession(bytes);
    st.last = await st.s.edit(st.sheet, "Z200", "1");
  },
};

async function setup(_env, _row, name) {
  await mods();
  return { name, s: await D.openSession(await D.blank()), sheet: "Sheet1", dr: 0, dc: 0 };
}
export const contexts = Object.fromEntries(Object.keys(WAYS).map((k) => [k, { setup, teardown: (st) => st.s.dispose() }]));

export const actions = {
  async example(st, arg) {
    const ex = example(arg.trim());
    st.ex = ex;
    await WAYS[st.name](st, gridOf(ex), ex);
  },
};

/**
 * Functions Excel stores with the _xlfn. prefix ("future functions"): [MS-XLSX] 2.2.2 Formulas,
 * https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/5d1b6d44-6fc1-4ecd-8fef-0b27406cc2bf
 * Without the prefix Excel does not know the name and shows #NAME? when it recalculates. FILTER,
 * SORT and PY are stored as _xlfn._xlws.<name>.
 */
export const FUTURE = new Set(
  ("ACOT ACOTH AGGREGATE ARABIC BASE BETA.DIST BETA.INV BINOM.DIST BINOM.DIST.RANGE BINOM.INV BITAND BITLSHIFT BITOR BITRSHIFT BITXOR BYCOL BYROW " +
    "CEILING.MATH CEILING.PRECISE CHISQ.DIST CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT CHISQ.TEST CHOOSECOLS CHOOSEROWS COMBINA CONCAT CONFIDENCE.NORM CONFIDENCE.T " +
    "COT COTH COVARIANCE.P COVARIANCE.S CSC CSCH DAYS DECIMAL DROP ERF.PRECISE ERFC.PRECISE EXPAND EXPON.DIST F.DIST F.DIST.RT F.INV F.INV.RT F.TEST FIELDVALUE " +
    "FILTERXML FLOOR.MATH FLOOR.PRECISE FORECAST.ETS FORECAST.ETS.CONFINT FORECAST.ETS.SEASONALITY FORECAST.ETS.STAT FORECAST.LINEAR FORMULATEXT GAMMA GAMMA.DIST " +
    "GAMMA.INV GAMMALN.PRECISE GAUSS HSTACK HYPGEOM.DIST IFNA IFS IMCOSH IMCOT IMCSC IMCSCH IMSEC IMSECH IMSINH IMTAN ISFORMULA ISOMITTED ISOWEEKNUM LAMBDA LET " +
    "LOGNORM.DIST LOGNORM.INV MAKEARRAY MAP MAXIFS MINIFS MODE.MULT MODE.SNGL MUNIT NEGBINOM.DIST NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV NUMBERVALUE PDURATION " +
    "PERCENTILE.EXC PERCENTILE.INC PERCENTRANK.EXC PERCENTRANK.INC PERMUTATIONA PHI POISSON.DIST PQSOURCE PYTHON_STR PYTHON_TYPE PYTHON_TYPENAME QUARTILE.EXC " +
    "QUARTILE.INC QUERYSTRING RANDARRAY RANK.AVG RANK.EQ REDUCE RRI SCAN SEC SECH SEQUENCE SHEET SHEETS SKEW.P SORTBY STDEV.P STDEV.S SWITCH T.DIST T.DIST.2T " +
    "T.DIST.RT T.INV T.INV.2T T.TEST TAKE TEXTAFTER TEXTBEFORE TEXTJOIN TEXTSPLIT TOCOL TOROW UNICHAR UNICODE UNIQUE VAR.P VAR.S VSTACK WEBSERVICE WEIBULL.DIST " +
    "WRAPCOLS WRAPROWS XLOOKUP XOR Z.TEST").split(" "),
);
const XLWS = new Set(["FILTER", "SORT", "PY"]);

/** Function names in a file formula that lack the prefix Excel needs: [] when Excel reads them all. */
export function missingPrefixes(fileFormula) {
  const out = [];
  const f = fileFormula.replace(/"(?:[^"]|"")*"/g, '""');
  for (const m of f.matchAll(/(?<![\w.])((?:_xlfn\.)?(?:_xlws\.)?)([A-Za-z][\w.]*)(?=\()/g)) {
    const name = m[2].toUpperCase();
    const want = XLWS.has(name) ? "_xlfn._xlws." : FUTURE.has(name) ? "_xlfn." : "";
    if (want && m[1].toLowerCase() !== want.toLowerCase()) out.push(`saved as ${m[1]}${m[2]}(, Excel needs ${want}${name}(`);
  }
  return out;
}

async function cellXml(st, ref) {
  const pkg = await (await import("@ooxml-editor/opc-patch")).openPackage(st.s.bytes);
  const m = await import("../dist/src/workbook.js");
  const wb = await m.readWorkbook(pkg);
  const sh = wb.sheets.find((s) => s.name === st.sheet);
  const xml = await pkg.readText(sh.part);
  const c = new RegExp(`<c r="${ref}"[^>]*?(?:/>|>[\\s\\S]*?</c>)`).exec(xml);
  return { cell: c?.[0] ?? "", pkg };
}

export const expects = {
  /** The saved formula names every function the way Excel reads it ([MS-XLSX] future functions). */
  async "excel-name"(st) {
    const ref = refOf(st);
    const got = await D.savedCell(st.s.bytes, st.sheet, ref);
    assert.ok(got.f, `${ref} holds no formula`);
    const miss = missingPrefixes(got.f.text);
    assert.equal(miss.length, 0, `Excel shows #NAME? on open: ${miss.join("; ")}`);
  },
  /**
   * The formula returns more than one value, so Excel spills it into the cells next to it and
   * saves it as a dynamic array: <f t="array" ref="(the spill range)"> on a cell with cm= pointing
   * at the dynamic-array metadata ([MS-XLSX] 2.6.157 XLDAPR; ECMA-376 18.3.1.40 f).
   */
  async spills(st) {
    const ref = refOf(st);
    const { cell } = await cellXml(st, ref);
    assert.match(cell, /<f[^>]*\bt="array"[^>]*\bref="[A-Z]+\d+:[A-Z]+\d+"/, `${ref} is not saved as a spilled array: ${cell.slice(0, 200)}`);
    assert.match(cell, /^<c [^>]*\bcm="\d+"/, `${ref} carries no dynamic-array metadata (cm=)`);
  },
  async result(st, arg) {
    const want = JSON.parse(arg);
    const ref = refOf(st);
    const why = st.s.untrusted.get(`${st.sheet}!${ref}`);
    assert.equal(why, undefined, `the editor marks ${ref} "not recalculated" (${why?.join(", ")})`);
    const got = await D.savedCell(st.s.bytes, st.sheet, ref);
    assert.ok(got.f, `${ref} holds no formula`);
    const miss = E.mismatch(got, want);
    assert.equal(miss, null, `${st.ex.formula} at ${ref}: ${miss}`);
  },
};
