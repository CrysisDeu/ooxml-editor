#!/usr/bin/env node
/**
 * Cross-check refs.ts against IronCalc's own insertRows/deleteRows/insertColumns/
 * deleteColumns on every formula of a folder of .xlsx files. IronCalc is only the
 * oracle here; the editor never takes formula text from it.
 * usage: node test/oracle.mjs <dir>...   (after tsc -b)
 */
import fs from "node:fs";
import { createRequire } from "node:module";
import { initSync, Model } from "@ironcalc/wasm-xlsx";
import { openPackage } from "@ooxml-editor/opc-patch";
import { readWorkbook } from "../dist/src/workbook.js";
import { shiftFormula, translateFormula, shiftIndex, CannotMove } from "../dist/src/refs.js";
import { parseA1, toA1 } from "../dist/src/a1.js";

const require = createRequire(import.meta.url);
initSync({ module: fs.readFileSync(require.resolve("@ironcalc/wasm-xlsx/wasm_bg.wasm")) });
const norm = (s) => s.replace(/^=/, "").replace(/_xl(fn|ws)\./gi, "").replace(/@/g, "").replace(/\s+/g, "").replace(/^\((.*)\)$/, "$1").replace(/^\+/, "").toUpperCase();

let same = 0, differ = 0, refused = 0, skipped = 0;
const samples = [];
for (const dir of process.argv.slice(2)) {
  for (const f of fs.readdirSync(dir).filter((x) => x.endsWith(".xlsx")).sort()) {
    if (/StructuredRefs-lots|VLookupFullColumn/.test(f)) continue;
    const bytes = new Uint8Array(fs.readFileSync(`${dir}/${f}`));
    let wb;
    try { wb = await readWorkbook(await openPackage(bytes)); } catch { continue; }
    if (![...wb.sheets].some((s) => [...s.cells.values()].some((c) => c.f))) continue;
    const order = wb.sheets.map((s) => s.name);
    for (const op of [{ axis: "row", at: 3, count: 2, delete: false }, { axis: "row", at: 2, count: 1, delete: true }, { axis: "col", at: 2, count: 1, delete: false }, { axis: "col", at: 3, count: 2, delete: true }]) {
      const sheet = wb.sheets[0];
      let m;
      try { m = Model.fromXlsx(bytes, "w", "en", "UTC", "en"); } catch { break; }
      const names = m.getWorksheetsProperties().map((p) => p.name);
      const si = names.indexOf(sheet.name);
      if (si < 0) { m.free(); break; }
      const o = { ...op, sheet: sheet.name };
      try {
        if (op.axis === "row") op.delete ? m.deleteRows(si, op.at, op.count) : m.insertRows(si, op.at, op.count);
        else op.delete ? m.deleteColumns(si, op.at, op.count) : m.insertColumns(si, op.at, op.count);
      } catch { m.free(); continue; }
      for (const sh of wb.sheets) {
        const idx = names.indexOf(sh.name);
        if (idx < 0) continue;
        const masters = new Map();
        for (const c of sh.cells.values()) if (c.f?.t === "shared" && c.f.text) masters.set(c.f.si, c);
        for (const c of sh.cells.values()) {
          if (!c.f || c.f.t === "array" || c.f.t === "dataTable") continue;
          let text = c.f.text;
          if (c.f.t === "shared" && !text) {
            const mc = masters.get(c.f.si);
            if (!mc) continue;
            text = translateFormula(mc.f.text, c.row - mc.row, c.col - mc.col);
          }
          let mine;
          try { mine = shiftFormula(text, o, { formulaSheet: sh.name, sheetOrder: order }); } catch (e) { if (e instanceof CannotMove) { refused++; continue; } throw e; }
          // Where did the cell go?
          let { row, col } = c;
          if (sh.name === sheet.name) {
            const k = op.axis === "row" ? shiftIndex(row, o) : shiftIndex(col, o);
            if (k === null) continue;
            if (op.axis === "row") row = k; else col = k;
          }
          const theirs = m.getCellContent(idx, row, col);
          if (!theirs.startsWith("=")) { skipped++; continue; }
          if (norm(mine) === norm(theirs)) same++;
          else { differ++; samples.push({ f, sheet: sh.name, cell: toA1({ row, col }), op: `${op.delete ? "del" : "ins"} ${op.axis} ${op.at}x${op.count}`, file: text, mine, ironcalc: theirs }); }
        }
      }
      m.free();
    }
  }
}
console.log(JSON.stringify({ same, differ, refused, skipped }, null, 1));
const noParen = (s) => norm(s).replace(/[()]/g, "");
const real = samples.filter((s) => noParen(s.mine) !== noParen(s.ironcalc) && !/\[/.test(s.file));
const byFile = {}; for (const s of real) byFile[s.f] = (byFile[s.f] || 0) + 1;
console.log("differ, ignoring parentheses and structured refs:", real.length, JSON.stringify(byFile));
if (process.env.ALL) for (const s of real) console.log(JSON.stringify(s));
void parseA1;
