// Shared driver for the XLSX story case tables (docs/stories/xlsx.md). It builds a new, empty
// workbook the way Excel's "Blank workbook" has it (two sheets here, so other-sheet contexts have
// somewhere to go), opens it in the editor's own XlsxEditSession with IronCalc in-process, and
// reads results back from the bytes the editor would save. Nothing here reaches into the editor's
// internals: it calls the same session methods the browser UI calls.
import fs from "node:fs";
import { createRequire } from "node:module";

const require = createRequire(import.meta.url);
let mods;
export async function load() {
  if (mods) return mods;
  const zip = await import("@zip.js/zip.js");
  zip.configure({ useWebWorkers: false });
  const wasm = await import("@ironcalc/wasm-xlsx");
  wasm.initSync({ module: fs.readFileSync(require.resolve("@ironcalc/wasm-xlsx/wasm_bg.wasm")) });
  mods = {
    zip,
    session: await import("../dist/src/session.js"),
    workbook: await import("../dist/src/workbook.js"),
    a1: await import("../dist/src/a1.js"),
    core: await import("../dist/src/engine-core.js"),
    opc: await import("@ooxml-editor/opc-patch"),
    check: await import("@ooxml-editor/roundtrip-harness/dist/src/check.js"),
  };
  return mods;
}

/** IronCalc in the Node process; the browser runs the same IronCalcCore in a worker. */
export class InProcessEngine {
  core = null;
  async open(bytes, watch) {
    this.core = mods.core.IronCalcCore.open(bytes, watch);
    return { sheetNames: this.core.sheetNames, values: this.core.values(watch) };
  }
  async apply(op, watch) {
    return this.core.apply(op, watch);
  }
  async replay(ops, watch) {
    return this.core.replay(ops, watch);
  }
  async content(sheet, ref) {
    return this.core.content(sheet, ref);
  }
  dispose() {
    this.core?.dispose();
    this.core = null;
  }
}

const CT = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>`;
const RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`;
const WB = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><workbookPr/><bookViews><workbookView/></bookViews><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/><sheet name="Sheet2" sheetId="2" r:id="rId2"/></sheets><calcPr calcId="191029"/></workbook>`;
const WBRELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/></Relationships>`;
const SHEET = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><dimension ref="A1"/><sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/><sheetData/><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>`;
const STYLES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><color theme="1"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`;
const SST = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="0" uniqueCount="0"/>`;

let blankBytes;
/** A new workbook: Sheet1 and Sheet2, empty, one default style. */
export async function blank() {
  if (blankBytes) return blankBytes;
  const { zip } = await load();
  const w = new zip.ZipWriter(new zip.Uint8ArrayWriter());
  const parts = { "[Content_Types].xml": CT, "_rels/.rels": RELS, "xl/workbook.xml": WB, "xl/_rels/workbook.xml.rels": WBRELS, "xl/worksheets/sheet1.xml": SHEET, "xl/worksheets/sheet2.xml": SHEET, "xl/styles.xml": STYLES, "xl/sharedStrings.xml": SST };
  for (const [n, t] of Object.entries(parts)) await w.add(n, new zip.TextReader(t));
  blankBytes = await w.close();
  return blankBytes;
}

/** Open bytes in a new editor session (IronCalc in-process). */
export async function openSession(bytes) {
  const m = await load();
  return m.session.XlsxEditSession.open(bytes, new InProcessEngine());
}

/** The value a cell holds in saved bytes: {type, value}; formula text in `f` when there is one. */
export async function savedCell(bytes, sheet, ref) {
  const m = await load();
  const wb = await m.workbook.readWorkbook(await m.opc.openPackage(bytes));
  const sh = wb.sheets.find((s) => s.name === sheet);
  if (!sh) throw new Error(`no sheet ${sheet}`);
  const c = sh.cells.get(ref);
  if (!c) return { type: "empty", value: null };
  return { ...m.workbook.cachedValue(c, wb.sst), f: c.f ?? null };
}

/** Lossless check of one step (the round-trip harness every editor test uses): FAIL rows. */
export async function lossless(before, r) {
  const m = await load();
  const rows = await m.check.checkRoundtrip(before, r.bytes, { edits: r.editSet, added: r.addedParts ?? [], removed: r.removedParts ?? [], reopen: false });
  return rows.filter((x) => x.status === "FAIL");
}
