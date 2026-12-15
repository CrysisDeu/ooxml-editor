/**
 * L12 for SpreadsheetML (review 6, findings 3, 13 and 19): references that a
 * repair prompt in Excel would complain about. Like the rest of L12, the caller
 * counts only problems the original does not have, so each message names the
 * part and the kind of problem, not values a row or column move would change.
 *
 * - every xf (cellXfs, cellStyleXfs) names a font, fill and border that exist,
 *   and a built-in number format (0-163) or one numFmts defines;
 * - every list with a count (fonts, fills, borders, cellXfs, cellStyleXfs,
 *   numFmts, dxfs) has as many children as it says;
 * - every cell's s is a cellXfs entry, every t="s" value a shared string;
 * - a worksheet's dimension covers its cells;
 * - a definedName's localSheetId is a sheet of the workbook;
 * - a pivot cache's worksheetSource sheet is a sheet of the workbook;
 * - docProps/app.xml: every vt:vector holds as many items as its size says;
 * - review 10, finding 2: every sheet name keeps Excel's rules (the XLSX editor's own,
 *   `badSheetName`), every shared formula has an si and every array formula a ref;
 * - review 10, findings 5 and 12: every sheet's relationship is a sheet's, and no two sheets
 *   name one part;
 * - review 11, findings 3 and 4: one problem per cell (counted by the caller); a cell's value is
 *   one its type takes (a number, 0 or 1, an error value), a formula's ref is a range holding its
 *   cell, cells and rows lie inside A1:XFD1048576, sheetId is 1 or more, uniqueCount counts the
 *   strings, x14ac:dyDescent is a number.
 * - review 12, findings 2 and 10: a number is finite and not INF or NaN; a shared-string index is a
 *   whole number; an inline string is in <is> with no <v>, and only an inline-string cell has an
 *   <is>; an array formula sits at the top left of its ref; a cell xf's xfId is a cellStyleXfs
 *   entry; a font size is 1 to 409 points.
 *
 * `localNames` lists each sheet-local definedName with the r:id of its sheet, so
 * the caller can tell a name that moved to another sheet (a sheet move or
 * delete that did not renumber localSheetId); `pivotSources` does the same for
 * each pivot cache's worksheetSource.
 */
import path from "node:path/posix";
import type { XmlElementSpan, XmlIndex } from "@ooxml-editor/opc-patch";
import { badSheetName } from "@ooxml-editor/keys";

type Xml = (name: string) => Promise<XmlIndex>;
const local = (n: string) => n.slice(n.indexOf(":") + 1);
const A1 = /^\$?([A-Z]{1,3})\$?(\d+)$/;
const colNum = (s: string) => [...s].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
/** A number as SpreadsheetML writes one: xsd:double's lexical form without INF and NaN, which
 * Excel neither writes nor reads (review 12, finding 2), and finite (1e400 is not). */
const isNum = (v: string) => /^\s*[+-]?(\d+(\.\d*)?|\.\d+)([eE][+-]?\d+)?\s*$/.test(v) && Number.isFinite(Number(v));
/** Error values (ECMA-376 Part 1, 18.17.4, and the ones later Excel writes). */
const ERRORS = new Set(["#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#GETTING_DATA", "#SPILL!", "#CALC!", "#FIELD!", "#BLOCKED!", "#UNKNOWN!", "#CONNECT!", "#BUSY!", "#PYTHON!"]);
/** `ref` is A1 or A1:B2 inside the sheet and holds `cell` (when given). */
function inRange(ref: string, cell: string | undefined): boolean {
  const m = /^\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?$/.exec(ref);
  if (!m) return false;
  const [x1, y1, x2, y2] = [colNum(m[1]!), Number(m[2]), colNum(m[3] ?? m[1]!), Number(m[4] ?? m[2])];
  if (x1 > x2 || y1 > y2 || x2 > 16384 || y1 < 1 || y2 > 1048576) return false;
  const c = A1.exec(cell ?? "");
  return !c || (colNum(c[1]!) >= x1 && colNum(c[1]!) <= x2 && Number(c[2]) >= y1 && Number(c[2]) <= y2);
}

async function rels(parts: Set<string>, xml: Xml, part: string): Promise<{ type: string; target: string; id: string }[]> {
  const r = part ? path.join(path.dirname(part), "_rels", path.basename(part) + ".rels") : "_rels/.rels";
  if (!parts.has(r)) return [];
  let idx: XmlIndex;
  try {
    idx = await xml(r);
  } catch {
    return [];
  }
  return idx.elements
    .filter((e) => local(e.name) === "Relationship" && e.attributes.TargetMode !== "External")
    .map((e) => {
      const t = e.attributes.Target ?? "";
      return { id: e.attributes.Id ?? "", type: e.attributes.Type ?? "", target: t.startsWith("/") ? t.slice(1) : path.normalize(path.join(path.dirname(part || "x"), t)).replace(/^x\//, "") };
    });
}

export async function sheetStructure(names: string[], xml: Xml): Promise<{ problems: string[]; localNames: string[]; pivotSources: string[] }> {
  const parts = new Set(names);
  const problems: string[] = [];
  const localNames: string[] = [];
  const pivotSources: string[] = [];
  const top = await rels(parts, xml, "");
  const wbPart = top.find((r) => r.type.endsWith("/officeDocument"))?.target;
  if (!wbPart || !parts.has(wbPart)) return { problems, localNames, pivotSources };
  const read = async (n: string) => {
    try {
      return parts.has(n) ? await xml(n) : null;
    } catch {
      return null; // unreadable: L5 reports it
    }
  };
  const wr = await rels(parts, xml, wbPart);
  const wb = await read(wbPart);
  // Review 7, finding 8: the workbook may sit anywhere (calamine: /workbook.xml); it is the main part that is a <workbook>.
  if (!wb || local(wb.elements[0]?.name ?? "") !== "workbook") return { problems, localNames, pivotSources };
  const sheets = wb.elements.filter((e) => local(e.name) === "sheet" && local(wb.elements[e.parent]?.name ?? "") === "sheets");
  const rid = (e: XmlElementSpan) => Object.entries(e.attributes).find(([k]) => /:id$/.test(k) && !k.startsWith("xmlns"))?.[1] ?? "";
  for (const d of wb.elements.filter((e) => local(e.name) === "definedName" && e.attributes.localSheetId !== undefined)) {
    const i = Number(d.attributes.localSheetId);
    if (!Number.isInteger(i) || i < 0 || i >= sheets.length) problems.push(`${wbPart}: a definedName's localSheetId is not a sheet of the workbook`);
    else localNames.push(`${d.attributes.name ?? ""}@${rid(sheets[i]!)}`);
  }
  // Review 11, finding 4 (V9): sheetId is 1 or more.
  for (const e of sheets) if (!(Number(e.attributes.sheetId) >= 1)) problems.push(`${wbPart}: a sheetId ${String(e.attributes.sheetId).slice(0, 12)} below 1`);
  sheets.forEach((e, i) => {
    const bad = badSheetName(e.attributes.name ?? "", sheets.slice(0, i).map((x) => x.attributes.name ?? ""));
    if (bad) problems.push(`${wbPart}: sheet name "${(e.attributes.name ?? "").slice(0, 40)}": ${bad}`);
  });
  for (const e of sheets) {
    const r = wr.find((x) => x.id === rid(e));
    if (r && !/\/(worksheet|chartsheet|dialogsheet|xlMacrosheet|xlIntlMacrosheet)$/.test(r.type)) problems.push(`${wbPart}: a sheet's r:id names a ${r.type.split("/").pop()} relationship, not a sheet`);
  }
  const targets = sheets.map((e) => wr.find((x) => x.id === rid(e))?.target).filter((t): t is string => !!t);
  for (const t of new Set(targets.filter((t, i) => targets.indexOf(t) !== i))) problems.push(`${wbPart}: two sheets name one part, ${t}`);
  // Review 9, finding 5: every sheet a defined name's formula names is a sheet of the workbook
  // (a rename must follow it; a pivot cache may read its data through the name).
  const known = new Set(sheets.map((e) => (e.attributes.name ?? "").toUpperCase()));
  for (const d of wb.elements.filter((e) => local(e.name) === "definedName" && !e.selfClosing)) {
    const f = wb.text.slice(d.contentStart, d.contentEnd).replace(/&apos;/g, "'").replace(/&amp;/g, "&").replace(/"[^"]*"/g, "");
    for (const m of f.matchAll(/(?:'((?:[^']|'')+)'|(?<![\w.\]#])([A-Za-z_\u00c0-\uffff][\w.\u00c0-\uffff]*))!/g)) {
      const n = (m[1] ?? m[2] ?? "").replace(/''/g, "'");
      if (n.startsWith("[") || /^\[\d+\]/.test(n)) continue; // an external workbook
      const sheet = n.includes(":") ? n.split(":")[0]! : n; // Sheet1:Sheet3!A1 (3-D)
      if (!known.has(sheet.toUpperCase())) problems.push(`${wbPart}: defined name ${d.attributes.name ?? ""} refers to a sheet the workbook does not have`);
    }
  }

  // Styles
  const stylesPart = wr.find((r) => r.type.endsWith("/styles"))?.target;
  const st = stylesPart ? await read(stylesPart) : null;
  // No styles part: a cell's s can only be 0 or absent (review 8, finding 7).
  let xfCount = st ? Infinity : 1;
  if (st && stylesPart) {
    const root = st.elements[0]!;
    const list = (name: string) => st.children(root).find((k) => local(k.name) === name);
    const kids = (el: XmlElementSpan | undefined) => (el && !el.selfClosing ? st.children(el) : []);
    for (const name of ["fonts", "fills", "borders", "cellXfs", "cellStyleXfs", "numFmts", "dxfs"]) {
      const el = list(name);
      if (el?.attributes.count !== undefined && Number(el.attributes.count) !== kids(el).length) problems.push(`${stylesPart}: <${name}> count is not its number of entries`);
    }
    const n = (name: string) => (list(name) ? kids(list(name)).length : Infinity);
    const fonts = n("fonts"), fills = n("fills"), borders = n("borders");
    const fmts = new Set(kids(list("numFmts")).map((k) => Number(k.attributes.numFmtId)));
    const styleXfs = n("cellStyleXfs");
    for (const xs of ["cellXfs", "cellStyleXfs"]) {
      for (const xf of kids(list(xs))) {
        const a = xf.attributes;
        const out = (v: string | undefined, max: number) => v !== undefined && !(Number(v) >= 0 && Number(v) < max);
        if (out(a.fontId, fonts)) problems.push(`${stylesPart}: an xf in <${xs}> names a font that does not exist`);
        if (out(a.fillId, fills)) problems.push(`${stylesPart}: an xf in <${xs}> names a fill that does not exist`);
        if (out(a.borderId, borders)) problems.push(`${stylesPart}: an xf in <${xs}> names a border that does not exist`);
        const f = a.numFmtId === undefined ? 0 : Number(a.numFmtId);
        if (!(f >= 0 && f < 164) && !fmts.has(f)) problems.push(`${stylesPart}: an xf in <${xs}> names a number format that does not exist`);
        // Review 12, finding 10 (Y2): a cell xf's xfId is a cellStyleXfs entry.
        if (xs === "cellXfs" && out(a.xfId, styleXfs)) problems.push(`${stylesPart}: an xf in <cellXfs> names a cell style xf (xfId) that does not exist`);
      }
    }
    // Review 12, finding 10 (Y1): a font's size is one Excel takes, 1 to 409 points (SpreadsheetML's
    // schema leaves it an xsd:double; DrawingML's ST_TextFontSize starts at 1 point too).
    for (const font of [...kids(list("fonts")), ...kids(list("dxfs")).flatMap((d) => kids(d).filter((k) => local(k.name) === "font"))])
      for (const sz of kids(font).filter((k) => local(k.name) === "sz"))
        if (!(isNum(sz.attributes.val ?? "") && Number(sz.attributes.val) >= 1 && Number(sz.attributes.val) <= 409)) problems.push(`${stylesPart}: a font size ${String(sz.attributes.val).slice(0, 12)} outside 1-409 points`);
    // No <cellXfs>: as with no styles part, s can only be 0 or absent (review 9, finding 7).
    xfCount = list("cellXfs") ? kids(list("cellXfs")).length : 1;
  }
  const sstPart = wr.find((r) => r.type.endsWith("/sharedStrings"))?.target;
  const sst = sstPart ? await read(sstPart) : null;
  const siCount = sst ? sst.children(sst.elements[0]!).filter((k) => local(k.name) === "si").length : 0;
  // Review 11, finding 4 (V10): uniqueCount is the number of strings.
  if (sst && sst.elements[0]!.attributes.uniqueCount !== undefined && Number(sst.elements[0]!.attributes.uniqueCount) !== siCount) problems.push(`${sstPart}: uniqueCount is not the number of strings`);

  // Worksheets
  for (const sh of sheets) {
    const r = wr.find((x) => x.id === rid(sh));
    if (!r || !r.type.endsWith("/worksheet")) continue;
    const ws = await read(r.target);
    if (!ws) continue;
    // One problem per cell (review 11, finding 3: a count, so a new copy of an old problem shows),
    // worded without the cell's address, which a row or column op moves.
    let c1 = Infinity, c2 = -Infinity, r1 = Infinity, r2 = -Infinity;
    const vOf = (c: XmlElementSpan) => {
      const v = ws.children(c).find((k) => local(k.name) === "v");
      return v && !v.selfClosing ? ws.text.slice(v.contentStart, v.contentEnd) : null;
    };
    for (const row of ws.elements) {
      if (local(row.name) !== "row") continue;
      // Review 11, finding 4: rows and cells inside A1:XFD1048576, row heights' x14ac:dyDescent a number.
      if (row.attributes.r !== undefined && !(Number(row.attributes.r) >= 1 && Number(row.attributes.r) <= 1048576)) problems.push(`${r.target}: a row number outside 1-1048576`);
      for (const [k, v] of Object.entries(row.attributes)) if (k.endsWith(":dyDescent") && !isNum(v)) problems.push(`${r.target}: a row's ${k} "${v.slice(0, 20)}" is not a number`);
    }
    for (const c of ws.elements) {
      if (local(c.name) !== "c" || local(ws.elements[c.parent]?.name ?? "") !== "row") continue;
      const a = c.attributes;
      if (a.s !== undefined && !(Number(a.s) >= 0 && Number(a.s) < xfCount)) problems.push(`${r.target}: a cell's style (s) is not a cellXfs entry`);
      const v = vOf(c);
      // Review 12, finding 2: a shared-string index is a whole number (not 0x0, not 33.5).
      if (a.t === "s" && !(/^\s*\d+\s*$/.test(v ?? "") && Number(v) < siCount)) problems.push(`${r.target}: a shared-string cell's index is not one of the shared strings`);
      // Review 12, finding 2: an inline string is in <is> (and has no <v>); no other type has an <is>.
      const is = ws.children(c).some((k) => local(k.name) === "is");
      if (a.t === "inlineStr" && (!is || v !== null)) problems.push(`${r.target}: an inline-string cell without its <is>, or with a <v>`);
      if (a.t !== "inlineStr" && is) problems.push(`${r.target}: a cell of type ${a.t ?? "n"} with an inline string (<is>)`);
      // Review 11, finding 4: the value is one its type takes.
      if (v !== null && (a.t === undefined || a.t === "n") && !isNum(v)) problems.push(`${r.target}: a number cell holds "${v.slice(0, 20)}"`);
      if (v !== null && a.t === "b" && !/^\s*[01]\s*$/.test(v)) problems.push(`${r.target}: a boolean cell holds "${v.slice(0, 20)}", not 0 or 1`);
      if (v !== null && a.t === "e" && !ERRORS.has(v.trim())) problems.push(`${r.target}: an error cell holds "${v.slice(0, 20)}", not an error value`);
      const f = ws.children(c).find((k) => local(k.name) === "f");
      if (f?.attributes.t === "shared" && f.attributes.si === undefined) problems.push(`${r.target}: a shared formula (t="shared") with no si`);
      if (f?.attributes.t === "array" && f.attributes.ref === undefined) problems.push(`${r.target}: an array formula (t="array") with no ref`);
      if (f?.attributes.ref !== undefined && !inRange(f.attributes.ref, a.r)) problems.push(`${r.target}: a formula's ref "${f.attributes.ref.slice(0, 20)}" is not a range holding its cell`);
      // Review 12, finding 2 (N6): an array formula sits in the top-left cell of its range.
      else if (f?.attributes.t === "array" && f.attributes.ref !== undefined && a.r !== undefined && f.attributes.ref.split(":")[0]!.replace(/\$/g, "") !== a.r.replace(/\$/g, ""))
        problems.push(`${r.target}: an array formula not in the top-left cell of its ref`);
      const m = A1.exec(a.r ?? "");
      if (a.r !== undefined && (!m || colNum(m[1]!) > 16384 || Number(m[2]) < 1 || Number(m[2]) > 1048576)) problems.push(`${r.target}: a cell address outside A1:XFD1048576`);
      if (m) {
        const col = colNum(m[1]!), row = Number(m[2]);
        c1 = Math.min(c1, col), (c2 = Math.max(c2, col)), (r1 = Math.min(r1, row)), (r2 = Math.max(r2, row));
      }
    }
    const dim = ws.elements.find((e) => local(e.name) === "dimension" && local(ws.elements[e.parent]?.name ?? "") === "worksheet")?.attributes.ref;
    if (dim && c1 !== Infinity) {
      const [a, b = a] = dim.split(":");
      const ma = A1.exec(a ?? ""), mb = A1.exec(b ?? "");
      if (!ma || !mb || colNum(ma[1]!) > c1 || Number(ma[2]) > r1 || colNum(mb[1]!) < c2 || Number(mb[2]) < r2) problems.push(`${r.target}: the dimension does not cover the cells`);
    }
  }

  // Review 7, finding 5: a pivot cache reads a sheet of this workbook by name (a rename must follow it).
  // ... and the same sheet, by its r:id, through a rename (review 8, finding 4): `pivotSources`.
  const sheetRid = new Map(sheets.map((e) => [(e.attributes.name ?? "").toUpperCase(), rid(e)]));
  for (const pc of wr.filter((r) => r.type.endsWith("/pivotCacheDefinition"))) {
    const d = await read(pc.target);
    let k = 0;
    for (const s of d?.elements ?? []) {
      if (local(s.name) !== "worksheetSource" || s.attributes.sheet === undefined || Object.keys(s.attributes).some((a) => /:id$/.test(a))) continue;
      const r = sheetRid.get(s.attributes.sheet.toUpperCase());
      if (r === undefined) problems.push(`${pc.target}: a pivot cache reads a sheet the workbook does not have`);
      else pivotSources.push(`${pc.target}#${k}@${r}`);
      k++;
    }
  }

  // docProps/app.xml vectors
  const app = top.find((r) => r.type.endsWith("/extended-properties"))?.target;
  const ap = app ? await read(app) : null;
  if (ap && app)
    for (const v of ap.elements.filter((e) => local(e.name) === "vector"))
      if (v.attributes.size !== undefined && Number(v.attributes.size) !== (v.selfClosing ? 0 : ap.children(v).length)) problems.push(`${app}: a vt:vector's size is not its number of items`);
  return { problems, localNames, pivotSources };
}
