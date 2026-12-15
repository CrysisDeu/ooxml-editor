/**
 * Read-only map of an XLSX package: sheets, cells with their source spans,
 * shared strings, styles, calcChain and calcPr. Built from opc-patch indexes,
 * so every span is a UTF-16 offset into that part's current text.
 */
import type { OpcPackage, XmlElementSpan, XmlIndex } from "@ooxml-editor/opc-patch";
import { local, parseA1, parseRange, toA1, unescapeXml, type Range } from "./a1.js";

export interface CellXml {
  ref: string;
  row: number;
  col: number;
  /** Cell type attribute, "n" when absent. */
  t: string;
  /** Style index, 0 when absent. */
  s: number;
  hasR: boolean;
  el: XmlElementSpan;
  f?: { el: XmlElementSpan; text: string; t?: string; ref?: string; si?: string };
  v?: { el: XmlElementSpan; text: string };
  is?: { el: XmlElementSpan; text: string };
}

export interface RowXml {
  r: number;
  el: XmlElementSpan;
  cells: CellXml[];
}

export interface SheetXml {
  name: string;
  sheetId: string;
  part: string;
  index: XmlIndex;
  sheetData: XmlElementSpan;
  dimension?: XmlElementSpan;
  rows: RowXml[];
  cells: Map<string, CellXml>;
  merges: Range[];
}

export interface DefinedNameXml {
  name: string;
  localSheetId?: string;
  text: string;
}

export interface WorkbookXml {
  workbookPart: string;
  workbookIndex: XmlIndex;
  calcPr?: XmlElementSpan;
  /** Worksheets only, in <sheets> order. Chartsheets and dialog sheets are left out. */
  sheets: SheetXml[];
  /** Every <sheet> name in <sheets> order, including chartsheets. */
  allSheetNames: string[];
  definedNames: DefinedNameXml[];
  sstPart?: string;
  sst: string[];
  stylesPart?: string;
  calcChainPart?: string;
  hasExternalLinks: boolean;
  hasTables: boolean;
  iterate: boolean;
}

function resolveTarget(base: string, target: string): string {
  if (target.startsWith("/")) return target.slice(1);
  const parts = base.split("/").slice(0, -1);
  for (const p of target.split("/")) {
    if (p === "..") parts.pop();
    else if (p !== "." && p !== "") parts.push(p);
  }
  return parts.join("/");
}

function relsPath(part: string): string {
  const i = part.lastIndexOf("/");
  return `${part.slice(0, i + 1)}_rels/${part.slice(i + 1)}.rels`;
}

export interface Rel {
  id: string;
  type: string;
  target: string;
  external: boolean;
}

/** A part name with `\` read as `/`: POI 49609.xlsx was written with Windows separators in its ZIP names (POI and the OPC spec read them). */
export const slashed = (name: string) => name.replace(/\\/g, "/");

/**
 * The ZIP entry that holds part `name`, or undefined. Part names are case-insensitive (OPC): POI 123233_charts has
 * sheet1.xml with _rels/Sheet1.xml.rels (f2 sweep), POI 49609 has `[content_types].xml` and `xl\sharedstrings.xml`
 * for /xl/sharedStrings.xml. The entry's own name is returned, so edits and declarations name what the file holds.
 */
export function partNameIn(pkg: OpcPackage, name: string): string | undefined {
  const files = pkg.entries.filter((e) => !e.directory);
  const want = slashed(name).toLowerCase();
  return files.find((e) => e.name === name)?.name ?? files.find((e) => slashed(e.name).toLowerCase() === want)?.name;
}

/** The relationships part of `part` as the file names it (or the standard name when there is none). */
export function relsPartName(pkg: OpcPackage, part: string): string {
  const want = relsPath(slashed(part));
  return partNameIn(pkg, want) ?? want;
}

export async function readRels(pkg: OpcPackage, part: string): Promise<Rel[]> {
  const name = partNameIn(pkg, relsPath(slashed(part)));
  if (!name) return [];
  const idx = await pkg.indexXml(name);
  return idx.elements
    .filter((e) => local(e.name) === "Relationship")
    .map((e) => {
      const external = e.attributes.TargetMode === "External";
      const t = e.attributes.Target ?? "";
      if (external) return { id: e.attributes.Id ?? "", type: e.attributes.Type ?? "", target: t, external };
      const target = resolveTarget(slashed(part), t);
      return { id: e.attributes.Id ?? "", type: e.attributes.Type ?? "", target: partNameIn(pkg, target) ?? target, external };
    });
}

/** Text content of an element: concatenated character data, entities decoded. */
export function textOf(idx: XmlIndex, el: XmlElementSpan): string {
  if (el.selfClosing) return "";
  let out = "";
  let at = el.contentStart;
  for (const c of idx.children(el)) {
    out += idx.text.slice(at, c.start);
    out += textOf(idx, c);
    at = c.end;
  }
  out += idx.text.slice(at, el.contentEnd);
  return unescapeXml(out.replace(/<!\[CDATA\[([\s\S]*?)\]\]>/g, "$1"));
}

/** Plain text of an <si> or <is>: its <t> elements, skipping phonetic <rPh> runs. */
export function stringItemText(idx: XmlIndex, el: XmlElementSpan): string {
  let s = "";
  const walk = (e: XmlElementSpan) => {
    for (const c of idx.children(e)) {
      const n = local(c.name);
      if (n === "rPh" || n === "phoneticPr") continue;
      if (n === "t") s += textOf(idx, c);
      else walk(c);
    }
  };
  walk(el);
  return s;
}

function readCells(idx: XmlIndex, sheetData: XmlElementSpan): { rows: RowXml[]; cells: Map<string, CellXml> } {
  const rows: RowXml[] = [];
  const cells = new Map<string, CellXml>();
  let rowNo = 0;
  for (const rowEl of idx.children(sheetData)) {
    if (local(rowEl.name) !== "row") continue;
    rowNo = rowEl.attributes.r ? Number(rowEl.attributes.r) : rowNo + 1;
    const row: RowXml = { r: rowNo, el: rowEl, cells: [] };
    let colNo = 0;
    for (const cEl of idx.children(rowEl)) {
      if (local(cEl.name) !== "c") continue;
      const a = cEl.attributes.r ? parseA1(cEl.attributes.r) : null;
      colNo = a ? a.col : colNo + 1;
      const r = a ? a.row : rowNo;
      const cell: CellXml = { ref: toA1({ row: r, col: colNo }), row: r, col: colNo, t: cEl.attributes.t ?? "n", s: Number(cEl.attributes.s ?? 0), hasR: !!a, el: cEl };
      for (const k of idx.children(cEl)) {
        const n = local(k.name);
        if (n === "f") cell.f = { el: k, text: textOf(idx, k), t: k.attributes.t, ref: k.attributes.ref, si: k.attributes.si };
        else if (n === "v") cell.v = { el: k, text: textOf(idx, k) };
        else if (n === "is") cell.is = { el: k, text: stringItemText(idx, k) };
      }
      row.cells.push(cell);
      cells.set(cell.ref, cell);
    }
    rows.push(row);
  }
  return { rows, cells };
}

export async function readWorkbook(pkg: OpcPackage): Promise<WorkbookXml> {
  const pkgRelsName = partNameIn(pkg, "_rels/.rels");
  const pkgRels = pkgRelsName ? await pkg.indexXml(pkgRelsName) : undefined;
  const officeDoc = pkgRels?.elements.find((e) => local(e.name) === "Relationship" && (e.attributes.Type ?? "").endsWith("/officeDocument"));
  const wbTarget = officeDoc ? resolveTarget("", officeDoc.attributes.Target ?? "xl/workbook.xml") : "xl/workbook.xml";
  const workbookPart = partNameIn(pkg, wbTarget) ?? wbTarget;
  const wbIdx = await pkg.indexXml(workbookPart);
  const rels = await readRels(pkg, workbookPart);
  const relById = new Map(rels.map((r) => [r.id, r]));
  const findRel = (suffix: string) => rels.find((r) => r.type.endsWith(suffix));

  const sstPart = findRel("/sharedStrings")?.target;
  const sst: string[] = [];
  if (sstPart && pkg.entries.some((e) => e.name === sstPart)) {
    const idx = await pkg.indexXml(sstPart);
    const root = idx.elements[0]!;
    for (const si of idx.children(root)) if (local(si.name) === "si") sst.push(stringItemText(idx, si));
  }
  // A styles relationship whose part is missing (review 6, finding 7) counts as no styles part.
  const stylesRel = findRel("/styles")?.target;
  const stylesPart = stylesRel && pkg.entries.some((e) => e.name === stylesRel) ? stylesRel : undefined;
  const calcChainRel = findRel("/calcChain")?.target;
  const calcChainPart = calcChainRel && pkg.entries.some((e) => e.name === calcChainRel) ? calcChainRel : undefined;

  const allSheetNames: string[] = [];
  const sheets: SheetXml[] = [];
  const definedNames: DefinedNameXml[] = [];
  let calcPr: XmlElementSpan | undefined;
  for (const el of wbIdx.elements) {
    const n = local(el.name);
    if (n === "calcPr") calcPr = el;
    if (n === "definedName") definedNames.push({ name: el.attributes.name ?? "", localSheetId: el.attributes.localSheetId, text: textOf(wbIdx, el) });
    if (n !== "sheet") continue;
    const name = el.attributes.name ?? "";
    allSheetNames.push(name);
    const rid = Object.entries(el.attributes).find(([k]) => k === "r:id" || k.endsWith(":id"))?.[1];
    const rel = rid ? relById.get(rid) : undefined;
    if (!rel || !rel.type.endsWith("/worksheet") || !pkg.entries.some((e) => e.name === rel.target)) continue;
    const idx = await pkg.indexXml(rel.target);
    const sheetData = idx.elements.find((e) => local(e.name) === "sheetData" && e.depth === 1);
    if (!sheetData) continue;
    const { rows, cells } = readCells(idx, sheetData);
    const merges = idx.elements.filter((e) => local(e.name) === "mergeCell").map((e) => parseRange(e.attributes.ref ?? "")).filter((r): r is Range => !!r);
    const dimension = idx.elements.find((e) => local(e.name) === "dimension" && e.depth === 1);
    sheets.push({ name, sheetId: el.attributes.sheetId ?? "", part: rel.target, index: idx, sheetData, dimension, rows, cells, merges });
  }
  return {
    workbookPart,
    workbookIndex: wbIdx,
    calcPr,
    sheets,
    allSheetNames,
    definedNames,
    sstPart: sstPart && pkg.entries.some((e) => e.name === sstPart) ? sstPart : undefined,
    sst,
    stylesPart,
    calcChainPart,
    hasExternalLinks: rels.some((r) => r.type.endsWith("/externalLink")),
    hasTables: pkg.entries.some((e) => /^xl\/tables\/[^/]+\.xml$/.test(e.name)),
    iterate: calcPr?.attributes.iterate === "1" || calcPr?.attributes.iterate === "true",
  };
}

export type CellValue =
  | { type: "empty"; value: null }
  | { type: "number"; value: number }
  | { type: "text"; value: string }
  | { type: "bool"; value: boolean }
  | { type: "error"; value: string };

/** The value a cell's XML stores (its cached value for a formula cell). */
export function cachedValue(c: CellXml, sst: readonly string[]): CellValue {
  if (c.t === "inlineStr") return c.is ? { type: "text", value: c.is.text } : c.v ? { type: "text", value: c.v.text } : { type: "empty", value: null };
  if (!c.v) return { type: "empty", value: null };
  switch (c.t) {
    case "s":
      return { type: "text", value: sst[Number(c.v.text)] ?? "" };
    case "str":
      return { type: "text", value: c.v.text };
    case "b":
      return { type: "bool", value: c.v.text.trim() === "1" || c.v.text.trim() === "true" };
    case "e":
      return { type: "error", value: c.v.text };
    case "d":
      return { type: "text", value: c.v.text };
    default:
      return c.v.text.trim() === "" ? { type: "empty", value: null } : { type: "number", value: Number(c.v.text) };
  }
}

/** Equal at the precision we can read from IronCalc (15 significant digits). */
export function sameValue(a: CellValue, b: CellValue): boolean {
  const blank = (x: CellValue) => x.type === "empty" || (x.type === "text" && x.value === "");
  if (blank(a) && blank(b)) return true;
  if (a.type !== b.type) return false;
  if (a.type === "number" && b.type === "number") {
    return a.value === b.value || Math.abs(a.value - b.value) <= 1e-14 * Math.max(Math.abs(a.value), Math.abs(b.value));
  }
  return a.value === b.value;
}

export const cellKey = (sheet: string, ref: string): string => `${sheet}!${ref}`;

/** The merge range containing a cell, if any. */
export function mergeAt(sheet: SheetXml, row: number, col: number): Range | undefined {
  return sheet.merges.find((m) => row >= m.top && row <= m.bottom && col >= m.left && col <= m.right);
}
