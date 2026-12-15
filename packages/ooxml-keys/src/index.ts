/**
 * The L11 key of an element (docs/lossless.md, "changed keys"): one function
 * the round-trip harness checks with and the editors declare with. No
 * dependencies beyond the XML index types, so an editor can use it without
 * pulling in the harness (and its browser driver).
 */
import type { XmlElementSpan, XmlIndex } from "@ooxml-editor/opc-patch";
import { canonicalName } from "./ns.js";

export { canonicalName, namespaceOf, undeclaredPrefixes, scopeAt, isStrictPart, REL_NAMESPACES } from "./ns.js";
export { unknownNames, EDITOR_NAMES } from "./names.js";
export { badSheetName } from "./sheet-name.js";

const SHAPES = new Set(["p:sp", "p:cxnSp", "p:pic", "p:graphicFrame", "p:grpSp", "p:contentPart"]);

/** Position of an element among its same-named siblings. */
function ordinal(idx: XmlIndex, el: XmlElementSpan): number {
  const parent = idx.elements[el.parent];
  if (!parent) return 0;
  const n = canonicalName(idx, el);
  return idx.children(parent).filter((c) => canonicalName(idx, c) === n).indexOf(el);
}

/** Position among the entries of a style list; an mc:AlternateContent there is one entry (its chosen child). */
function entry(idx: XmlIndex, el: XmlElementSpan): number {
  const parent = idx.elements[el.parent];
  if (!parent) return 0;
  const n = canonicalName(idx, el);
  return idx.children(parent).filter((c) => canonicalName(idx, c) === n || canonicalName(idx, c) === "mc:AlternateContent" || c.name.endsWith(":AlternateContent")).indexOf(el);
}

/** `base`, or `base#k` for the k-th later sibling with the same base (k >= 1). */
function dedup(idx: XmlIndex, el: XmlElementSpan, base: string, same: (x: XmlElementSpan) => boolean): string {
  const parent = idx.elements[el.parent];
  if (!parent) return base;
  const n = canonicalName(idx, el);
  const k = idx.children(parent).filter((c) => canonicalName(idx, c) === n && same(c)).indexOf(el);
  return k > 0 ? `${base}#${k}` : base;
}

/** The parent element's name. */
const parentName = (idx: XmlIndex, el: XmlElementSpan) => {
  const p = idx.elements[el.parent];
  return p ? canonicalName(idx, p) : undefined;
};

/** The L11 key of an element, matched by namespace and local name (canonicalName), not by prefix. */
export function keyOf(idx: XmlIndex, el: XmlElementSpan): string | null {
  const a = el.attributes;
  const name = canonicalName(idx, el);
  switch (name) {
    // H1: worksheet children that row and column operations move
    case "col":
      return parentName(idx, el) === "cols" ? `col:${a.min}` : null;
    case "conditionalFormatting":
      return parentName(idx, el) === "worksheet" ? dedup(idx, el, `cf:${a.sqref}`, (c) => c.attributes.sqref === a.sqref) : null;
    case "dataValidation":
      return dedup(idx, el, `dv:${a.sqref}`, (c) => c.attributes.sqref === a.sqref);
    case "hyperlink":
      return parentName(idx, el) === "hyperlinks" ? dedup(idx, el, `hyperlink:${a.ref}`, (c) => c.attributes.ref === a.ref) : null;
    case "brk":
      return `${parentName(idx, el) === "colBreaks" ? "colBrk" : "brk"}:${a.id}`;
    case "protectedRange":
      return dedup(idx, el, `protectedRange:${a.sqref}`, (c) => c.attributes.sqref === a.sqref);
    case "ignoredError":
      return dedup(idx, el, `ignoredError:${a.sqref}`, (c) => c.attributes.sqref === a.sqref);
    case "autoFilter":
    case "sortState":
    case "pane":
      return parentName(idx, el) === "worksheet" || name === "pane" || parentName(idx, el) === "autoFilter" ? name : null;
    case "ext":
      return a.uri ? `ext:${a.uri}` : null;
    case "x14:conditionalFormatting":
      return `x14cf:${ordinal(idx, el)}`;
    case "sheetView":
      return `sheetView:${a.workbookViewId ?? 0}`;
    case "selection":
      return `selection:${a.pane ?? ""}`;
    // H2: style entries by position, in their own lists
    case "font":
      return parentName(idx, el) === "fonts" ? `font:${entry(idx, el)}` : null;
    case "fill":
      return parentName(idx, el) === "fills" ? `fill:${entry(idx, el)}` : null;
    case "border":
      return parentName(idx, el) === "borders" ? `border:${entry(idx, el)}` : null;
    case "xf":
      return parentName(idx, el) === "cellXfs" ? `xf:${entry(idx, el)}` : parentName(idx, el) === "cellStyleXfs" ? `styleXf:${entry(idx, el)}` : null;
    case "dxf":
      return parentName(idx, el) === "dxfs" ? `dxf:${entry(idx, el)}` : null;
  }
  if (SHALLOW.has(name) && parentName(idx, el) !== undefined && (parentName(idx, el) === "worksheet" || parentName(idx, el) === "styleSheet")) return name;
  if (SHAPES.has(name)) {
    const nv = idx.children(el)[0];
    const c = nv ? idx.children(nv).find((k) => canonicalName(idx, k) === "p:cNvPr") : undefined;
    return c ? `shape:${c.attributes.id}` : null;
  }
  switch (name) {
    case "a:xfrm":
      return "xfrm";
    case "p:txBody":
      return "txBody";
    // PPTX table cells: tc:<row>:<col> (positions among the table's a:tr and the row's
    // a:tc, merged-away cells counted), and the cell's text body.
    case "a:tc": {
      const tr = idx.elements[el.parent];
      if (!tr || canonicalName(idx, tr) !== "a:tr") return null;
      return `tc:${ordinal(idx, tr)}:${ordinal(idx, el)}`;
    }
    case "a:txBody":
      return parentName(idx, el) === "a:tc" ? "txBody" : null;
    case "row": {
      // The row element itself (its start tag: spans, ht, hidden, s). Shallow:
      // its cells still need their own cell: keys. A row with no r is the one after
      // the row before it (review 6 sweep: POI 56278 writes rows and cells with no r).
      const r = a.r ?? implicitRef(idx, el);
      return r ? `rowTag:${r}` : null;
    }
    case "c":
      if (!a.r) {
        const r = parentName(idx, el) === "row" ? implicitRef(idx, el) : undefined;
        return r ? `cell:${r}` : null;
      }
      // H3: calcChain entries carry their sheet (i=, inherited from the entry before).
      if (parentName(idx, el) === "calcChain") {
        const sibs = idx.children(idx.elements[el.parent]!);
        let i = "";
        for (let k = sibs.indexOf(el); k >= 0 && !i; k--) i = sibs[k]!.attributes.i ?? "";
        return `cell:${a.r}@${i}`;
      }
      return `cell:${a.r}`;
    case "si":
      return parentName(idx, el) === "sst" ? `si:${ordinal(idx, el)}` : null;
    case "mergeCell":
      return `merge:${a.ref}`;
    // f2: cell notes. A note by its cell, an author by its place, the sheet's link to the
    // notes' VML, and a VML shape by its id (docs/handover/f2.md, allowances N1-N4).
    case "comment":
      return parentName(idx, el) === "commentList" ? dedup(idx, el, `comment:${a.ref}`, (c) => c.attributes.ref === a.ref) : null;
    case "author":
      return parentName(idx, el) === "authors" ? `author:${ordinal(idx, el)}` : null;
    case "legacyDrawing":
      return parentName(idx, el) === "worksheet" ? "legacyDrawing" : null;
    case "v:shape":
      return a.id ? `vshape:${a.id}` : null;
    case "mergeCells":
    case "calcPr":
    case "dimension":
      return name;
    case "definedName":
      return `name:${a.name}@${a.localSheetId ?? ""}`;
    case "sheet":
      return `sheet:${relId(a) ?? a.sheetId}`;
    case "numFmt":
      return `numFmt:${a.numFmtId}`;
    case "Override":
      return `override:${a.PartName}`;
    case "Default":
      return `default:${a.Extension}`;
    case "Relationship":
      return `rel:${a.Id}`;
    // f1: a slide in presentation.xml's list, by its relationship id (slide add, delete, move).
    case "p:sldId":
      return parentName(idx, el) === "p:sldIdLst" ? `sldId:${relId(a) ?? a.id}` : null;
    // f1: presentation.xml's own extensions (the slide sections a slide add, delete or move keeps in step).
    case "p:ext": {
      const list = idx.elements[el.parent];
      return a.uri && list && canonicalName(idx, list) === "p:extLst" && parentName(idx, list) === "p:presentation" ? `ext:${a.uri}` : null;
    }
    // docProps/app.xml lists that a sheet add, delete or rename updates
    case "TitlesOfParts":
    case "HeadingPairs":
      return parentName(idx, el) === "Properties" ? name : null;
    // Review 5, finding 9: a workbook view (activeTab, firstSheet follow sheet moves)
    case "workbookView":
      return parentName(idx, el) === "bookViews" ? `bookView:${ordinal(idx, el)}` : null;
    // Review 5, finding 10: a chart's cell reference formulas, by position in the part
    case "c:f":
    case "cx:f":
      return `chartRef:${idx.elements.filter((e) => canonicalName(idx, e) === name).indexOf(el)}`;
    // Review 9, finding 12: the 2012 chart extension's references (c15:datalabelsRange,
    // c15:filteredSeriesTitle, …) are cell references too.
    case "c15:f":
      return `chartRef15:${idx.elements.filter((e) => canonicalName(idx, e) === name).indexOf(el)}`;
    // DOCX numbering definitions
    case "w:abstractNum":
      return parentName(idx, el) === "w:numbering" ? `abstractNum:${a["w:abstractNumId"]}` : null;
    case "w:num":
      return parentName(idx, el) === "w:numbering" ? `num:${a["w:numId"]}` : null;
    // DOCX comments (f3): a comment by its id, its commentsExtended entry by its paragraph id
    case "w:comment":
      return parentName(idx, el) === "w:comments" ? `comment:${a["w:id"]}` : null;
    case "w:footnote":
      return parentName(idx, el) === "w:footnotes" ? `footnote:${a["w:id"]}` : null;
    case "w15:commentEx":
      return `commentEx:${a["w15:paraId"]}`;
  }
  return null;
}

/**
 * Container lists whose start tag carries a count. Declaring one (e.g. "fonts")
 * lets its own tag change; unlike other keys it does NOT let its children
 * change, so each new or changed entry still needs its own key ("font:5").
 */
// Review 13, finding 10: `mergeCells` frees its own tag (count) only; each merged range is its own merge:<ref> key.
export const SHALLOW = new Set(["mergeCells", "cols", "dataValidations", "hyperlinks", "rowBreaks", "colBreaks", "protectedRanges", "ignoredErrors", "fonts", "fills", "borders", "cellXfs", "cellStyleXfs", "dxfs", "numFmts", "conditionalFormattings"]);

const implicitCache = new WeakMap<XmlIndex, Map<number, string>>();
const colName = (n: number) => {
  let s = "";
  for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
};
const colOf = (ref: string) => [...(/^[A-Z]+/.exec(ref)?.[0] ?? "")].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
/**
 * The address a row or cell without r has (ECMA-376: the row after the previous row,
 * the column after the previous cell of the row), from one pass over the part.
 */
function implicitRef(idx: XmlIndex, el: XmlElementSpan): string | undefined {
  let m = implicitCache.get(idx);
  if (!m) {
    m = new Map();
    for (const sd of idx.elements.filter((e) => canonicalName(idx, e) === "sheetData")) {
      let row = 0;
      for (const r of idx.children(sd).filter((k) => canonicalName(idx, k) === "row")) {
        row = r.attributes.r !== undefined ? Number(r.attributes.r) : row + 1;
        if (r.attributes.r === undefined) m.set(r.index, String(row));
        let col = 0;
        for (const c of idx.children(r).filter((k) => canonicalName(idx, k) === "c")) {
          col = c.attributes.r !== undefined ? colOf(c.attributes.r) : col + 1;
          if (c.attributes.r === undefined) m.set(c.index, `${colName(col)}${row}`);
        }
      }
    }
    implicitCache.set(idx, m);
  }
  return m.get(el.index);
}

/** The relationship id attribute (`r:id`, or the same attribute under another prefix). */
export function relId(a: Readonly<Record<string, string>>): string | undefined {
  if (a["r:id"] !== undefined) return a["r:id"];
  const k = Object.keys(a).find((x) => /^[\w.-]+:id$/.test(x) && !x.startsWith("xmlns"));
  return k ? a[k] : undefined;
}

/** A shallow key lets its element's own text change, not its keyed children. */
export const isShallow = (k: string): boolean => SHALLOW.has(k) || k.startsWith("rowTag:");
