/**
 * L12, review 13 (findings 2, 4, 7, 10, 12): one cross-part reference check. Every reference a part makes
 * to an item of another part (or of its own list) names an item that is there, once:
 *
 * - DOCX: a w:commentReference names a comment of the comments part, and a w:commentRangeStart has its
 *   w:commentRangeEnd (and the reverse); a w:footnoteReference / w:endnoteReference names a note of the
 *   footnotes / endnotes part; a w:pStyle / w:rStyle / w:tblStyle names a style of the styles part.
 * - PPTX: the p:sldId ids are unique; the slides a section lists are slides of the deck, and when the
 *   deck has sections, each slide is in exactly one.
 * - XLSX (and a note's VML shape is hidden, as Excel writes a new one): the merged ranges of a sheet do not overlap; a note's authorId names an author, and an author
 *   the save added is named by some note; a sheet's legacyDrawing names a VML relationship; each note has one VML note
 *   shape on its cell (x:Row, x:Column) and each VML note shape is on a note's cell.
 *
 * The caller counts only problems the original does not have (structure.ts does the same).
 */
import path from "node:path/posix";
import { decodeXmlText, indexXml, type XmlElementSpan, type XmlIndex } from "@ooxml-editor/opc-patch";

type Read = (name: string) => Promise<Uint8Array | null>;
const local = (n: string) => n.replace(/^[\w.-]+:/, "");
const TYPE = (t: string) => t.slice(t.lastIndexOf("/") + 1);

interface Rel { id: string; type: string; target: string; external: boolean }
async function relsOf(part: string, read: Read): Promise<Rel[]> {
  const b = await read(path.join(path.dirname(part), "_rels", path.basename(part) + ".rels"));
  if (!b) return [];
  const out: Rel[] = [];
  for (const e of indexXml(decodeXmlText(b)).elements) {
    if (local(e.name) !== "Relationship") continue;
    const raw = e.attributes.Target ?? "", ext = e.attributes.TargetMode === "External";
    let target = raw;
    if (!ext) {
      try {
        target = decodeURIComponent(raw.startsWith("/") ? raw.slice(1) : path.normalize(path.join(path.dirname(part), raw)));
      } catch {
        /* a target we cannot read: structure.ts reports it */
      }
    }
    out.push({ id: e.attributes.Id ?? "", type: TYPE(e.attributes.Type ?? ""), target, external: ext });
  }
  return out;
}
const attr = (a: Record<string, string>, name: string) => Object.entries(a).find(([k]) => local(k) === name)?.[1];
async function xmlOf(n: string, read: Read): Promise<XmlIndex | null> {
  const b = await read(n);
  if (!b) return null;
  try {
    return indexXml(decodeXmlText(b));
  } catch {
    return null; // not XML we can read: L5 / structure.ts report it
  }
}
const ids = (idx: XmlIndex | null, name: string, a = "id") => new Set(idx ? idx.elements.filter((e) => local(e.name) === name).map((e) => attr(e.attributes, a) ?? "") : []);

/** "A1" -> [row, col], 0-based. */
export function cellRc(ref: string): [number, number] | null {
  const m = /^\$?([A-Z]{1,3})\$?(\d+)$/.exec(ref.toUpperCase());
  if (!m) return null;
  let c = 0;
  for (const ch of m[1]!) c = c * 26 + ch.charCodeAt(0) - 64;
  return [Number(m[2]) - 1, c - 1];
}
export function rangeRc(ref: string): [number, number, number, number] | null {
  const [a, b = a] = ref.split(":");
  const p = cellRc(a!), q = cellRc(b!);
  return p && q ? [Math.min(p[0], q[0]), Math.min(p[1], q[1]), Math.max(p[0], q[0]), Math.max(p[1], q[1])] : null;
}

async function docxProblems(names: string[], read: Read): Promise<string[]> {
  const out: string[] = [];
  const doc = "word/document.xml";
  const rels = await relsOf(doc, read);
  const partOf = (t: string) => rels.find((r) => r.type === t && !r.external)?.target;
  const comments = partOf("comments"), footnotes = partOf("footnotes"), endnotes = partOf("endnotes"), styles = partOf("styles");
  const commentIds = ids(comments ? await xmlOf(comments, read) : null, "comment");
  // Review 14, finding 9: a separator, continuation separator or continuation notice note is not a note a
  // reference may name (ECMA-376 17.11.10: w:type other than normal).
  const realNotes = (idx: XmlIndex | null, name: string) => new Set(idx ? idx.elements.filter((e) => local(e.name) === name && !/^(separator|continuationSeparator|continuationNotice)$/.test(attr(e.attributes, "type") ?? "")).map((e) => attr(e.attributes, "id") ?? "") : []);
  const noteIds = { footnoteReference: realNotes(footnotes ? await xmlOf(footnotes, read) : null, "footnote"), endnoteReference: realNotes(endnotes ? await xmlOf(endnotes, read) : null, "endnote") };
  const st = styles ? await xmlOf(styles, read) : null;
  const styleIds = ids(st, "style", "styleId");
  // The story parts that may hold the marks: the document, its headers, footers and notes.
  const stories = [doc, ...rels.filter((r) => !r.external && /^(header|footer|footnotes|endnotes)$/.test(r.type)).map((r) => r.target)].filter((n) => names.includes(n));
  for (const n of stories) {
    const idx = await xmlOf(n, read);
    if (!idx) continue;
    const starts = new Map<string, number>(), ends = new Map<string, number>();
    for (const e of idx.elements) {
      const l = local(e.name), id = attr(e.attributes, "id") ?? "";
      if (l === "commentReference" && !commentIds.has(id)) out.push(`${n}: a comment reference names comment ${id}, which ${comments ?? "the comments part"} does not have`);
      if (l === "commentRangeStart") starts.set(id, (starts.get(id) ?? 0) + 1);
      if (l === "commentRangeEnd") ends.set(id, (ends.get(id) ?? 0) + 1);
      if ((l === "footnoteReference" || l === "endnoteReference") && !noteIds[l].has(id)) out.push(`${n}: a ${l} names note ${id}, which ${(l === "footnoteReference" ? footnotes : endnotes) ?? `the package (no ${l === "footnoteReference" ? "footnotes" : "endnotes"} part)`} does not have`);
      if (st && /^(pStyle|rStyle|tblStyle)$/.test(l)) {
        const v = attr(e.attributes, "val") ?? "";
        if (!styleIds.has(v)) out.push(`${n}: w:${l} names style ${v}, which ${styles} does not define`);
      }
    }
    for (const id of new Set([...starts.keys(), ...ends.keys()])) if ((starts.get(id) ?? 0) !== (ends.get(id) ?? 0)) out.push(`${n}: comment ${id} has ${starts.get(id) ?? 0} range starts and ${ends.get(id) ?? 0} range ends`);
    out.push(...docxValues(n, idx));
  }
  // Review 13, finding 14 and review 14, finding 10: a hyperlink goes to a web, mail or FTP address (the editor writes
  // http, https and mailto only; a file: link opens a share or runs a program).
  for (const r of rels.filter((x) => x.type === "hyperlink" && x.external)) {
    const scheme = /^([a-z][a-z0-9+.-]*):/i.exec(r.target.trim())?.[1]?.toLowerCase();
    if (scheme && !/^(https?|mailto|ftp)$/.test(scheme) && !/^[a-z]$/.test(scheme)) out.push(`${doc}: a hyperlink to a ${scheme}: address`);
  }
  return out;
}

const twips = (x: string | undefined) => (x === undefined ? 0 : /^-?\d+$/.test(x) ? Number(x) : NaN);
/**
 * Review 13, finding 12: values the DOCX operations write that Word reads: a paragraph indent within the
 * page's text width, a picture with a size, a table cell as wide as the grid columns it spans (2 % or
 * 20 twips of rounding; dxa widths only). Messages name values, not places, so a copy of an original's
 * problem (Enter in an over-indented paragraph) is the same problem.
 */
function docxValues(part: string, idx: XmlIndex): string[] {
  const out: string[] = [];
  const sect = [...idx.elements].reverse().find((e) => e.name === "w:sectPr");
  const kid = (e: XmlElementSpan | undefined, n: string) => (e ? idx.children(e).find((k) => k.name === n) : undefined);
  const pg = kid(sect, "w:pgSz"), mar = kid(sect, "w:pgMar");
  const width = pg ? twips(pg.attributes["w:w"]) - twips(mar?.attributes["w:left"]) - twips(mar?.attributes["w:right"]) : NaN;
  for (const ind of idx.elements.filter((e) => e.name === "w:ind" && idx.elements[e.parent]?.name === "w:pPr")) {
    const a = ind.attributes, l = twips(a["w:left"] ?? a["w:start"]), r = twips(a["w:right"] ?? a["w:end"]), f = twips(a["w:firstLine"]);
    if (Number.isFinite(width) && width > 0 && (l + r >= width || l + f >= width)) out.push(`${part}: a paragraph indent (left ${l}, right ${r}, first line ${f}) is past the text width ${width}`);
  }
  for (const x of idx.elements.filter((e) => e.name === "wp:extent")) if (x.attributes.cx === "0" || x.attributes.cy === "0") out.push(`${part}: a picture of size ${x.attributes.cx} x ${x.attributes.cy}`);
  for (const tbl of idx.elements.filter((e) => e.name === "w:tbl")) {
    const grid = kid(tbl, "w:tblGrid");
    const cols = grid ? idx.children(grid).filter((k) => k.name === "w:gridCol").map((k) => twips(k.attributes["w:w"])) : [];
    if (!cols.length || cols.some((c) => !Number.isFinite(c))) continue;
    let bad = 0;
    for (const tr of idx.children(tbl).filter((k) => k.name === "w:tr")) {
      let at = twips(kid(kid(tr, "w:trPr"), "w:gridBefore")?.attributes["w:val"]) || 0;
      for (const tc of idx.children(tr).filter((k) => k.name === "w:tc")) {
        const pr = kid(tc, "w:tcPr");
        const span = twips(kid(pr, "w:gridSpan")?.attributes["w:val"]) || 1;
        const w = kid(pr, "w:tcW");
        const want = cols.slice(at, at + span).reduce((s, c) => s + c, 0);
        if (w?.attributes["w:type"] === "dxa" && at + span <= cols.length && Math.abs(twips(w.attributes["w:w"]) - want) > Math.max(20, want * 0.02)) bad++;
        at += span;
      }
    }
    if (bad) out.push(`${part}: a table whose cells are not as wide as their grid columns`);
  }
  return out;
}

async function pptxProblems(names: string[], read: Read): Promise<string[]> {
  const out: string[] = [];
  const pres = "ppt/presentation.xml";
  const idx = await xmlOf(pres, read);
  if (!idx) return out;
  const list = idx.elements.find((e) => e.name === "p:sldIdLst");
  const slideIds = list ? idx.children(list).filter((e) => e.name === "p:sldId").map((e) => e.attributes.id ?? "") : [];
  const seen = new Set<string>();
  for (const id of slideIds) {
    if (seen.has(id)) out.push(`${pres}: two slides have p:sldId id ${id}`);
    seen.add(id);
  }
  const sections = idx.elements.filter((e) => local(e.name) === "section");
  if (sections.length) {
    const inSection = new Map<string, number>();
    for (const s of sections)
      for (const e of idx.elements.filter((x) => local(x.name) === "sldId" && x.name !== "p:sldId" && x.start > s.start && x.end < s.end)) {
        const id = e.attributes.id ?? "";
        if (!seen.has(id)) out.push(`${pres}: section "${s.attributes.name ?? ""}" lists slide id ${id}, which no slide has`);
        inSection.set(id, (inSection.get(id) ?? 0) + 1);
      }
    for (const id of slideIds) if ((inSection.get(id) ?? 0) !== 1) out.push(`${pres}: slide id ${id} is in ${inSection.get(id) ?? 0} sections, not one`);
  }
  // Review 14, finding 4: a slide and its notes page name each other (a duplicate's notes page names the duplicate).
  for (const slide of names.filter((n) => /^ppt\/slides\/[^/]+\.xml$/.test(n))) {
    const notes = (await relsOf(slide, read)).find((r) => r.type === "notesSlide" && !r.external);
    if (!notes || !names.includes(notes.target)) continue;
    const back = (await relsOf(notes.target, read)).find((r) => r.type === "slide" && !r.external);
    if (back && back.target !== slide) out.push(`${notes.target}: the notes page of ${slide} names ${back.target} as its slide`);
  }
  return out;
}

async function xlsxProblems(names: string[], read: Read, base: Read | undefined, opts: RefOptions): Promise<string[]> {
  const out: string[] = [];
  let sst: string[] | undefined;
  for (const sheet of names.filter((n) => /^xl\/worksheets\/[^/]+\.xml$/i.test(n))) {
    const idx = await xmlOf(sheet, read);
    if (!idx) continue;
    const merges = idx.elements.filter((e) => local(e.name) === "mergeCell").map((e) => [e.attributes.ref ?? "", rangeRc(e.attributes.ref ?? "")] as const);
    // Sorted by top row; each merge is compared with the earlier ones still open at its top row. Each merge is
    // reported once, with the first range it overlaps (a file with many overlaps stays a short list).
    const sorted = merges.filter((m) => m[1]).sort((x, y) => x[1]![0] - y[1]![0]);
    let open: (typeof sorted)[number][] = [];
    for (const m of sorted) {
      const r = m[1]!;
      open = open.filter((o) => o[1]![2] >= r[0]);
      const hit = open.find((o) => o[1]![1] <= r[3] && r[1] <= o[1]![3]);
      if (hit) out.push(`${sheet}: merged ranges ${hit[0]} and ${m[0]} overlap`);
      open.push(m);
    }
    // Review 13, finding 11: a frozen pane's first scrolling cell is the one after the frozen rows and columns.
    for (const pane of idx.elements.filter((e) => local(e.name) === "pane" && /^frozen/.test(e.attributes.state ?? ""))) {
      const x = Number(pane.attributes.xSplit ?? 0), y = Number(pane.attributes.ySplit ?? 0), tl = cellRc(pane.attributes.topLeftCell ?? "A1");
      if (tl && (tl[0] !== y || tl[1] !== x)) out.push(`${sheet}: a frozen pane (${x} columns, ${y} rows) starts scrolling at ${pane.attributes.topLeftCell ?? "A1"}`);
    }
    // The shared strings are read only for a sheet whose filter has value lists (once per call).
    // Review 14, finding 2: Excel filters when the filter is set; an edit or a row insert does not filter again. So the
    // rows are held to the filter only when the save sets or changes the filter (and moves no rows).
    if (opts.filterSheets?.has(sheet) && idx.elements.some((e) => local(e.name) === "filters")) out.push(...filterProblems(sheet, idx, (sst ??= await sharedStrings(read))));
    const rels = await relsOf(sheet, read);
    const ld = idx.elements.find((e) => local(e.name) === "legacyDrawing");
    const ldRel = ld ? rels.find((r) => r.id === attr(ld.attributes, "id")) : undefined;
    if (ld && ldRel && ldRel.type !== "vmlDrawing") out.push(`${sheet}: legacyDrawing names a ${ldRel.type} relationship, not a VML drawing`);
    const cm = rels.find((r) => r.type === "comments" && !r.external);
    const ci = cm ? await xmlOf(cm.target, read) : null;
    if (!cm || !ci) continue;
    const cmT = cm.target;
    const authors = ci.elements.filter((e) => local(e.name) === "author").length;
    const used = new Set<number>();
    const refs = new Set<string>();
    for (const c of ci.elements.filter((e) => local(e.name) === "comment")) {
      const a = Number(c.attributes.authorId ?? "0");
      if (!(Number.isInteger(a) && a >= 0 && a < authors)) out.push(`${cmT}: the note on ${c.attributes.ref} names author ${c.attributes.authorId}, of ${authors}`);
      used.add(a);
      const rc = cellRc(c.attributes.ref ?? "");
      if (rc) refs.add(rc.join(","));
    }
    // An author the save added is on a note (Excel keeps an author whose notes went, so only new ones count).
    if (base) {
      const was = await xmlOf(cmT, base);
      const old = new Set(was ? was.elements.filter((e) => local(e.name) === "author").map((e) => was.text.slice(e.contentStart, e.contentEnd)) : []);
      ci.elements.filter((e) => local(e.name) === "author").forEach((e, a) => {
        if (!used.has(a) && !old.has(ci.text.slice(e.contentStart, e.contentEnd))) out.push(`${cmT}: author ${a}, which the save added, is on no note`);
      });
    }
    const vml = ldRel && ldRel.type === "vmlDrawing" ? await xmlOf(ldRel.target, read) : null;
    if (!vml) continue;
    const shapes = new Map<string, number>();
    for (const d of vml.elements.filter((e) => local(e.name) === "ClientData" && e.attributes.ObjectType === "Note")) {
      const kid = (n: string) => vml.children(d).find((k) => local(k.name) === n);
      const [r, c] = [kid("Row"), kid("Column")].map((k) => (k ? vml.text.slice(k.contentStart, k.contentEnd).trim() : ""));
      const at = `${r},${c}`;
      shapes.set(at, (shapes.get(at) ?? 0) + 1);
      // A note the editor writes is hidden (Excel's new note); counted, so a shown note of the original is not new.
      let sh = vml.elements[d.parent];
      while (sh && local(sh.name) !== "shape") sh = vml.elements[sh.parent];
      if (kid("Visible") || (sh && !/visibility:\s*hidden/.test(sh.attributes.style ?? ""))) out.push(`${ldRel!.target}: a note shape is shown on open`);
      if (!refs.has(at)) out.push(`${ldRel!.target}: a note shape is on row ${r}, column ${c}, where ${cmT} has no note`);
    }
    for (const at of refs) if ((shapes.get(at) ?? 0) !== 1) out.push(`${cmT}: the note on row,column ${at} has ${shapes.get(at) ?? 0} VML note shapes, not one`);
  }
  return out;
}

/** The shared strings' texts, in one pass over the part. */
async function sharedStrings(read: Read): Promise<string[]> {
  const sst = await xmlOf("xl/sharedStrings.xml", read);
  if (!sst) return [];
  const out: string[] = [];
  let cur: string | null = null, end = -1;
  for (const e of sst.elements) {
    if (cur !== null && e.start >= end) (out.push(cur), (cur = null));
    const l = local(e.name);
    if (l === "si") (cur = ""), (end = e.end);
    else if (cur !== null && l === "t" && !e.selfClosing && local(sst.elements[e.parent]?.name ?? "") !== "rPh") cur += unescape(sst.text.slice(e.contentStart, e.contentEnd));
  }
  if (cur !== null) out.push(cur);
  return out;
}
const unescape = (x: string) => x.replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, "&");
/**
 * Review 13, finding 11: an auto filter with value lists (`filters`) hides exactly the rows of its range
 * (below the header) whose value in a filtered column is not in that column's list. Counted, not per row:
 * a row the user hid by hand inside the range is the original's problem, and stays one through a row insert.
 * shortcut: value lists only (custom, top-10, colour and date-group filters are not evaluated); a cell's
 * value is its shared string or raw value, not its formatted text.
 */
function filterProblems(sheet: string, idx: XmlIndex, sst: string[]): string[] {
  const af = idx.elements.find((e) => local(e.name) === "autoFilter" && local(idx.elements[e.parent]?.name ?? "") === "worksheet");
  const range = af ? rangeRc(af.attributes.ref ?? "") : null;
  if (!af || !range) return [];
  const cols: { col: number; vals: Set<string>; blank: boolean }[] = [];
  for (const fc of idx.children(af).filter((e) => local(e.name) === "filterColumn")) {
    const kids = idx.children(fc);
    if (kids.length !== 1 || local(kids[0]!.name) !== "filters") continue;
    const f = kids[0]!;
    const vals = idx.children(f).filter((e) => local(e.name) === "filter").map((e) => unescape(e.attributes.val ?? "").toLowerCase());
    if (idx.children(f).some((e) => local(e.name) !== "filter")) continue; // date groups
    cols.push({ col: range[1] + Number(fc.attributes.colId ?? 0), vals: new Set(vals), blank: f.attributes.blank === "1" || f.attributes.blank === "true" });
  }
  if (!cols.length) return [];
  const rows = new Map<number, { hidden: boolean; cells: Map<number, string> }>();
  for (const r of idx.elements.filter((e) => local(e.name) === "row")) {
    const n = Number(r.attributes.r ?? 0) - 1;
    if (n <= range[0] || n > range[2]) continue;
    const cells = new Map<number, string>();
    for (const c of idx.children(r).filter((e) => local(e.name) === "c")) {
      const rc = cellRc(c.attributes.r ?? "");
      const v = idx.children(c).find((k) => local(k.name) === "v" || local(k.name) === "is");
      if (!rc || !v) continue;
      const raw = local(v.name) === "is" ? idx.text.slice(v.contentStart, v.contentEnd).replace(/<[^>]*>/g, "") : idx.text.slice(v.contentStart, v.contentEnd);
      cells.set(rc[1], unescape(c.attributes.t === "s" ? (sst[Number(raw)] ?? "") : raw));
    }
    rows.set(n, { hidden: r.attributes.hidden === "1" || r.attributes.hidden === "true", cells });
  }
  const out: string[] = [];
  for (let n = range[0] + 1; n <= range[2]; n++) {
    const row = rows.get(n);
    const keep = cols.every(({ col, vals, blank }) => {
      const v = (row?.cells.get(col) ?? "").toLowerCase();
      if (v === "") return blank;
      return vals.has(v) || (!Number.isNaN(Number(v)) && [...vals].some((x) => x !== "" && Number(x) === Number(v)));
    });
    const hidden = !!row?.hidden;
    if (keep && hidden) out.push(`${sheet}: a row the filter shows is hidden`);
    if (!keep && !hidden) out.push(`${sheet}: a row the filter hides is shown`);
  }
  return out;
}

/** `base`: the original's parts, for the rules that compare (the saved package's call only). */
export interface RefOptions {
  /** Sheets whose filter the save sets or changes (its rows are held to the filter). */
  filterSheets?: ReadonlySet<string>;
}
export async function referenceProblems(ext: string | undefined, names: string[], read: Read, base?: Read, opts: RefOptions = {}): Promise<string[]> {
  // Once each: a paragraph copied by Enter copies its style name, which is no new problem.
  if (ext === ".docx") {
    const all = await docxProblems(names, read);
    return [...new Set(all.filter((x) => !x.includes("a table whose cells"))), ...all.filter((x) => x.includes("a table whose cells"))];
  }
  if (ext === ".pptx") return pptxProblems(names, read);
  if (ext === ".xlsx") return xlsxProblems(names, read, base, opts);
  return [];
}
