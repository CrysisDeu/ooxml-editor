/**
 * Add, rename, delete and reorder sheets as range replacements, plus the list of
 * parts to add or remove (add and delete change the ZIP entry list).
 *
 * Kept consistent: <sheets>, definedNames (text and localSheetId), bookViews
 * activeTab/firstSheet, formulas on every sheet (cells, conditional formatting,
 * data validation, x14 xm:f), hyperlink locations, chart series formulas and
 * pivot-cache sources (rename only), calcChain (delete), workbook.xml.rels,
 * [Content_Types].xml and docProps/app.xml (TitlesOfParts and HeadingPairs).
 */
import type { OpcPackage, TextEdit, XmlElementSpan, XmlIndex } from "@ooxml-editor/opc-patch";
import { CHART_PART, escapeAttr, escapeText, local, PIVOT_CACHE_PART } from "./a1.js";
import { setAttr } from "./patch.js";
import { CannotMove, hasThreeD, retargetSheet, scanFormula } from "./refs.js";
import { effectiveFormulas, type FormulaFix, type ValueSource } from "./structural.js";
import { dropCalcChain, mergeParts } from "./calc-chain.js";
import { partNameIn, readRels, relsPartName, slashed, textOf, type SheetXml, type WorkbookXml } from "./workbook.js";
import { KeyedEdits, keyAround, keyAs } from "./declare.js";
import { badSheetName, keyOf } from "@ooxml-editor/keys";

export type SheetAction =
  | { kind: "rename"; sheet: string; to: string }
  | { kind: "move"; sheet: string; to: number }
  | { kind: "add"; name?: string }
  | { kind: "delete"; sheet: string };

export interface SheetPlanResult {
  parts: Map<string, { edits: TextEdit[]; declared: string; keys: string[] }>;
  add: { name: string; text: string }[];
  remove: string[];
  formulas: FormulaFix[];
  names: { name: string; scope: number | null; text: string }[];
  /** Sheet names in <sheets> order after the action. */
  order: string[];
  /** The sheet the action is about, by its new name (the added sheet for add). */
  target: string;
}

const startTag = (idx: XmlIndex, el: XmlElementSpan) => idx.text.slice(el.start, el.selfClosing ? el.end : el.contentStart);
const prefixOf = (el: XmlElementSpan) => (el.name.includes(":") ? el.name.slice(0, el.name.indexOf(":") + 1) : "");
const same = (a: string, b: string) => a.toUpperCase() === b.toUpperCase();

/** Excel's rules for a sheet name (shared with the round-trip harness, L12). */
export { badSheetName };

interface Rewriter {
  /** New formula text, or the same text when nothing changes. */
  formula(text: string, formulaSheet: string): string;
  /** New hyperlink location, or the same. */
  location?(loc: string): string;
}

/** Formula edits on one worksheet part (cells, CF, DV, x14, hyperlinks). */
function rewriteSheet(sh: SheetXml, rw: Rewriter, values: ValueSource | undefined, fixes: FormulaFix[]): { edits: TextEdit[]; outside: boolean; keys: string[] } {
  const idx = sh.index;
  const K = new KeyedEdits();
  const edits = K.edits;
  let outside = false;
  const eff = effectiveFormulas(sh);
  for (const c of sh.cells.values()) {
    if (!c.f) continue;
    const effText = eff.get(c.ref);
    if (effText !== undefined) fixes.push({ sheet: sh.name, ref: c.ref, text: rw.formula(effText, sh.name) });
    // Only the stored text changes: a shared master carries the group's text, followers have none.
    const own = c.f.text;
    const nt = own ? rw.formula(own, sh.name) : own;
    const val = values ? values(sh.name, c.ref, c) : undefined;
    if (nt === own && !val) continue;
    let tag = startTag(idx, c.el).replace(/\s*\/>$/, ">");
    if (val) tag = setAttr(tag, "t", val.t);
    const p = prefixOf(c.el);
    let inner = "";
    for (const k of idx.children(c.el)) {
      const n = local(k.name);
      if (n === "f" && nt !== own) inner += (k.selfClosing ? startTag(idx, k).replace(/\s*\/>$/, ">") : startTag(idx, k)) + escapeText(nt) + `</${k.name}>`;
      else if (n === "v" && val) inner += val.v !== "" ? `<${p}v>${val.v}</${p}v>` : "";
      else inner += idx.text.slice(k.start, k.end);
    }
    if (val && val.v !== "" && !c.v) inner += `<${p}v>${val.v}</${p}v>`;
    K.push({ start: c.el.start, end: c.el.end, insert: `${tag}${inner}</${c.el.name}>` }, keyOf(idx, c.el));
  }
  const sd = sh.sheetData;
  for (const el of idx.elements) {
    if (el.depth === 0 || (el.start >= sd.start && el.end <= sd.end)) continue;
    const n = local(el.name);
    const parent = el.parent >= 0 ? local(idx.elements[el.parent]!.name) : "";
    const isFormula = (["formula", "formula1", "formula2"].includes(n) && (parent === "cfRule" || parent === "dataValidation")) || el.name === "xm:f";
    if (isFormula && !el.selfClosing) {
      const t = textOf(idx, el);
      const nt = rw.formula(t, sh.name);
      if (nt !== t) {
        K.push({ start: el.contentStart, end: el.contentEnd, insert: escapeText(nt) }, keyAround(idx, el));
        outside = true;
      }
    }
    if (n === "hyperlink" && el.attributes.location && rw.location) {
      const nl = rw.location(el.attributes.location);
      if (nl !== el.attributes.location) {
        K.push({ start: el.start, end: el.selfClosing ? el.end : el.contentStart, insert: setAttr(startTag(idx, el), "location", nl) }, keyAround(idx, el));
        outside = true;
      }
    }
  }
  edits.sort((a, b) => a.start - b.start);
  return { edits, outside, keys: [...K.keys] };
}

/** docProps/app.xml titles: apply `fn` to the worksheet titles list. */
async function appXmlEdits(pkg: OpcPackage, fn: (titles: string[]) => string[], renameNamed?: (t: string) => string): Promise<{ part: string; edits: TextEdit[]; declared: string; keys: string[] } | null> {
  const part = partNameIn(pkg, "docProps/app.xml") ?? "docProps/app.xml";
  if (!pkg.entries.some((e) => e.name === part)) return null;
  const idx = await pkg.indexXml(part);
  const root = idx.elements[0]!;
  const find = (name: string) => idx.elements.find((e) => local(e.name) === name);
  const heading = find("HeadingPairs");
  const titles = find("TitlesOfParts");
  if (!heading || !titles) return null;
  const hv = idx.elements.find((e) => local(e.name) === "vector" && e.parent === heading.index);
  const tv = idx.elements.find((e) => local(e.name) === "vector" && e.parent === titles.index);
  if (!hv || !tv || tv.selfClosing) return null;
  // HeadingPairs: variant pairs (name, count). Titles are listed in the same order.
  const variants = idx.children(hv).filter((e) => local(e.name) === "variant");
  const pairs: { name: string; countEl?: XmlElementSpan; count: number }[] = [];
  for (let i = 0; i + 1 < variants.length; i += 2) {
    const nameEl = idx.elements.find((e) => e.parent === variants[i]!.index);
    const cntEl = idx.elements.find((e) => e.parent === variants[i + 1]!.index);
    pairs.push({ name: nameEl ? textOf(idx, nameEl) : "", countEl: cntEl, count: cntEl ? Number(textOf(idx, cntEl)) : 0 });
  }
  const items = idx.children(tv).filter((e) => local(e.name) === "lpstr");
  let at = 0;
  const K = new KeyedEdits();
  const edits = K.edits;
  let wsGroup: { start: number; count: number; pair: (typeof pairs)[number] } | null = null;
  for (const p of pairs) {
    if (/^(Worksheets|Arbeitsblätter|Feuilles de calcul)$/i.test(p.name) || (!wsGroup && /sheet|blatt|feuille/i.test(p.name) && !/chart/i.test(p.name))) wsGroup ??= { start: at, count: p.count, pair: p };
    at += p.count;
  }
  if (!wsGroup || at !== items.length) return null; // a layout we do not know: leave app.xml alone
  const oldTitles = items.slice(wsGroup.start, wsGroup.start + wsGroup.count).map((e) => textOf(idx, e));
  const newTitles = fn(oldTitles);
  const p = prefixOf(items[0] ?? tv);
  const first = items[wsGroup.start];
  const xmlList = newTitles.map((t) => `<${p}lpstr>${escapeText(t)}</${p}lpstr>`).join("");
  if (wsGroup.count === 0) K.push({ start: tv.contentStart, end: tv.contentStart, insert: xmlList }, keyAround(idx, tv));
  else K.push({ start: first!.start, end: items[wsGroup.start + wsGroup.count - 1]!.end, insert: xmlList }, keyAround(idx, tv));
  if (renameNamed) {
    for (const e of [...items.slice(0, wsGroup.start), ...items.slice(wsGroup.start + wsGroup.count)]) {
      const t = textOf(idx, e);
      const nt = renameNamed(t);
      if (nt !== t) K.push({ start: e.contentStart, end: e.contentEnd, insert: escapeText(nt) }, keyAround(idx, e));
    }
  }
  if (newTitles.length !== oldTitles.length) {
    K.push({ start: tv.start, end: tv.contentStart, insert: setAttr(startTag(idx, tv), "size", String(items.length + newTitles.length - oldTitles.length)) }, keyAround(idx, tv));
    const ce = wsGroup.pair.countEl;
    if (ce && !ce.selfClosing) K.push({ start: ce.contentStart, end: ce.contentEnd, insert: String(newTitles.length) }, keyAround(idx, ce));
  }
  const changed = newTitles.join("\u0000") !== oldTitles.join("\u0000") || edits.length > 1;
  if (!changed) return null;
  edits.sort((a, b) => a.start - b.start);
  return { part, edits, declared: root.name, keys: [...K.keys] };
}

const WORKSHEET_CT = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";
const WORKSHEET_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet";
const STRICT_WORKSHEET_REL = "http://purl.oclc.org/ooxml/officeDocument/relationships/worksheet";

function relsName(part: string): string {
  const i = part.lastIndexOf("/");
  return `${part.slice(0, i + 1)}_rels/${part.slice(i + 1)}.rels`;
}
function relTarget(from: string, to: string): string {
  const a = slashed(from).split("/").slice(0, -1);
  const b = to.split("/");
  let k = 0;
  while (k < a.length && k < b.length - 1 && a[k] === b[k]) k++;
  return [...a.slice(k).map(() => ".."), ...b.slice(k)].join("/");
}

/**
 * Parts reached from `part` through relationships (transitively) that nothing else in the package reaches:
 * the parts that go when `part` goes. Missing targets are left out.
 */
async function ownedParts(pkg: OpcPackage, part: string): Promise<string[]> {
  const files = new Set(pkg.entries.filter((e) => !e.directory).map((e) => e.name));
  const edges = new Map<string, string[]>();
  const out = async (src: string) => {
    let t = edges.get(src);
    if (!t) edges.set(src, (t = (await readRels(pkg, src)).filter((r) => !r.external && files.has(r.target)).map((r) => r.target)));
    return t;
  };
  const walk = async (from: string, skip: string | null) => {
    const seen = new Set([from]);
    const queue = [from];
    while (queue.length) for (const t of await out(queue.shift()!)) if (t !== skip && !seen.has(t)) (seen.add(t), queue.push(t));
    return seen;
  };
  const kept = await walk("", part);
  return [...(await walk(part, null))].filter((p) => p !== part && !kept.has(p));
}

/** Plan one sheet action. `values` gives new cached values for formula cells (by their position). */
export async function planSheetOp(pkg: OpcPackage, wb: WorkbookXml, action: SheetAction, values?: ValueSource): Promise<SheetPlanResult> {
  const wIdx = wb.workbookIndex;
  const wRoot = wIdx.elements[0]!;
  const sheetsEl = wIdx.elements.find((e) => local(e.name) === "sheets" && e.depth === 1);
  if (!sheetsEl || sheetsEl.selfClosing) throw new CannotMove("workbook.xml has no <sheets>");
  const sheetEls = wIdx.children(sheetsEl).filter((e) => local(e.name) === "sheet");
  const names = sheetEls.map((e) => e.attributes.name ?? "");
  const parts = new Map<string, { edits: TextEdit[]; declared: string; keys: string[] }>();
  const WK = new KeyedEdits();
  const wbEdits = WK.edits;
  const formulas: FormulaFix[] = [];
  const nameFixes: SheetPlanResult["names"] = [];
  const add: SheetPlanResult["add"] = [];
  const remove: string[] = [];
  const allFormulaTexts = (): string[] => {
    const out: string[] = [];
    for (const sh of wb.sheets) for (const t of effectiveFormulas(sh).values()) out.push(t);
    for (const d of wb.definedNames) out.push(d.text);
    return out;
  };
  const indexOf = (n: string) => names.findIndex((x) => same(x, n));
  let order = [...names];
  let target = "";
  let wbDeclared: string = sheetsEl.name;

  /** Rewrite every formula on every remaining worksheet, plus defined names. */
  const rewriteAll = (rw: Rewriter, skipSheet?: string) => {
    for (const sh of wb.sheets) {
      if (skipSheet && same(sh.name, skipSheet)) continue;
      const r = rewriteSheet(sh, rw, values, formulas);
      if (r.edits.length) parts.set(sh.part, { edits: r.edits, declared: r.outside ? sh.index.elements[0]!.name : sh.sheetData.name, keys: r.keys });
    }
    for (const el of wIdx.elements) {
      if (local(el.name) !== "definedName" || el.selfClosing) continue;
      const t = textOf(wIdx, el);
      const nt = rw.formula(t, "");
      if (nt !== t) {
        WK.push({ start: el.contentStart, end: el.contentEnd, insert: escapeText(nt) }, keyOf(wIdx, el));
        const sc = el.attributes.localSheetId;
        nameFixes.push({ name: el.attributes.name ?? "", scope: sc === undefined ? null : Number(sc), text: nt });
        wbDeclared = wRoot.name;
      }
    }
  };

  /** Renumber localSheetId and bookViews when sheet positions change. map[old] = new index or -1. */
  const renumber = (map: number[]) => {
    for (const el of wIdx.elements) {
      const n = local(el.name);
      if (n === "definedName" && el.attributes.localSheetId !== undefined) {
        const nv = map[Number(el.attributes.localSheetId)];
        if (nv === undefined || nv === Number(el.attributes.localSheetId)) continue;
        if (nv < 0) WK.push({ start: el.start, end: el.end, insert: "" }, keyOf(wIdx, el));
        else {
          const tag = setAttr(startTag(wIdx, el), "localSheetId", String(nv));
          WK.push({ start: el.start, end: el.selfClosing ? el.end : el.contentStart, insert: tag }, keyOf(wIdx, el), keyAs(wIdx, el, tag));
        }
        wbDeclared = wRoot.name;
      }
      if (n === "workbookView") {
        let tag = startTag(wIdx, el);
        const t0 = tag;
        for (const a of ["activeTab", "firstSheet"]) {
          if (el.attributes[a] === undefined) continue;
          let nv = map[Number(el.attributes[a])];
          if (nv === undefined) continue;
          if (nv < 0) nv = Math.max(0, Math.min(Number(el.attributes[a]), map.filter((x) => x >= 0).length - 1));
          tag = setAttr(tag, a, String(nv));
        }
        if (tag !== t0) {
          WK.push({ start: el.start, end: el.selfClosing ? el.end : el.contentStart, insert: tag }, keyAround(wIdx, el));
          wbDeclared = wRoot.name;
        }
      }
    }
  };

  if (action.kind === "rename") {
    const i = indexOf(action.sheet);
    if (i < 0) throw new CannotMove(`There is no sheet "${action.sheet}".`);
    const bad = badSheetName(action.to, names, action.sheet);
    if (bad) throw new CannotMove(bad);
    const old = names[i]!;
    if (allFormulaTexts().some((t) => scanFormula(t).threeD.some(([a, b]) => same(a, old) || same(b, old)))) throw new CannotMove(`A 3-D reference names "${old}"; renaming it is not supported yet.`);
    const el = sheetEls[i]!;
    WK.push({ start: el.start, end: el.selfClosing ? el.end : el.contentStart, insert: setAttr(startTag(wIdx, el), "name", action.to) }, keyOf(wIdx, el));
    const rw: Rewriter = { formula: (t) => retargetSheet(t, old, action.to), location: (l) => retargetSheet(l, old, action.to) };
    rewriteAll(rw);
    // Charts and pivot caches that read the sheet.
    for (const e of pkg.entries) {
      if (CHART_PART.test(e.name)) {
        const idx = await pkg.indexXml(e.name);
        const CK = new KeyedEdits();
        const edits = CK.edits;
        for (const f of idx.elements) {
          if (local(f.name) !== "f" || f.selfClosing) continue;
          const t = textOf(idx, f);
          const nt = retargetSheet(t, old, action.to);
          if (nt !== t) CK.push({ start: f.contentStart, end: f.contentEnd, insert: escapeText(nt) }, keyAround(idx, f));
        }
        if (edits.length) parts.set(e.name, { edits, declared: idx.elements[0]!.name, keys: [...CK.keys] });
      }
      if (PIVOT_CACHE_PART.test(e.name)) {
        const idx = await pkg.indexXml(e.name);
        const edits: TextEdit[] = [];
        for (const f of idx.elements) if (local(f.name) === "worksheetSource" && f.attributes.sheet && same(f.attributes.sheet, old)) edits.push({ start: f.start, end: f.selfClosing ? f.end : f.contentStart, insert: setAttr(startTag(idx, f), "sheet", action.to) });
        if (edits.length) parts.set(e.name, { edits, declared: idx.elements[0]!.name, keys: [] });
      }
    }
    const app = await appXmlEdits(pkg, (ts) => ts.map((t) => (same(t, old) ? action.to : t)), (t) => (t.toUpperCase().startsWith(old.toUpperCase() + "!") ? action.to + t.slice(old.length) : t.toUpperCase().startsWith(`'${old.toUpperCase()}'!`) ? `'${action.to}'` + t.slice(old.length + 2) : t));
    if (app) parts.set(app.part, { edits: app.edits, declared: app.declared, keys: app.keys });
    order = names.map((n, k) => (k === i ? action.to : n));
    target = action.to;
  } else if (action.kind === "move") {
    const i = indexOf(action.sheet);
    if (i < 0) throw new CannotMove(`There is no sheet "${action.sheet}".`);
    const to = Math.max(0, Math.min(names.length - 1, action.to));
    if (to === i) throw new CannotMove("The sheet is already there.");
    if (allFormulaTexts().some(hasThreeD)) throw new CannotMove("A 3-D reference (Sheet1:Sheet3!A1) depends on sheet order; moving sheets is not supported then.");
    const idxs = names.map((_, k) => k);
    idxs.splice(i, 1);
    idxs.splice(to, 0, i);
    // idxs[new] = old
    const xml = idxs.map((k) => wIdx.text.slice(sheetEls[k]!.start, sheetEls[k]!.end));
    WK.push({ start: sheetEls[0]!.start, end: sheetEls[sheetEls.length - 1]!.end, insert: xml.join("") }, ...sheetEls.map((e) => keyOf(wIdx, e)));
    const map: number[] = [];
    idxs.forEach((oldK, newK) => (map[oldK] = newK));
    renumber(map);
    order = idxs.map((k) => names[k]!);
    const worksheetsOrder = order.filter((n) => wb.sheets.some((s) => s.name === n));
    const app = await appXmlEdits(pkg, (ts) => (ts.length === worksheetsOrder.length && ts.every((t) => worksheetsOrder.includes(t)) ? worksheetsOrder : ts));
    if (app) parts.set(app.part, { edits: app.edits, declared: app.declared, keys: app.keys });
    target = action.sheet;
    // Formulas do not change; the engine still needs every formula listed for its own check.
    for (const sh of wb.sheets) for (const [ref, text] of effectiveFormulas(sh)) formulas.push({ sheet: sh.name, ref, text });
  } else if (action.kind === "add") {
    let n = names.length + 1;
    let name = action.name ?? `Sheet${n}`;
    while (!action.name && names.some((x) => same(x, name))) name = `Sheet${++n}`;
    const bad = badSheetName(name, names);
    if (bad) throw new CannotMove(bad);
    // Review 10, finding 12: a name an existing relationship points at is taken even when the
    // part is missing (tealeg badfile_noWorksheets.xlsx), or two sheets would share one part.
    const taken = new Set([...pkg.entries.map((e) => slashed(e.name).toLowerCase()), ...(await readRels(pkg, wb.workbookPart)).filter((x) => !x.external).map((x) => x.target.replace(/^\//, "").toLowerCase())]);
    let k = 1;
    while (taken.has(`xl/worksheets/sheet${k}.xml`)) k++;
    const part = `xl/worksheets/sheet${k}.xml`;
    const rels = relsPartName(pkg, wb.workbookPart);
    const relIdx = await pkg.indexXml(rels);
    const ids = new Set(relIdx.elements.map((e) => e.attributes.Id).filter(Boolean));
    let r = ids.size + 1;
    while (ids.has(`rId${r}`)) r++;
    const rid = `rId${r}`;
    const relRoot = relIdx.elements[0]!;
    // A Strict workbook (review 8 sweep: LibreOffice's user_defined_function.xlsx) names its
    // relationships in the Strict namespace: the new sheet uses the namespaces the workbook uses.
    const strict = (wRoot.attributes[wRoot.name.includes(":") ? `xmlns:${wRoot.name.split(":")[0]}` : "xmlns"] ?? "") === "http://purl.oclc.org/ooxml/spreadsheetml/main";
    const relType = relIdx.elements.find((e) => local(e.name) === "Relationship" && (e.attributes.Type ?? "").endsWith("/worksheet"))?.attributes.Type ?? (strict ? STRICT_WORKSHEET_REL : WORKSHEET_REL);
    parts.set(rels, { edits: [{ start: relRoot.contentEnd, end: relRoot.contentEnd, insert: `<${prefixOf(relRoot)}Relationship Id="${rid}" Type="${escapeAttr(relType)}" Target="${escapeAttr(relTarget(wb.workbookPart, part))}"/>` }], declared: relRoot.name, keys: [`rel:${rid}`] });
    const ctName = partNameIn(pkg, "[Content_Types].xml") ?? "[Content_Types].xml";
    const ctIdx = await pkg.indexXml(ctName);
    const ctRoot = ctIdx.elements[0]!;
    parts.set(ctName, { edits: [{ start: ctRoot.contentEnd, end: ctRoot.contentEnd, insert: `<${prefixOf(ctRoot)}Override PartName="/${part}" ContentType="${WORKSHEET_CT}"/>` }], declared: ctRoot.name, keys: [`override:/${part}`] });
    const maxId = Math.max(0, ...sheetEls.map((e) => Number(e.attributes.sheetId ?? 0)));
    // The relationship prefix the new <sheet> uses must be declared where it lands (review 6,
    // finding 2: Open XML SDK declares xmlns:r on each <x:sheet>, not on the root). Use a prefix
    // bound to the relationships namespace on <sheets> or above; else declare r on the element.
    const REL_NS = strict ? "http://purl.oclc.org/ooxml/officeDocument/relationships" : "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    let inScope: string | undefined;
    for (let el: typeof sheetsEl | undefined = sheetsEl; el && !inScope; el = el.parent >= 0 ? wIdx.elements[el.parent] : undefined)
      inScope = Object.entries(el.attributes).find(([k, v]) => k.startsWith("xmlns:") && v === REL_NS)?.[0].slice(6);
    const ridAttr = `${inScope ?? "r"}:id`;
    const nsDecl = inScope ? "" : ` xmlns:r="${REL_NS}"`;
    WK.push({ start: sheetsEl.contentEnd, end: sheetsEl.contentEnd, insert: `<${prefixOf(sheetsEl)}sheet name="${escapeAttr(name)}" sheetId="${maxId + 1}" ${ridAttr}="${rid}"${nsDecl}/>` }, `sheet:${rid}`);
    const ns = wRoot.attributes.xmlns ?? "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    add.push({
      name: part,
      text: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="${ns}" xmlns:r="${REL_NS}"><dimension ref="A1"/><sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/><sheetData/><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>`,
    });
    const app = await appXmlEdits(pkg, (ts) => [...ts, name]);
    if (app) parts.set(app.part, { edits: app.edits, declared: app.declared, keys: app.keys });
    order = [...names, name];
    target = name;
    for (const sh of wb.sheets) for (const [ref, text] of effectiveFormulas(sh)) formulas.push({ sheet: sh.name, ref, text });
  } else {
    const i = indexOf(action.sheet);
    if (i < 0) throw new CannotMove(`There is no sheet "${action.sheet}".`);
    const sh = wb.sheets.find((s) => same(s.name, action.sheet));
    if (!sh) throw new CannotMove("Only worksheets can be deleted here (not chart sheets).");
    const visible = sheetEls.filter((e) => !e.attributes.state || e.attributes.state === "visible");
    if (names.length === 1 || (visible.length === 1 && visible[0] === sheetEls[i])) throw new CannotMove("A workbook must keep at least one visible sheet.");
    const old = names[i]!;
    if (allFormulaTexts().some((t) => scanFormula(t).threeD.some(([a, b]) => same(a, old) || same(b, old)))) throw new CannotMove(`A 3-D reference names "${old}"; deleting it is not supported yet.`);
    // Parts the sheet owns go with it (p-xlsx): every part reached only through the sheet's relationships
    // (drawings and their pictures and charts, notes and their VML, tables, controls, embeddings), as
    // Excel drops them. A part anything else still reaches stays.
    const owned = await ownedParts(pkg, sh.part);
    for (const r of await readRels(pkg, sh.part)) {
      if (r.external) continue;
      // A pivot table's cache is the workbook's (pivotCaches): it would be left behind with its records.
      if (r.type.endsWith("/pivotTable")) throw new CannotMove(`The sheet has pivotTable content; deleting it is not supported yet.`);
    }
    // A formula elsewhere that names one of the sheet's tables (Table1[Col]) would lose its table.
    const others = wb.sheets.filter((x) => x !== sh).flatMap((x) => [...effectiveFormulas(x).values()]).concat(wb.definedNames.map((d) => d.text));
    for (const o of owned.filter((x) => /\/tables\/[^/]+\.xml$/i.test(x))) {
      const root = (await pkg.indexXml(o)).elements[0];
      const tname = root?.attributes.displayName ?? root?.attributes.name;
      if (tname && others.some((t) => new RegExp(`(^|[^\\w.])${tname.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")}(\\[|$|[^\\w.])`, "i").test(t))) throw new CannotMove(`A formula on another sheet uses table "${tname}" of this sheet; deleting it is not supported then.`);
    }
    for (const e of pkg.entries) {
      if (owned.includes(e.name)) continue; // the sheet's own charts go with it
      if (CHART_PART.test(e.name) || PIVOT_CACHE_PART.test(e.name)) {
        const t = await pkg.readText(e.name);
        if (new RegExp(`(sheet="${old.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")}")|(['>(,]?${old.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")}'?!)`, "i").test(t)) throw new CannotMove(`A chart or pivot table reads data from "${old}"; deleting it is not supported yet.`);
      }
    }
    const el = sheetEls[i]!;
    WK.push({ start: el.start, end: el.end, insert: "" }, keyOf(wIdx, el));
    const map = names.map((_, k) => (k < i ? k : k === i ? -1 : k - 1));
    renumber(map);
    rewriteAll({ formula: (t) => retargetSheet(t, old, null) }, old);
    // Names scoped to the deleted sheet are removed by renumber(); drop their engine fixes.
    const relsPart = relsPartName(pkg, wb.workbookPart);
    const relIdx = await pkg.indexXml(relsPart);
    const rid = Object.entries(el.attributes).find(([a]) => a.endsWith(":id"))?.[1];
    const relEl = relIdx.elements.find((e) => local(e.name) === "Relationship" && e.attributes.Id === rid);
    if (relEl) parts.set(relsPart, { edits: [{ start: relEl.start, end: relEl.end, insert: "" }], declared: relIdx.elements[0]!.name, keys: [keyOf(relIdx, relEl)!] });
    const ctName = partNameIn(pkg, "[Content_Types].xml") ?? "[Content_Types].xml";
    const ctIdx = await pkg.indexXml(ctName);
    // The sheet's own .rels goes too; some writers give it an Override (POI 59775: review 6 sweep).
    const gone = [sh.part, relsPartName(pkg, sh.part), ...owned, ...owned.map((o) => relsPartName(pkg, o))];
    const ctEdits = ctIdx.elements.filter((e) => local(e.name) === "Override" && gone.some((g) => (e.attributes.PartName ?? "").toLowerCase() === "/" + slashed(g).toLowerCase())).map((e) => ({ start: e.start, end: e.end, insert: "", key: keyOf(ctIdx, e)! }));
    if (ctEdits.length) parts.set(ctName, { edits: ctEdits.map(({ key: _k, ...e }) => e), declared: ctIdx.elements[0]!.name, keys: ctEdits.map((e) => e.key) });
    remove.push(sh.part);
    if (pkg.entries.some((e) => e.name === relsPartName(pkg, sh.part))) remove.push(relsPartName(pkg, sh.part));
    for (const o of owned) {
      if (pkg.entries.some((e) => e.name === o)) remove.push(o);
      const rels = relsPartName(pkg, o);
      if (pkg.entries.some((e) => e.name === rels)) remove.push(rels);
    }
    // calcChain entries of the sheet go.
    if (wb.calcChainPart) {
      const idx = await pkg.indexXml(wb.calcChainPart);
      const root = idx.elements[0]!;
      const entries = idx.children(root).filter((k) => local(k.name) === "c");
      let cur = "";
      const info = entries.map((e) => {
        if (e.attributes.i !== undefined) cur = e.attributes.i;
        return { e, i: cur };
      });
      const drop = new Set(info.filter((x) => x.i === sh.sheetId).map((x) => x.e.index));
      // The sheet holds every formula of the workbook: the chain goes (calc-chain.ts).
      const all = drop.size === entries.length && drop.size > 0;
      if (all) {
        const d = await dropCalcChain(pkg, wb);
        mergeParts(parts, d.parts);
        remove.push(...d.remove);
      }
      const CK = new KeyedEdits();
      const ccEdits = CK.edits;
      for (let k = 0; k < info.length; k++) {
        const { e, i: ii } = info[k]!;
        if (drop.has(e.index)) {
          CK.push({ start: e.start, end: e.end, insert: "" }, keyOf(idx, e));
          continue;
        }
        if (e.attributes.i === undefined) {
          const prev = info.slice(0, k).reverse().find((x) => !drop.has(x.e.index));
          if (!prev || prev.i !== ii) CK.push({ start: e.start, end: e.selfClosing ? e.end : e.contentStart, insert: setAttr(startTag(idx, e), "i", ii) }, keyOf(idx, e));
        }
      }
      if (ccEdits.length && !all) parts.set(wb.calcChainPart, { edits: ccEdits, declared: root.name, keys: [...CK.keys] });
    }
    const app = await appXmlEdits(pkg, (ts) => ts.filter((t) => !same(t, old)), undefined);
    if (app) parts.set(app.part, { edits: app.edits, declared: app.declared, keys: app.keys });
    order = names.filter((_, k) => k !== i);
    target = order[Math.min(i, order.length - 1)]!;
    wbDeclared = wRoot.name;
  }
  if (wbEdits.length) {
    wbEdits.sort((a, b) => a.start - b.start || a.end - b.end);
    // Removing a definedName and editing its content cannot both happen: drop inner edits of removed spans.
    const removed = wbEdits.filter((e) => e.insert === "" && e.end > e.start);
    const kept = wbEdits.filter((e) => !removed.some((r) => r !== e && e.start >= r.start && e.end <= r.end));
    parts.set(wb.workbookPart, { edits: kept, declared: wbEdits.length === 1 && wbDeclared === sheetsEl.name ? sheetsEl.name : wRoot.name, keys: [...WK.keys] });
  }
  return { parts, add, remove, formulas, names: nameFixes, order, target };
}
