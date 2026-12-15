/**
 * Slide operations: add from a layout, duplicate, delete, move. Each one
 * computes the new value of every part it touches (presentation.xml, its
 * rels, [Content_Types].xml, the slide and notes parts and their rels) and
 * returns them as one change set; the editor writes them and keeps the
 * before values for undo. Nothing else in the package changes.
 *
 * What the operations declare to the round-trip harness (docs/lossless.md):
 * presentation.xml `p:sldIdLst{sldId:<r:id>}` (or `p:presentation{sldId:…,ext:<sections uri>}`
 * when sections are kept in step), its rels `Relationships{rel:<Id>}`, content
 * types `Types{override:<PartName>}`, and the added / removed parts.
 */
import { indexXml, type XmlElementSpan, type XmlIndex } from "@ooxml-editor/opc-patch";
import type { Deck, PartValue } from "./deck.js";
import { addOverride, addRel, CT, readRels, relBase, relative, relsOf, removeOverride, removeRel, type Rel } from "./package-xml.js";

export const PRES = "ppt/presentation.xml";
export const PRES_RELS = "ppt/_rels/presentation.xml.rels";
export const CTYPES = "[Content_Types].xml";
export const SECTIONS_URI = "{521415D9-36F7-43E2-AB2F-B90AF26B5E84}";

/** What one slide operation changes: part -> new value, plus the keys to declare. */
export interface ChangeSet {
  parts: Map<string, PartValue>;
  /** part -> [element, keys] */
  decl: Map<string, { element: string; keys: Set<string> }>;
  /** Slide index to show afterwards. */
  show: number;
  /** Review 13, finding 3: added part -> the part it is a copy of (Duplicate Slide), declared to the harness. */
  copies?: Map<string, string>;
}

export interface SlideEntry {
  id: string; // p:sldId@id
  rId: string;
  part: string;
  el: XmlElementSpan;
}

function newSet(show: number): ChangeSet {
  return { parts: new Map(), decl: new Map(), show };
}

function declare(cs: ChangeSet, part: string, element: string, key: string): void {
  const d = cs.decl.get(part);
  if (!d) cs.decl.set(part, { element, keys: new Set([key]) });
  else {
    // A wider element wins (p:presentation over p:sldIdLst).
    if (element === "p:presentation") d.element = element;
    d.keys.add(key);
  }
}

/** The slides in p:sldIdLst order. */
export function slideList(presText: string, rels: Rel[]): SlideEntry[] {
  const idx = indexXml(presText);
  const byId = new Map(rels.map((r) => [r.id, r]));
  return idx.elements
    .filter((e) => e.name === "p:sldId")
    .map((el) => ({ id: el.attributes.id ?? "", rId: el.attributes["r:id"] ?? "", part: byId.get(el.attributes["r:id"] ?? "")?.part ?? "", el }));
}

class Work {
  readonly cs: ChangeSet;
  private readonly cache = new Map<string, PartValue>();
  constructor(readonly deck: Deck, show: number) {
    this.cs = newSet(show);
  }
  async get(name: string): Promise<string | null> {
    if (this.cache.has(name)) {
      const v = this.cache.get(name)!;
      return v === null ? null : typeof v === "string" ? v : new TextDecoder().decode(v);
    }
    return this.deck.has(name) ? this.deck.readText(name) : null;
  }
  has(name: string): boolean {
    return this.cache.has(name) ? this.cache.get(name) !== null : this.deck.has(name);
  }
  set(name: string, v: PartValue): void {
    this.cache.set(name, v);
    this.cs.parts.set(name, v);
  }
  async rels(part: string): Promise<Rel[]> {
    const t = await this.get(relsOf(part));
    return t ? readRels(t, part) : [];
  }
  /** A free part name, also against parts this change set adds. */
  free(make: (n: number) => string): string {
    for (let n = 1; ; n++) {
      const name = this.deck.freeName(make, n);
      if (!this.cs.parts.has(name) || this.cs.parts.get(name) === null) return name;
    }
  }
}

/** Every part's rels that point at `part` (other than `except`). */
async function referrers(w: Work, part: string, except: Set<string>): Promise<string[]> {
  const out: string[] = [];
  for (const n of w.deck.names()) {
    if (!n.endsWith(".rels") || except.has(n) || !w.has(n)) continue;
    const m = /^(.*?)_rels\/([^/]+)\.rels$/.exec(n);
    const owner = m ? `${m[1]}${m[2]}` : "";
    if (!m || except.has(owner)) continue;
    const t = await w.get(n);
    if (t && readRels(t, owner).some((r) => r.part === part)) out.push(owner);
  }
  return out;
}

/** Insert a p:sldId for rId after position `after` (-1: first) in the list. */
function insertSldId(pres: string, after: number, xml: string): string {
  const idx = indexXml(pres);
  const ids = idx.elements.filter((e) => e.name === "p:sldId");
  if (after >= 0 && ids[after]) return pres.slice(0, ids[after]!.end) + xml + pres.slice(ids[after]!.end);
  if (ids[0]) return pres.slice(0, ids[0].start) + xml + pres.slice(ids[0].start);
  const list = idx.elements.find((e) => e.name === "p:sldIdLst");
  if (list) return list.selfClosing ? pres.slice(0, list.start) + `<p:sldIdLst>${xml}</p:sldIdLst>` + pres.slice(list.end) : pres.slice(0, list.contentEnd) + xml + pres.slice(list.contentEnd);
  // ECMA-376 order: sldMasterIdLst, notesMasterIdLst?, handoutMasterIdLst?, sldIdLst.
  const prev = [...idx.elements].reverse().find((e) => /^p:(sldMasterIdLst|notesMasterIdLst|handoutMasterIdLst)$/.test(e.name) && e.depth === 1);
  if (!prev) throw new Error("presentation.xml has no p:sldMasterIdLst");
  return pres.slice(0, prev.end) + `<p:sldIdLst>${xml}</p:sldIdLst>` + pres.slice(prev.end);
}

const SLD_ID_MIN = 256, SLD_ID_MAX = 2147483647;
function newSldId(pres: string): string {
  const ids = indexXml(pres).elements.filter((e) => e.name === "p:sldId").map((e) => Number(e.attributes.id));
  const max = Math.max(SLD_ID_MIN - 1, ...ids.filter(Number.isFinite));
  if (max + 1 > SLD_ID_MAX) throw new Error("no free slide id");
  return String(max + 1);
}

/** Sections (p14:sectionLst): keep a new or moved slide id in the section of the slide before it. */
function sectionsWith(pres: string, idx: XmlIndex): { ext: XmlElementSpan; ids: XmlElementSpan[] } | null {
  const ext = idx.elements.find((e) => e.name === "p:ext" && e.attributes.uri === SECTIONS_URI);
  if (!ext) return null;
  return { ext, ids: idx.elements.filter((e) => /:sldId$/.test(e.name) && e.name !== "p:sldId" && e.start > ext.start && e.end < ext.end) };
}

/** Add `newId` to the section holding `beforeId` (after it), or to the first section's start. */
function sectionAdd(pres: string, newId: string, beforeId: string | null, firstId: string | null): string {
  const idx = indexXml(pres);
  const s = sectionsWith(pres, idx);
  if (!s) return pres;
  const at = beforeId ? s.ids.find((e) => e.attributes.id === beforeId) : null;
  const pre = (e: XmlElementSpan) => e.name.slice(0, e.name.indexOf(":") + 1);
  if (at) return pres.slice(0, at.end) + `<${pre(at)}sldId id="${newId}"/>` + pres.slice(at.end);
  const first = firstId ? s.ids.find((e) => e.attributes.id === firstId) : s.ids[0];
  if (first) return pres.slice(0, first.start) + `<${pre(first)}sldId id="${newId}"/>` + pres.slice(first.start);
  // shortcut: sections with no slide ids at all: the id goes into the first section's list.
  const list = idx.elements.find((e) => /:sldIdLst$/.test(e.name) && e.name !== "p:sldIdLst" && e.start > s.ext.start && e.end < s.ext.end);
  if (!list) return pres;
  const p = list.name.slice(0, list.name.indexOf(":") + 1);
  return list.selfClosing ? pres.slice(0, list.start) + `<${list.name}><${p}sldId id="${newId}"/></${list.name}>` + pres.slice(list.end) : pres.slice(0, list.contentEnd) + `<${p}sldId id="${newId}"/>` + pres.slice(list.contentEnd);
}

function sectionRemove(pres: string, id: string): string {
  const idx = indexXml(pres);
  const s = sectionsWith(pres, idx);
  const el = s?.ids.find((e) => e.attributes.id === id);
  return el ? pres.slice(0, el.start) + pres.slice(el.end) : pres;
}

const hasSections = (pres: string) => pres.includes(SECTIONS_URI);

/** Register a new slide part (and its rels) in presentation.xml, its rels and the content types. */
async function register(w: Work, slidePart: string, after: number, list: SlideEntry[]): Promise<void> {
  let pres = (await w.get(PRES))!;
  const presRels = await w.get(PRES_RELS);
  const base = relBase(readRels(presRels ?? "", PRES));
  const r = addRel(presRels, PRES, base + "slide", relative(PRES, slidePart));
  w.set(PRES_RELS, r.text);
  declare(w.cs, PRES_RELS, "Relationships", `rel:${r.id}`);
  const id = newSldId(pres);
  pres = insertSldId(pres, after, `<p:sldId id="${id}" r:id="${r.id}"/>`);
  const sec = hasSections(pres);
  if (sec) pres = sectionAdd(pres, id, after >= 0 ? list[after]?.id ?? null : null, list[0]?.id ?? null);
  w.set(PRES, pres);
  declare(w.cs, PRES, sec ? "p:presentation" : "p:sldIdLst", `sldId:${r.id}`);
  if (sec) declare(w.cs, PRES, "p:presentation", `ext:${SECTIONS_URI}`);
  w.set(CTYPES, addOverride((await w.get(CTYPES))!, slidePart, CT.slide));
  declare(w.cs, CTYPES, "Types", `override:/${slidePart}`);
}

async function current(w: Work): Promise<SlideEntry[]> {
  return slideList((await w.get(PRES))!, readRels((await w.get(PRES_RELS)) ?? "", PRES));
}

/** The layouts a deck has, with their names (p:cSld@name), in master order. */
export async function layouts(deck: Deck): Promise<{ part: string; name: string }[]> {
  const out: { part: string; name: string }[] = [];
  const presRels = readRels(await deck.readText(PRES_RELS), PRES);
  for (const m of presRels.filter((r) => r.type.endsWith("/slideMaster") && r.part)) {
    const rels = deck.has(relsOf(m.part!)) ? readRels(await deck.readText(relsOf(m.part!)), m.part!) : [];
    for (const l of rels.filter((r) => r.type.endsWith("/slideLayout") && r.part && deck.has(r.part))) {
      const name = /<p:cSld\b[^>]*\bname="([^"]*)"/.exec(await deck.readText(l.part!))?.[1] ?? "";
      out.push({ part: l.part!, name });
    }
  }
  return out;
}

const ROOT_NS = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';

/**
 * A new slide's XML from a layout: one empty shape per placeholder the layout has
 * (title, body, …; not date, footer or slide number, as PowerPoint does), each
 * taking its position from the layout (empty p:spPr).
 */
export function slideFromLayout(layoutXml: string): string {
  const idx = indexXml(layoutXml);
  let id = 1;
  const shapes: string[] = [];
  for (const ph of idx.elements.filter((e) => e.name === "p:ph")) {
    const type = ph.attributes.type ?? "body";
    if (/^(dt|ftr|sldNum)$/.test(type)) continue;
    let sp: XmlElementSpan | undefined = idx.elements[ph.parent];
    while (sp && sp.name !== "p:sp") sp = idx.elements[sp.parent];
    if (!sp || idx.elements[sp.parent]?.name !== "p:spTree") continue;
    const cNvPr = idx.elements.find((e) => e.name === "p:cNvPr" && e.start > sp!.start && e.end < sp!.end);
    const name = cNvPr?.attributes.name ?? "Placeholder";
    const phAttrs = Object.entries(ph.attributes).filter(([k]) => /^(type|idx|orient|sz)$/.test(k)).map(([k, v]) => ` ${k}="${v.replace(/"/g, "&quot;")}"`).join("");
    id++;
    shapes.push(
      `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name.replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/</g, "&lt;")}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph${phAttrs}/></p:nvPr></p:nvSpPr><p:spPr/>` +
        `<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>`,
    );
  }
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<p:sld ${ROOT_NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
    `<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>${shapes.join("")}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`
  );
}

const slideName = (n: number) => `ppt/slides/slide${n}.xml`;
const notesName = (n: number) => `ppt/notesSlides/notesSlide${n}.xml`;

/** Add a slide after `after` from `layoutPart`. */
export async function addSlide(deck: Deck, after: number, layoutPart: string): Promise<ChangeSet> {
  const w = new Work(deck, after + 1);
  const list = await current(w);
  const part = w.free(slideName);
  w.set(part, slideFromLayout(await deck.readText(layoutPart)));
  const base = relBase(readRels((await w.get(PRES_RELS)) ?? "", PRES));
  w.set(relsOf(part), addRel(null, part, base + "slideLayout", relative(part, layoutPart)).text);
  await register(w, part, after, list);
  return w.cs;
}

/** Relationship types a slide may carry for duplicate, delete and copy (others refuse). */
const SLIDE_RELS = /\/(slideLayout|image|notesSlide|hyperlink|slide|media|audio|video)$/;

/** Duplicate slide `i`: the slide XML and its rels as they are, a notes page copied with it. */
export async function duplicateSlide(deck: Deck, i: number): Promise<ChangeSet | string> {
  const w = new Work(deck, i + 1);
  const list = await current(w);
  const src = list[i];
  if (!src) return "No such slide.";
  const rels = await w.rels(src.part);
  const odd = rels.filter((r) => !SLIDE_RELS.test(r.type));
  if (odd.length) return `This slide can't be duplicated yet: it uses ${[...new Set(odd.map((r) => r.type.slice(r.type.lastIndexOf("/") + 1)))].join(", ")}.`;
  const part = w.free(slideName);
  w.set(part, (await w.get(src.part))!);
  w.cs.copies = new Map([[part, src.part]]);
  let relsText = (await w.get(relsOf(src.part)))!;
  const notes = rels.find((r) => r.type.endsWith("/notesSlide") && r.part && w.has(r.part));
  if (notes) {
    const np = w.free(notesName);
    w.set(np, (await w.get(notes.part!))!);
    w.cs.copies!.set(np, notes.part!);
    // The copy's notes point back at the copy, not at the source slide.
    let nRels = (await w.get(relsOf(notes.part!))) ?? "";
    for (const r of readRels(nRels, notes.part!).filter((r) => r.type.endsWith("/slide"))) nRels = nRels.slice(0, r.el.start) + nRels.slice(r.el.start, r.el.end).replace(/Target="[^"]*"/, `Target="${relative(np, part)}"`) + nRels.slice(r.el.end);
    w.set(relsOf(np), nRels);
    relsText = relsText.slice(0, notes.el.start) + relsText.slice(notes.el.start, notes.el.end).replace(/Target="[^"]*"/, `Target="${relative(part, np)}"`) + relsText.slice(notes.el.end);
    w.set(CTYPES, addOverride((await w.get(CTYPES))!, np, CT.notesSlide));
    declare(w.cs, CTYPES, "Types", `override:/${np}`);
  }
  w.set(relsOf(part), relsText);
  await register(w, part, i, list);
  return w.cs;
}

/** Delete slide `i` with its notes page and the media only it used. */
export async function deleteSlide(deck: Deck, i: number): Promise<ChangeSet | string> {
  const list = slideList(await deck.readText(PRES), readRels(await deck.readText(PRES_RELS), PRES));
  const w = new Work(deck, Math.max(0, Math.min(i, list.length - 2)));
  const src = list[i];
  if (!src) return "No such slide.";
  if (list.length === 1) return "A deck keeps at least one slide.";
  const rels = await w.rels(src.part);
  const odd = rels.filter((r) => !SLIDE_RELS.test(r.type) && !r.type.endsWith("/tags"));
  if (odd.length) return `This slide can't be deleted yet: it uses ${[...new Set(odd.map((r) => r.type.slice(r.type.lastIndexOf("/") + 1)))].join(", ")}.`;
  const notes = rels.find((r) => r.type.endsWith("/notesSlide") && r.part && w.has(r.part))?.part ?? null;
  const gone = new Set([src.part, relsOf(src.part), ...(notes ? [notes, relsOf(notes)] : [])]);
  // Another part pointing at the slide (a link from another slide, a custom show) would dangle.
  const others = (await referrers(w, src.part, gone)).filter((p) => p !== PRES);
  if (others.length) return `This slide can't be deleted: ${others[0]} links to it.`;
  let pres = (await w.get(PRES))!;
  const pIdx = indexXml(pres);
  if (pIdx.elements.some((e) => e.name !== "p:sldId" && e.attributes["r:id"] === src.rId)) return "This slide can't be deleted: a custom show lists it.";
  // Media only this slide (or its notes) used goes too, so no part is left unreachable.
  for (const r of [...rels, ...(notes ? await w.rels(notes) : [])]) {
    if (!r.part || gone.has(r.part) || !w.has(r.part) || /\/(slideLayout|notesMaster|slide)$/.test(r.type)) continue;
    if ((await referrers(w, r.part, gone)).length === 0) {
      gone.add(r.part);
      if (w.has(relsOf(r.part))) gone.add(relsOf(r.part));
    }
  }
  for (const n of gone) if (w.has(n)) w.set(n, null);
  pres = pres.slice(0, src.el.start) + pres.slice(src.el.end);
  const sec = hasSections(pres);
  if (sec) pres = sectionRemove(pres, src.id);
  w.set(PRES, pres);
  declare(w.cs, PRES, sec ? "p:presentation" : "p:sldIdLst", `sldId:${src.rId}`);
  if (sec) declare(w.cs, PRES, "p:presentation", `ext:${SECTIONS_URI}`);
  w.set(PRES_RELS, removeRel((await w.get(PRES_RELS))!, src.rId));
  declare(w.cs, PRES_RELS, "Relationships", `rel:${src.rId}`);
  let ct = (await w.get(CTYPES))!;
  for (const n of gone) {
    const next = removeOverride(ct, n);
    if (next !== ct) declare(w.cs, CTYPES, "Types", `override:/${n}`);
    ct = next;
  }
  w.set(CTYPES, ct);
  return w.cs;
}

/** Move slide `from` so that it ends at position `to`. */
export async function moveSlide(deck: Deck, from: number, to: number): Promise<ChangeSet | string> {
  const w = new Work(deck, to);
  const list = await current(w);
  const src = list[from];
  if (!src || to < 0 || to >= list.length) return "No such slide.";
  if (from === to) return "";
  let pres = (await w.get(PRES))!;
  const xml = pres.slice(src.el.start, src.el.end);
  pres = pres.slice(0, src.el.start) + pres.slice(src.el.end);
  const rest = list.filter((_, k) => k !== from);
  pres = insertSldId(pres, to - 1, xml);
  const sec = hasSections(pres);
  if (sec) {
    pres = sectionRemove(pres, src.id);
    pres = sectionAdd(pres, src.id, to > 0 ? rest[to - 1]!.id : null, rest[0]?.id ?? null);
  }
  w.set(PRES, pres);
  declare(w.cs, PRES, sec ? "p:presentation" : "p:sldIdLst", `sldId:${src.rId}`);
  if (sec) declare(w.cs, PRES, "p:presentation", `ext:${SECTIONS_URI}`);
  return w.cs;
}

/** A copied slide, standalone: its XML, the layout's name and the pictures and links it uses. */
export interface SlideClip {
  xml: string;
  layoutName: string;
  layoutPart: string;
  /** Its relationships other than the layout and notes: rId -> what to recreate. */
  rels: { id: string; type: string; target: string; external: boolean; data?: Uint8Array; ext?: string; contentType?: string; part?: string }[];
  /** Notes slide XML (same deck only). */
  notes?: { xml: string; rels: string };
  source: string;
}

export async function copySlide(deck: Deck, i: number, source: string): Promise<SlideClip | string> {
  const list = slideList(await deck.readText(PRES), readRels(await deck.readText(PRES_RELS), PRES));
  const src = list[i];
  if (!src) return "No such slide.";
  const rels = deck.has(relsOf(src.part)) ? readRels(await deck.readText(relsOf(src.part)), src.part) : [];
  const odd = rels.filter((r) => !/\/(slideLayout|image|notesSlide|hyperlink|slide)$/.test(r.type));
  if (odd.length) return `This slide can't be copied yet: it uses ${[...new Set(odd.map((r) => r.type.slice(r.type.lastIndexOf("/") + 1)))].join(", ")}.`;
  const layout = rels.find((r) => r.type.endsWith("/slideLayout"))?.part ?? "";
  const layoutName = layout && deck.has(layout) ? /<p:cSld\b[^>]*\bname="([^"]*)"/.exec(await deck.readText(layout))?.[1] ?? "" : "";
  const ctText = await deck.readText(CTYPES);
  const { contentTypeOf } = await import("./package-xml.js");
  const out: SlideClip["rels"] = [];
  for (const r of rels) {
    if (/\/(slideLayout|notesSlide)$/.test(r.type)) continue;
    if (r.external || !r.part) out.push({ id: r.id, type: r.type, target: r.target, external: r.external });
    else if (deck.has(r.part)) out.push({ id: r.id, type: r.type, target: r.target, external: false, part: r.part, data: await deck.readPart(r.part), ext: r.part.slice(r.part.lastIndexOf(".") + 1), contentType: contentTypeOf(ctText, r.part) ?? "application/octet-stream" });
  }
  return { xml: await deck.readText(src.part), layoutName, layoutPart: layout, rels: out, source };
}

/** Paste a copied slide after `after`. Same deck: same layout and media; another deck: the layout of that name (else `fallbackLayout`), media copied. */
export async function pasteSlide(deck: Deck, after: number, clip: SlideClip, sameDeck: boolean, fallbackLayout: string): Promise<ChangeSet | string> {
  // A link to another slide of the source deck means nothing here.
  if (!sameDeck && clip.rels.some((r) => r.type.endsWith("/slide"))) return "This slide links to other slides of its deck, so it can only be pasted into that deck.";
  const w = new Work(deck, after + 1);
  const list = await current(w);
  const part = w.free(slideName);
  let layout = sameDeck && deck.has(clip.layoutPart) ? clip.layoutPart : "";
  if (!layout) layout = (await layouts(deck)).find((l) => l.name && l.name === clip.layoutName)?.part ?? fallbackLayout;
  const base = relBase(readRels((await w.get(PRES_RELS)) ?? "", PRES));
  let relsText = addRel(null, part, base + "slideLayout", relative(part, layout)).text;
  let xml = clip.xml;
  const map = new Map<string, string>();
  const taken = new Set(readRels(relsText, part).map((r) => r.id));
  for (const r of clip.rels) {
    // Keep the rId when it is free, so the slide XML need not change.
    const id = taken.has(r.id) ? undefined : r.id;
    let target = r.target;
    if (!r.external && r.part) {
      if (sameDeck && deck.has(r.part)) target = relative(part, r.part);
      else {
        const media = await addMedia(w, r.data!, r.ext!, r.contentType!);
        target = relative(part, media);
      }
    }
    const added = addRel(relsText, part, r.type, target, { id, external: r.external });
    relsText = added.text;
    taken.add(added.id);
    if (added.id !== r.id) map.set(r.id, added.id);
  }
  if (map.size) xml = xml.replace(/(\br:(?:embed|link|id|pict)=")([^"]*)"/g, (m, a: string, v: string) => (map.has(v) ? `${a}${map.get(v)}"` : m));
  w.set(part, xml);
  w.set(relsOf(part), relsText);
  await register(w, part, after, list);
  return w.cs;
}

/** Add a media part (ppt/media/imageN.ext) with its content type Default; returns its name. */
export async function addMedia(w: { free(make: (n: number) => string): string; set(n: string, v: PartValue): void; get(n: string): Promise<string | null>; cs: ChangeSet }, data: Uint8Array, ext: string, contentType: string): Promise<string> {
  const { addDefault, contentTypeOf } = await import("./package-xml.js");
  const name = w.free((n) => `ppt/media/image${n}.${ext}`);
  w.set(name, data);
  const ct = (await w.get(CTYPES))!;
  const has = contentTypeOf(ct, name);
  if (!has) {
    const next = addDefault(ct, ext, contentType)!;
    w.set(CTYPES, next);
    declare(w.cs, CTYPES, "Types", `default:${ext}`);
  } else if (has !== contentType) {
    // An extension the package maps to another type: name the part by an Override instead.
    w.set(CTYPES, addOverride(ct, name, contentType));
    declare(w.cs, CTYPES, "Types", `override:/${name}`);
  }
  return name;
}

export { Work, declare };
