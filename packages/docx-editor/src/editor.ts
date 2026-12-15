/**
 * DOCX text editing on pages rendered by @silurus/ooxml (public ./docx export).
 *
 * The model is word/document.xml's text. Every key changes that text at once
 * (para.ts) and the edited paragraphs are shown in an HTML preview laid over
 * their old place on the page. After a short pause the text is written
 * through opc-patch and the whole document is reopened and redrawn (spike
 * HANDOVER: a full reopen is 0.2 s for 1 page, 6.4 s for 100, too slow per key).
 *
 * The caret, selection and hit tests on the rendered pages come from
 * collectPageRuns (layout.ts). All work runs in one queue, so keys typed during
 * a reopen are applied after it, in order.
 */
import { openPackage, indexXml, type OpcPackage, type XmlElementSpan, type XmlIndex } from "@ooxml-editor/opc-patch";
import type { DocxDocument } from "@silurus/ooxml/docx";
import { deleteRange, EditRefused, formatRange, markRPr, rPrOf, insertText, mergeParas, nextBoundary, numPrElement, numPrOf, parsePara, setChild, setPPrChild, splitAt, explicitProp, type RunProp } from "./para.js";
import { addBulletDefinition, findBulletNum, levelsOf, NUMBERING_PART, shiftListIndent } from "./numbering.js";
import { declarationOf } from "./declaration.js";
import { alignStory, assignOrigins, DocText, modelAt, modelParaText, readStory, type DocOps, type ModelBlock, type ParaRef, type Placement } from "./story.js";
import { bodyLocator, hitTest, pageLayout, placeEmpty, type CaretPos, type DeadZone, type EmptyHint, type Line, type Locate, type PageLayout, type RunInfo } from "./layout.js";
import { readRels, resolveInstance, sectionParts, type HfKind } from "./stories.js";
import { deleteTracked, insertTracked, listRevisions, markMark, resolveIn, trackPPr, trackRPr, type Reviser, type RevInfo } from "./track.js";
import { AuxParts, type AuxSnapshot } from "./aux-parts.js";
import { appendChild, commentXml, dropMarkers, freshParaId, insertAt, listComments, NEW_COMMENTS, NEW_COMMENTS_EX, rangeEnd, rangeStart, removeCommentEx, replaceComment, setCommentEx, withText, type CommentInfo, W as W_NS } from "./comments.js";
import { addDefault, addOverride, addRel, contentTypes, CT, REL, relsOf, removeRel, setRelTarget } from "./opc-parts.js";
import { footnoteWithText, footnoteXml, listFootnotes, NEW_FOOTNOTES, nextFootnoteId, refRun, type NoteInfo } from "./notes.js";
import { drawingXml, EMU_PER_PX, fitEmu, picturesIn, resizePicture, setPictureAlt, sniffImage, type PictureAt } from "./images.js";
import { checkUrl, linkAt, relinkTo, unwrapLink, wrapLink } from "./links.js";
import { blankLike, deleteColumn, deleteRow, insertColumn, insertRow, mergeCells, newTable, readTable, setColumnWidth, splitCell, starts, writeTable, type TTable } from "./table.js";
import { findAll, nextMatch, type FindOptions, type Match } from "./find.js";
import { appendPageBreak, paragraphStyles, quickStyles, setCharProp, setParaProp, type CharProp, type CharValues, type ParaProp, type ParaValues, type StyleInfo } from "./format.js";

export const DOC_PART = "word/document.xml";
const DOC_RELS = "word/_rels/document.xml.rels";
const CT_PART = "[Content_Types].xml";
const rootName = (text: string) => /<([\w.:-]+)[\s>/]/.exec(text.replace(/^<\?xml[^>]*\?>/, "").replace(/<!--[\s\S]*?-->/g, ""))?.[1] ?? "";
const relRoot = rootName, ctRoot = rootName;
const isoNow = () => new Date().toISOString().replace(/\.\d+Z$/, "Z");
const initials = (name: string) => name.split(/\s+/).filter(Boolean).map((w) => [...w][0]!.toUpperCase()).join("").slice(0, 9) || "?";

/** What the editor needs from the page that shows the document. */
export interface DocxHost {
  /** The document on screen. */
  readonly doc: DocxDocument;
  /** Positioned element of page i (holds its canvas); the editor adds layers to it. */
  pageElement(i: number): HTMLElement;
  /** CSS width page i is drawn at. */
  pageWidth(i: number): number;
  /** Load bytes, replace `doc`, redraw. Resolves when the pages are drawn. */
  show(bytes: ArrayBuffer): Promise<void>;
  /**
   * Load bytes WITHOUT drawing or replacing `doc`, laid out completely, for
   * empty-paragraph measuring. Should lay out off the main thread (worker mode):
   * it runs in the background while the person types.
   */
  measure(bytes: ArrayBuffer): Promise<DocxDocument>;
  /** Draw tracked changes (deleted text struck through) from the next show() on; optional. */
  setMarkup?(on: boolean): void;
}

export interface Pos {
  i: number;
  o: number;
}

export interface EditorState {
  caret: Pos | null;
  selection: string;
  composing: boolean;
  pending: boolean;
  editedParts: readonly string[];
  /** Part being edited: word/document.xml, or a header/footer part. */
  story: string;
  canUndo: boolean;
  canRedo: boolean;
  notice: string;
  reopenMs: number[];
  /** Time of each background empty-paragraph layout (the redraw does not wait for it). */
  measureMs: number[];
  cacheHits: number[];
  /** Track changes on, and the author written on new revisions. */
  track: { on: boolean; author: string; showChanges: boolean };
  /** Find: number of matches, and which one is selected (-1: none). */
  find: { query: string; count: number; current: number } | null;
}

interface Snapshot {
  /** The story part this text belongs to. */
  part: string;
  text: string;
  paras: ParaRef[];
  ops: DocOps;
  /** word/numbering.xml text, when the file has that part. */
  num: string | null;
  numKeys: string[];
  /** Comments, relationships, content types, media (aux-parts.ts). */
  aux: AuxSnapshot;
  auxV: number;
}
interface HistoryEntry {
  before: Snapshot;
  after: Snapshot;
  selBefore: Pos;
  selAfter: Pos;
  kind: "type" | "other";
  i: number;
  at: number;
}

interface Anchor {
  i: number;
  page: number;
  y: number;
}
interface CachedEmpty {
  pos: { page: number; x: number; y: number; h: number; font: string };
  prev: Anchor | null;
  next: Anchor | null;
}

interface Region {
  /** Rendered paragraphs [r0, r1] are covered by the preview of current paragraphs [p0, p1]. */
  r0: number;
  r1: number;
  p0: number;
  p1: number;
}

interface Rendered {
  text: string;
  layouts: PageLayout[];
  place: Map<string, Placement>;
  /** Our paragraphs whose text does not match the viewer's model: read-only. */
  mismatch: Set<number>;
  bodyIndex: number;
  /** Rendered paragraphs that the viewer numbers (from w:numPr or their style). */
  lists: Map<number, { numId: string; level: number }>;
  /** Drawn deleted text (tracked deletions): a click there puts the caret next to it, locked. */
  dead: (DeadZone & { page: number })[];
}

const MERGE_MS = 1000;
/** Word moves a list by 0.25 inch per Tab on its first item. */
const LIST_STEP_TWIPS = 360;
const ZWSP = "\u200b";
export const PAUSE_MS = 500;

/** One editable story: the body (word/document.xml) or one header/footer part. */
interface StoryState {
  part: string;
  root: "w:body" | "w:hdr" | "w:ftr";
  dt: DocText;
  origText: string;
  origIdx: XmlIndex;
  /** Text last written to the package. */
  pkgText: string;
  /** Original source of each original paragraph, by origin key. */
  origSrc: Map<string, string>;
}


export class DocxEditor {
  private readonly stories = new Map<string, StoryState>();
  private st!: StoryState;
  /** Page whose header/footer is being edited (a header part shows on many pages). */
  private storyPage = 0;
  private rels = new Map<string, string>();
  /** Caret sits on deleted text (tracked deletion): typing there is refused. */
  private caretLock: string | null = null;
  private get dt(): DocText {
    return this.st.dt;
  }
  private set dt(v: DocText) {
    this.st.dt = v;
  }
  private get origText(): string {
    return this.st.origText;
  }
  private get origIdx(): XmlIndex {
    return this.st.origIdx;
  }
  /** word/numbering.xml: original, current, last written; null when the file has none. */
  private num: { orig: string; cur: string; pkg: string; origIdx: XmlIndex; keys: string[] } | null = null;
  /** Style ids whose paragraph properties carry a w:numPr (styles.xml). */
  private listStyles = new Set<string>();
  /** Paragraph styles of word/styles.xml (f3 style picker). */
  private styles: StyleInfo[] = [];
  private r!: Rendered;
  private region: Region | null = null;
  private caret: Pos = { i: 0, o: 0 };
  private anchor: Pos | null = null;
  private goalX: number | null = null;
  /** Where a composition started (story part + position): the commit goes there, wherever the caret moved meanwhile. */
  private composing: { at: Pos; part: string; data: string; replaced?: { before: Snapshot; caret: Pos; anchor: Pos } } | null = null;
  private done: HistoryEntry[] = [];
  private undone: HistoryEntry[] = [];
  private queue: Promise<void> = Promise.resolve();
  private timer: ReturnType<typeof setTimeout> | null = null;
  private notice = "";
  private readonly listeners: ((s: EditorState) => void)[] = [];
  private readonly reopenMs: number[] = [];
  private readonly measureMs: number[] = [];
  /** Empty paragraphs placed from the cache, per redraw. */
  private readonly cacheHits: number[] = [];
  private dragging = false;
  private unwire: () => void = () => {};

  private readonly ime: HTMLTextAreaElement;
  private readonly caretEl: HTMLDivElement;
  private readonly layer: HTMLDivElement[] = [];

  private constructor(
    private readonly host: DocxHost,
    private readonly pkg: OpcPackage,
  ) {
    this.ime = document.createElement("textarea");
    this.ime.className = "docx-ime";
    this.ime.setAttribute("autocomplete", "off");
    this.ime.setAttribute("spellcheck", "false");
    this.ime.setAttribute("aria-label", "Document text input");
    Object.assign(this.ime.style, { position: "absolute", opacity: "0", width: "2px", height: "1em", padding: "0", border: "0", resize: "none", overflow: "hidden", zIndex: "5", whiteSpace: "pre" });
    this.caretEl = document.createElement("div");
    this.caretEl.className = "docx-caret";
    Object.assign(this.caretEl.style, { position: "absolute", width: "2px", background: "#1a56db", zIndex: "4", pointerEvents: "none", display: "none" });
  }

  static async create(host: DocxHost, bytes: Uint8Array): Promise<DocxEditor> {
    const pkg = await openPackage(bytes);
    const ed = new DocxEditor(host, pkg);
    ed.aux = new AuxParts(pkg);
    ed.st = await ed.openStory(DOC_PART, "w:body");
    if (pkg.entries.some((e) => e.name === "word/_rels/document.xml.rels")) ed.rels = readRels(await pkg.indexXml("word/_rels/document.xml.rels"));
    if (pkg.entries.some((e) => e.name === NUMBERING_PART)) {
      const t = await pkg.readText(NUMBERING_PART);
      ed.num = { orig: t, cur: t, pkg: t, origIdx: indexXml(t), keys: [] };
    }
    if (pkg.entries.some((e) => e.name === "word/styles.xml")) {
      const sidx = await pkg.indexXml("word/styles.xml");
      ed.styles = paragraphStyles(sidx);
      for (const st of sidx.elements) if (st.name === "w:style" && st.attributes["w:type"] === "character" && st.attributes["w:styleId"]) ed.charStyles.add(st.attributes["w:styleId"]);
      for (const st of sidx.elements.filter((e) => e.name === "w:style")) {
        const pPr = sidx.children(st).find((k) => k.name === "w:pPr");
        if (pPr && sidx.children(pPr).some((k) => k.name === "w:numPr")) ed.listStyles.add(st.attributes["w:styleId"] ?? "");
      }
    }
    await ed.rebuild();
    ed.wire();
    ed.caret = ed.firstPos();
    ed.draw();
    ed.measureLater();
    return ed;
  }

  private async openStory(part: string, root: StoryState["root"]): Promise<StoryState> {
    let st = this.stories.get(part);
    if (st) return st;
    const text = await this.pkg.readText(part);
    const idx = indexXml(text);
    const paras = readStory(idx, root).paras;
    const origSrc = assignOrigins(idx, paras);
    st = { part, root, dt: new DocText(text, paras), origText: text, origIdx: idx, pkgText: text, origSrc };
    this.stories.set(part, st);
    return st;
  }

  subscribe(cb: (s: EditorState) => void): void {
    this.listeners.push(cb);
    this.emit();
  }

  get state(): EditorState {
    return {
      caret: { ...this.caret },
      selection: this.selectionText(),
      composing: !!this.composing,
      pending: !!this.region || this.dt.text !== this.r.text || this.numDirty(),
      editedParts: [...this.pkg.entries.map((e) => e.name).filter((n) => (this.stories.get(n) && this.stories.get(n)!.dt.text !== this.stories.get(n)!.origText) || (n === NUMBERING_PART && this.num && this.num.cur !== this.num.orig)), ...this.aux.changed()],
      story: this.st.part,
      canUndo: this.done.length > 0,
      canRedo: this.undone.length > 0,
      notice: this.notice,
      reopenMs: [...this.reopenMs],
      measureMs: [...this.measureMs],
      cacheHits: [...this.cacheHits],
      track: { on: this.trackOn, author: this.author, showChanges: this.markupOn },
      find: this.findQ ? { query: this.findQ.query, count: this.matches.length, current: this.currentMatch() } : null,
    };
  }

  private emit(): void {
    if (!this.listeners.length) return;
    const s = this.state;
    for (const cb of this.listeners) cb(s);
  }

  /** Current word/document.xml text (what Save writes). */
  async partText(): Promise<string> {
    await this.idle();
    return this.dt.text;
  }

  /** Text of our paragraph i (test hook). */
  paraText(i: number): string {
    return this.dt.para(i).text;
  }
  get paraCount(): number {
    return this.dt.paras.length;
  }

  /** Wait until every queued key and the pending reopen are done. */
  async idle(): Promise<void> {
    for (;;) {
      const q = this.queue;
      await q;
      if (this.timer) {
        clearTimeout(this.timer);
        this.timer = null;
        this.run(() => this.flush());
        continue;
      }
      if (q !== this.queue) continue;
      const m = this.measuring;
      if (m) {
        await m;
        if (m === this.measuring) this.measuring = null;
        continue;
      }
      return;
    }
  }

  private renderedNum: string | null = null;
  /** aux-parts version last drawn (a footnote's text is drawn on the page). */
  private renderedAux = 0;
  private numDirty(): boolean {
    return !!this.num && this.num.cur !== this.renderedNum;
  }

  /** `part#element` for ooxml-roundtrip --edit: the paragraph that holds every change, else its container. */
  declaredEdits(): string[] {
    return this.declaredPartEdits();
  }

  /** The part declarations without the op log. */
  declaredPartEdits(): string[] {
    const out = this.pkg.entries.flatMap((e) => (this.stories.has(e.name) ? this.declaredFor(this.stories.get(e.name)!) : []));
    // numbering.xml: the definitions the list actions added or changed.
    if (this.num && this.num.cur !== this.num.orig) out.push(`${NUMBERING_PART}#w:numbering${this.num.keys.length ? `{${this.num.keys.join(",")}}` : ""}`);
    out.push(...this.aux.declared());
    return out;
  }

  /**
   * The story's root element with the L11 keys of what the edits did (from the
   * operation record, not from comparing texts): `p:<n>` / `host:<n>` for each
   * original paragraph an edit changed or removed (left out when it is back to
   * its original bytes), `p:+<k>` for paragraphs the edits created,
   * `rpr:<key>` / `ppr:<key>` (`rpr:+<k>` / `ppr:+<k>` for new paragraphs) for
   * paragraphs whose run / paragraph properties a formatting or list action
   * changed, and `tbl:<t>/tr:+<k>` for k rows added to table t (document order).
   */
  private declaredFor(st: StoryState): string[] {
    return declarationOf(st);
  }

  /** Parts the save adds (ooxml-roundtrip --add): new media, a new comments part. */
  addedParts(): string[] {
    return this.aux.added();
  }
  /** Comments, relationships, content types and media the f3 features change or add. */
  private aux!: AuxParts;
  /** Character style ids of word/styles.xml. */
  private charStyles = new Set<string>();

  /** The package as saved now: opc-patch's bytes plus the parts this session adds. */
  private async bytesNow(): Promise<Uint8Array> {
    return this.aux.withAdded(await this.pkg.save());
  }

  async save(): Promise<Uint8Array> {
    await this.idle();
    await this.writePkg();
    return this.bytesNow();
  }

  // ---------- queue, reopen ----------

  private run(job: () => Promise<void> | void): Promise<void> {
    const next = this.queue.then(job).catch((e: unknown) => {
      this.notice = e instanceof EditRefused ? e.message : `error: ${(e as Error).message}`;
      if (!(e instanceof EditRefused)) console.error(e);
    });
    this.queue = next.finally(() => this.emit());
    return this.queue;
  }

  private schedule(): void {
    if (this.timer) clearTimeout(this.timer);
    this.timer = setTimeout(() => {
      this.timer = null;
      if (this.composing) return this.schedule();
      void this.run(() => this.flush());
    }, PAUSE_MS);
  }

  private async writePkg(): Promise<void> {
    await this.aux.write();
    if (this.num && this.num.pkg !== this.num.cur) {
      await setPartText(this.pkg, NUMBERING_PART, this.num.pkg, this.num.cur);
      this.num.pkg = this.num.cur;
    }
    for (const st of this.stories.values()) {
      await setPartText(this.pkg, st.part, st.pkgText, st.dt.text);
      st.pkgText = st.dt.text;
    }
  }

  /** Write, reopen, redraw, rebuild the caret map. Runs inside the queue. */
  private async flush(): Promise<void> {
    if (this.timer) {
      clearTimeout(this.timer);
      this.timer = null;
    }
    if (this.dt.text === this.r.text && !this.region && !this.numDirty() && this.aux.version === this.renderedAux) return;
    const t0 = performance.now();
    await this.writePkg();
    const bytes = await this.bytesNow();
    await this.host.show(bytes.slice().buffer);
    if (this.st.root === "w:body") this.remapEmptyCache(this.region);
    this.region = null;
    await this.rebuild();
    // shortcut: matches are searched again after each redraw only while Find is open (every paragraph read once).
    if (this.findQ) this.matches = findAll(this.texts(), this.findQ.query, this.findQ.opt);
    this.reopenMs.push(Math.round(performance.now() - t0));
    this.draw();
    this.measureLater();
  }

  /** Line our paragraphs up with the rendered model and collect caret stops (body: every page; header/footer: storyPage). */
  private async rebuild(): Promise<void> {
    const root = this.st.root;
    const idx = indexXml(this.dt.text);
    const story = readStory(idx, root);
    this.dt.reindex(story.paras);
    const doc = this.host.doc;
    const model = doc.document.body as unknown as ModelBlock[];
    let place = new Map<string, Placement>();
    let locate: Locate;
    /** Model paragraph for a place key. */
    let modelFor: (key: string) => ModelBlock | undefined;
    const pathOf = (key: string) => (key.includes("|") ? key.slice(key.indexOf("|") + 1) : key);
    if (root === "w:body") {
      place = alignStory(story.blocks, model, this.dt);
      locate = bodyLocator(model, place);
      modelFor = (k) => modelAt(model, k.split(".").map(Number));
    } else {
      // A header part can be shown by several instances (sections, kinds); line each one up.
      const kind: HfKind = root === "w:hdr" ? "header" : "footer";
      const sections = sectionParts(this.stories.get(DOC_PART)!.dt.text, this.rels);
      const inst = new Map<string, ModelBlock[]>();
      const runs0 = (await doc.collectPageRuns(this.storyPage, { width: this.host.pageWidth(this.storyPage) })) as unknown as RunInfo[];
      for (const name of [...new Set(runs0.filter((r) => r.source?.story === kind).map((r) => r.source!.storyInstance))]) {
        const hi = resolveInstance(name, kind, doc.document as never, sections);
        if (!hi || hi.part !== this.st.part) continue;
        inst.set(name, hi.body);
        for (const [k, v] of alignStory(story.blocks, hi.body, this.dt)) place.set(`${name}|${k}`, v);
      }
      locate = (r) => {
        if (r.source?.story !== kind || !inst.has(r.source.storyInstance)) return null;
        const key = `${r.source.storyInstance}|${r.source.path.join(".")}`;
        const pl = place.get(key);
        return pl ? { key, pl, mp: modelAt(inst.get(r.source.storyInstance)!, r.source.path) } : null;
      };
      modelFor = (k) => {
        const name = k.slice(0, k.indexOf("|"));
        const body = inst.get(name);
        return body ? modelAt(body, pathOf(k).split(".").map(Number)) : undefined;
      };
      // Only the first instance is used for the text check.
      const first = [...inst.keys()][0];
      place = new Map([...place].filter(([k]) => k.startsWith(`${first}|`)).concat([...place].filter(([k]) => !k.startsWith(`${first}|`))));
    }
    const texts = new Map<number, string>();
    const keys = [...place.keys()].filter((k, _, all) => !k.includes("|") || k.startsWith(all[0]!.slice(0, all[0]!.indexOf("|") + 1))).sort((a, b) => cmpPath(pathOf(a), pathOf(b)));
    for (const k of keys) {
      const pl = place.get(k)!;
      const mp = modelFor(k);
      texts.set(pl.i, (texts.get(pl.i) ?? "") + (mp ? modelParaText(mp) : ""));
    }
    const mismatch = new Set<number>();
    for (let i = 0; i < this.dt.paras.length; i++) if (!texts.has(i) || !sameText(this.dt.para(i).text, texts.get(i)!)) mismatch.add(i);
    // A vertically merged continuation cell (<w:vMerge/> without "restart") is not drawn: typing there would be invisible.
    for (let i = 0; i < this.dt.paras.length; i++) {
      const tc = idx.elements[this.dt.paras[i]!.container];
      if (tc?.name !== "w:tc") continue;
      const tcPr = idx.children(tc).find((k) => k.name === "w:tcPr");
      const vm = tcPr && idx.children(tcPr).find((k) => k.name === "w:vMerge");
      if (vm && vm.attributes["w:val"] !== "restart") mismatch.add(i);
    }
    // A paragraph with no visible text whose mark is hidden (w:pPr/w:rPr/w:vanish) is not drawn either.
    for (let i = 0; i < this.dt.paras.length; i++) {
      const para = this.dt.para(i);
      if (para.text || !para.pPr) continue;
      const rPr = para.idx.children(para.pPr).find((k) => k.name === "w:rPr");
      if (rPr && para.idx.children(rPr).some((k) => k.name === "w:vanish" && !/^(0|false|off)$/.test(k.attributes["w:val"] ?? ""))) mismatch.add(i);
    }
    const layouts: PageLayout[] = [];
    const dead: DeadZone[] = [];
    for (let pg = 0; pg < doc.pageCount; pg++) {
      if (root !== "w:body" && pg !== this.storyPage) {
        layouts.push({ page: pg, lines: [], positions: [] });
        continue;
      }
      const runs = (await doc.collectPageRuns(pg, { width: this.host.pageWidth(pg) })) as unknown as RunInfo[];
      const d: DeadZone[] = [];
      layouts.push(pageLayout(pg, runs, locate, this.dt, d));
      for (const z of d) dead.push({ ...z, page: pg } as DeadZone & { page: number });
    }
    const body = idx.elements.find((e) => e.name === root)!;
    const empties: EmptyHint[] = [];
    for (let i = 0; i < this.dt.paras.length; i++) {
      if (this.dt.para(i).text || mismatch.has(i)) continue;
      const key = keys.find((k) => place.get(k)!.i === i);
      type Spacing = { indentLeft?: number; indentFirst?: number; alignment?: string; spaceBefore?: number; spaceAfter?: number };
      const mp = key ? (modelFor(key) as unknown as Spacing) : undefined;
      const prevKey = keys.filter((k) => place.get(k)!.i < i).pop();
      const prev = prevKey ? (modelFor(prevKey) as unknown as Spacing) : undefined;
      const pt = this.host.pageWidth(0) / doc.pageSize(0).widthPt;
      empties.push({
        i,
        dx: ((mp?.indentLeft ?? 0) + (mp?.indentFirst ?? 0) - (prev?.indentLeft ?? 0) - (prev?.indentFirst ?? 0)) * pt,
        align: mp?.alignment ?? "left",
        above: Math.max(prev?.spaceAfter ?? 0, mp?.spaceBefore ?? 0) * pt,
        parent: this.dt.paras[i]!.container,
      });
    }
    const unplaced = empties.filter((e) => !layouts.some((l) => l.lines.some((L) => L.i === e.i)));
    const cached = root === "w:body" ? this.placeFromCache(unplaced.map((e) => e.i), layouts) : new Set<number>();
    const sec = doc.document.section;
    placeEmpty(layouts, unplaced.filter((e) => !cached.has(e.i)), (pg) => {
      const s = this.host.pageWidth(pg) / doc.pageSize(pg).widthPt;
      const size = doc.pageSize(pg);
      return { left: sec.marginLeft * s, right: (size.widthPt - sec.marginRight) * s, top: sec.marginTop * s, bottom: (size.heightPt - sec.marginBottom) * s };
    }, (i) => this.dt.paras[i]!.container);
    if (root !== "w:body") this.placeHfEmpty(layouts, unplaced.map((e) => e.i));
    const lists = new Map<number, { numId: string; level: number }>();
    for (const k of keys) {
      const n = (modelFor(k) as unknown as { numbering?: { numId: number; level: number } | null } | undefined)?.numbering;
      if (n) lists.set(place.get(k)!.i, { numId: String(n.numId), level: n.level });
    }
    this.renderedNum = this.num?.cur ?? null;
    this.renderedAux = this.aux.version;
    this.r = { text: this.dt.text, layouts, place, mismatch, bodyIndex: body.index, lists, dead: dead as (DeadZone & { page: number })[] };
    this.gen++;
  }

  /**
   * An empty header/footer paragraph with no text line on the page to place it
   * by: the left margin, at the header (footer) distance from the page edge.
   * shortcut: estimated; the hidden measuring layout is body-only.
   */
  private placeHfEmpty(layouts: PageLayout[], ids: number[]): void {
    const pg = this.storyPage;
    const lay = layouts[pg];
    if (!lay) return;
    const doc = this.host.doc;
    const s = this.host.pageWidth(pg) / doc.pageSize(pg).widthPt;
    const sec = doc.document.section;
    let k = 0;
    for (const i of ids) {
      if (lay.lines.some((L) => L.i === i)) continue;
      const h = 16;
      const y = this.st.root === "w:hdr" ? sec.headerDistance * s + k * h : (doc.pageSize(pg).heightPt - sec.footerDistance) * s - h - k * h;
      const x = sec.marginLeft * s;
      const L: Line = { page: pg, i, y, h, stops: [], left: x, right: x };
      lay.lines.push(L);
      lay.positions.push({ page: pg, i, o: 0, x, y, h, line: L, end: true, font: "16px serif", estimated: true });
      k++;
    }
    lay.positions.sort((a, b) => a.i - b.i || a.o - b.o || Number(a.end) - Number(b.end));
  }

  // ---------- empty paragraphs: exact caret, measured in the background, cached ----------

  private gen = 0;
  private measuring: Promise<void> | null = null;
  /** Rendered paragraph index -> its measured caret and the lines around it at that time. */
  private emptyCache = new Map<number, CachedEmpty>();

  /** After a redraw that replaced rendered paragraphs [r0, r1] by [p0, p1]: move the cache keys, drop what was inside. */
  private remapEmptyCache(g: Region | null): void {
    if (!g) return;
    if (g.r1 < g.r0 && g.p1 < g.p0) {
      this.emptyCache.clear(); // undo/redo: the whole text was replaced
      return;
    }
    const map = (k: number): number | null => (k < g.r0 ? k : k > g.r1 ? k + (g.p1 - g.p0) - (g.r1 - g.r0) : null);
    const next = new Map<number, CachedEmpty>();
    for (const [k, c] of this.emptyCache) {
      const nk = map(k);
      const prev = c.prev ? map(c.prev.i) : null, after = c.next ? map(c.next.i) : null;
      if (nk == null || (c.prev && prev == null) || (c.next && after == null)) continue;
      next.set(nk, { ...c, prev: c.prev && { ...c.prev, i: prev! }, next: c.next && { ...c.next, i: after! } });
    }
    this.emptyCache = next;
  }

  /** The text lines just before and after paragraph i (not other empty paragraphs). */
  private anchors(i: number, layouts: PageLayout[]): { prev: Anchor | null; next: Anchor | null } {
    let prev: Anchor | null = null, next: Anchor | null = null;
    for (const lay of layouts)
      for (const L of lay.lines) {
        if (!L.stops.length) continue;
        if (L.i < i && (!prev || L.i > prev.i || (L.i === prev.i && (L.page > prev.page || (L.page === prev.page && L.y > prev.y))))) prev = { i: L.i, page: L.page, y: L.y };
        if (L.i > i && (!next || L.i < next.i || (L.i === next.i && (L.page < next.page || (L.page === next.page && L.y < next.y))))) next = { i: L.i, page: L.page, y: L.y };
      }
    return { prev, next };
  }

  /**
   * Reuse a cached caret when the text lines around the empty paragraph are on
   * the same pages and moved by the same amount (nothing between them changed);
   * shift it by that amount. Everything else waits for a measurement.
   */
  private placeFromCache(ids: number[], layouts: PageLayout[]): Set<number> {
    const done = new Set<number>();
    for (const i of ids) {
      const c = this.emptyCache.get(i);
      if (!c) continue;
      const now = this.anchors(i, layouts);
      const d = (a: Anchor | null, b: Anchor | null) => (a && b && a.i === b.i && a.page === b.page ? b.y - a.y : a || b ? NaN : 0);
      const dp = d(c.prev, now.prev), dn = d(c.next, now.next);
      const dy = c.prev ? dp : dn;
      if (!Number.isFinite(dp) || !Number.isFinite(dn) || Math.abs(dp - dn) > 0.5) {
        this.emptyCache.delete(i);
        continue;
      }
      const lay = layouts[c.pos.page];
      if (!lay) continue;
      const y = c.pos.y + dy;
      const L: Line = { page: c.pos.page, i, y, h: c.pos.h, stops: [], left: c.pos.x, right: c.pos.x };
      lay.lines.push(L);
      lay.positions.push({ page: c.pos.page, i, o: 0, x: c.pos.x, y, h: c.pos.h, line: L, end: true, font: c.pos.font, measured: true });
      lay.positions.sort((a, b) => a.i - b.i || a.o - b.o || Number(a.end) - Number(b.end));
      this.emptyCache.set(i, { pos: { ...c.pos, y }, ...now });
      done.add(i);
    }
    this.cacheHits.push(done.size);
    return done;
  }

  /** Start measuring the empty paragraphs that only have an estimate; the redraw does not wait for it. */
  private measureLater(): void {
    const ids = [...new Set(this.r.layouts.flatMap((l) => l.positions.filter((p) => p.estimated).map((p) => p.i)))];
    if (!ids.length || this.st.root !== "w:body") return;
    const gen = this.gen;
    const job = this.measureEmpty(ids, gen).catch((e: unknown) => console.error(e));
    this.measuring = job;
  }

  /**
   * Exact caret for empty paragraphs: lay out a hidden copy in which each of
   * them holds one U+200B ZERO WIDTH SPACE in a run with the paragraph mark's
   * properties (the same run typing would create), and read where the viewer
   * puts it: that is where typed text will appear. Runs in the background
   * (host.measure lays out off the main thread) after a redraw, only for empty
   * paragraphs the cache could not place; until it lands they show the estimate.
   * shortcut: a second full layout in a worker; drop it when the viewer reports empty paragraphs (spike API ask 2).
   */
  private async measureEmpty(ids: number[], gen: number): Promise<void> {
    const t0 = performance.now();
    const text = this.r.text;
    const pageCount = this.host.doc.pageCount;
    const want = new Set(ids);
    const probe = DocText.read(text).doc;
    for (const i of [...ids].sort((a, b) => b - a)) {
      try {
        probe.replace(i, i, [insertText(probe.para(i), 0, ZWSP)]);
      } catch {
        want.delete(i);
      }
    }
    const tmp = await openPackage(await this.pkg.save());
    await setPartText(tmp, DOC_PART, await tmp.readText(DOC_PART), probe.text);
    const pdoc = await this.host.measure((await this.aux.withAdded(await tmp.save())).slice().buffer);
    const found: { i: number; page: number; x: number; y: number; h: number; font: string }[] = [];
    try {
      if (pdoc.pageCount !== pageCount) return;
      // Same block structure as the drawn text (only characters were added), so its model paths map the same way.
      const place = this.r.place;
      for (let pg = 0; pg < pdoc.pageCount; pg++) {
        if (gen !== this.gen) return; // edited meanwhile: the next redraw measures again
        const runs = (await pdoc.collectPageRuns(pg, { width: this.host.pageWidth(pg) })) as unknown as RunInfo[];
        for (const r of runs) {
          const k = r.text.indexOf(ZWSP);
          if (k < 0 || r.source?.story !== "body") continue;
          const pl = place.get(r.source.path.join("."));
          if (!pl || !want.has(pl.i) || found.some((f) => f.i === pl.i)) continue;
          const cb = r.clusterBoxes?.find((c) => c.start <= k && k < c.end);
          found.push({ i: pl.i, page: pg, x: r.x + (cb ? cb.x : 0), y: r.y, h: r.h, font: r.font });
        }
      }
    } finally {
      pdoc.destroy();
      this.measureMs.push(Math.round(performance.now() - t0));
    }
    // Apply in the queue, so no edit runs between the check and the change.
    await this.run(() => {
      if (gen !== this.gen || this.r.text !== text) return;
      for (const f of found) {
        const lay = this.r.layouts[f.page];
        if (!lay) continue;
        for (const l of this.r.layouts) {
          l.positions = l.positions.filter((p) => !(p.i === f.i && p.estimated));
          l.lines = l.lines.filter((L) => !(L.i === f.i && !L.stops.length && !l.positions.some((p) => p.line === L)));
        }
        const L: Line = { page: f.page, i: f.i, y: f.y, h: f.h, stops: [], left: f.x, right: f.x };
        lay.lines.push(L);
        lay.positions.push({ page: f.page, i: f.i, o: 0, x: f.x, y: f.y, h: f.h, line: L, end: true, font: f.font, measured: true });
        lay.positions.sort((a, b) => a.i - b.i || a.o - b.o || Number(a.end) - Number(b.end));
        this.emptyCache.set(f.i, { pos: { page: f.page, x: f.x, y: f.y, h: f.h, font: f.font }, ...this.anchors(f.i, this.r.layouts) });
      }
      this.draw();
    });
  }

  // ---------- index mapping between current and rendered paragraphs ----------

  private toRendered(i: number): number | null {
    const g = this.region;
    if (!g) return i;
    if (i < g.p0) return i;
    if (i > g.p1) return i - (g.p1 - g.p0) + (g.r1 - g.r0);
    return null;
  }
  private toCurrent(r: number): number | null {
    const g = this.region;
    if (!g) return r;
    if (r < g.r0) return r;
    if (r > g.r1) return r + (g.p1 - g.p0) - (g.r1 - g.r0);
    return null;
  }

  // ---------- geometry ----------

  private positionsOf(ri: number): CaretPos[] {
    return this.r.layouts.flatMap((l) => l.positions.filter((p) => p.i === ri));
  }

  /** Where the caret for `pos` is drawn: page, x, y, h. */
  private geometry(pos: Pos): { page: number; x: number; y: number; h: number; font: string } | null {
    const g = this.region;
    if (g && pos.i >= g.p0 && pos.i <= g.p1) return this.previewGeometry(pos);
    const ri = this.toRendered(pos.i);
    if (ri == null) return null;
    const ps = this.positionsOf(ri);
    if (!ps.length) return null;
    const hit = ps.find((p) => p.o === pos.o && !p.end) ?? ps.find((p) => p.o === pos.o) ?? [...ps].reverse().find((p) => p.o <= pos.o) ?? ps[0]!;
    return { page: hit.page, x: hit.x, y: hit.y, h: hit.h, font: hit.font };
  }

  private lineOf(pos: Pos): Line | null {
    const ri = this.toRendered(pos.i);
    if (ri == null) return null;
    const ps = this.positionsOf(ri);
    const hit = ps.find((p) => p.o === pos.o && !p.end) ?? ps.find((p) => p.o === pos.o) ?? [...ps].reverse().find((p) => p.o <= pos.o);
    return hit?.line ?? null;
  }

  private firstPos(): Pos {
    for (const l of this.r.layouts) for (const p of l.positions) if (!this.r.mismatch.has(p.i)) return { i: p.i, o: p.o };
    return { i: 0, o: 0 };
  }

  // ---------- drawing ----------

  private layerOf(page: number): HTMLDivElement {
    let l = this.layer[page];
    const pageEl = this.host.pageElement(page);
    if (!l || l.parentElement !== pageEl) {
      l = document.createElement("div");
      l.className = "docx-layer";
      Object.assign(l.style, { position: "absolute", inset: "0", pointerEvents: "none", zIndex: "3" });
      pageEl.appendChild(l);
      this.layer[page] = l;
    }
    return l;
  }

  private clearLayers(): void {
    for (const l of this.layer) if (l) l.replaceChildren();
  }

  private draw(): void {
    this.clearLayers();
    this.drawStoryFrame();
    this.drawPreview();
    this.drawSelection();
    const g = this.geometry(this.caret);
    if (!g) {
      this.caretEl.style.display = "none";
      return;
    }
    const pageEl = this.host.pageElement(g.page);
    if (this.caretEl.parentElement !== pageEl) pageEl.appendChild(this.caretEl);
    if (this.ime.parentElement !== pageEl) {
      const focused = document.activeElement === this.ime;
      pageEl.appendChild(this.ime);
      if (focused) this.ime.focus({ preventScroll: true });
    }
    Object.assign(this.caretEl.style, { display: this.anchor && cmp(this.anchor, this.caret) !== 0 ? "none" : "block", left: `${g.x - 1}px`, top: `${g.y}px`, height: `${g.h}px` });
    Object.assign(this.ime.style, { left: `${g.x}px`, top: `${g.y}px`, height: `${g.h}px`, font: g.font });
    this.caretEl.dataset.page = String(g.page);
    this.caretEl.dataset.i = String(this.caret.i);
    this.caretEl.dataset.o = String(this.caret.o);
  }

  /** While a header/footer is edited: a dashed frame around its band on that page, and its name. */
  private drawStoryFrame(): void {
    if (this.st.root === "w:body") return;
    const pg = this.storyPage;
    const doc = this.host.doc;
    const s = this.host.pageWidth(pg) / doc.pageSize(pg).widthPt;
    const sec = doc.document.section;
    const h = doc.pageSize(pg).heightPt * s;
    const top = this.st.root === "w:hdr" ? 4 : (doc.pageSize(pg).heightPt - sec.marginBottom) * s;
    const bottom = this.st.root === "w:hdr" ? sec.marginTop * s : h - 4;
    const f = document.createElement("div");
    f.className = "docx-story-frame";
    Object.assign(f.style, { position: "absolute", left: `${sec.marginLeft * s - 8}px`, width: `${(doc.pageSize(pg).widthPt - sec.marginLeft - sec.marginRight) * s + 16}px`, top: `${top}px`, height: `${bottom - top}px`, border: "1px dashed #1a56db", borderRadius: "3px" });
    const tag = document.createElement("span");
    tag.textContent = `${this.st.root === "w:hdr" ? "Header" : "Footer"} · ${this.st.part.replace(/^word\//, "")}`;
    Object.assign(tag.style, { position: "absolute", left: "4px", [this.st.root === "w:hdr" ? "bottom" : "top"]: "-18px", font: "11px system-ui, sans-serif", color: "#fff", background: "#1a56db", padding: "1px 6px", borderRadius: "3px" });
    f.appendChild(tag);
    this.layerOf(pg).appendChild(f);
  }

  private drawSelection(): void {
    this.drawMatches();
    if (!this.anchor || cmp(this.anchor, this.caret) === 0) return;
    const [a, b] = order(this.anchor, this.caret);
    this.drawRange(a, b, "docx-sel", "rgba(26,86,219,.28)");
  }

  /** Boxes over the text [a, b) of current paragraphs, on the rendered lines. */
  private drawRange(a: Pos, b: Pos, cls: string, background: string): void {
    for (const lay of this.r.layouts) {
      for (const L of lay.lines) {
        const i = this.toCurrent(L.i);
        if (i == null || i < a.i || i > b.i) continue;
        const first = L.stops[0], last = L.stops[L.stops.length - 1];
        const lo = first ? first.off : 0, hi = last ? last.off + last.len : 0;
        const from = i === a.i ? Math.max(lo, a.o) : lo;
        const to = i === b.i ? Math.min(hi, b.o) : hi;
        if (from > to || (from === to && (i === b.i || L.stops.length))) continue;
        const xAt = (o: number) => L.stops.find((s) => s.off === o)?.x ?? (last && o >= hi ? last.x + last.w : L.left);
        const x0 = xAt(from), x1 = from === to ? x0 + 6 : xAt(to);
        const d = document.createElement("div");
        d.className = cls;
        Object.assign(d.style, { position: "absolute", left: `${Math.min(x0, x1)}px`, top: `${L.y}px`, width: `${Math.abs(x1 - x0)}px`, height: `${L.h}px`, background });
        this.layerOf(lay.page).appendChild(d);
      }
    }
  }

  private preview: { page: number; box: HTMLDivElement; paras: HTMLDivElement[] } | null = null;

  /** Cover the region's rendered lines and show its current text in HTML. */
  private drawPreview(): void {
    this.preview = null;
    const g = this.region;
    if (!g) return;
    const lines = this.r.layouts.flatMap((l) => l.lines.filter((L) => L.i >= g.r0 && L.i <= g.r1));
    const firstLine = lines[0] ?? this.r.layouts.flatMap((l) => l.lines).find((L) => L.i > g.r1) ?? this.r.layouts[0]?.lines[0];
    const page = firstLine?.page ?? 0;
    const doc = this.host.doc;
    const s = this.host.pageWidth(page) / doc.pageSize(page).widthPt;
    const sec = doc.document.section;
    const contentLeft = sec.marginLeft * s, contentRight = (doc.pageSize(page).widthPt - sec.marginRight) * s;
    const inBody = this.dt.paras[g.p0]?.container === this.r.bodyIndex;
    const onPage = lines.filter((L) => L.page === page);
    const left = Math.min(...onPage.map((L) => L.left), firstLine?.left ?? contentLeft);
    const right = inBody ? contentRight : Math.max(...onPage.map((L) => L.right), left + 40);
    for (const L of lines) {
      const c = document.createElement("div");
      c.className = "docx-cover";
      const l = inBody ? contentLeft : L.left;
      const r = inBody ? contentRight : L.right;
      Object.assign(c.style, { position: "absolute", left: `${l - 2}px`, top: `${L.y - 1}px`, width: `${r - l + 4}px`, height: `${L.h + 2}px`, background: "#fff" });
      this.layerOf(L.page).appendChild(c);
    }
    const ref = onPage[0] ?? firstLine;
    const pitch = onPage.length > 1 && onPage[1]!.i === onPage[0]!.i ? onPage[1]!.y - onPage[0]!.y : (ref?.h ?? 16) * 1.15;
    // An empty paragraph's line has no stops; its estimated position carries the neighbour's font.
    const font = ref?.stops[0]?.font ?? this.positionsOf(g.r0)[0]?.font ?? lines.flatMap((L) => L.stops)[0]?.font ?? "16px serif";
    const box = document.createElement("div");
    box.className = "docx-preview";
    Object.assign(box.style, { position: "absolute", left: `${left}px`, top: `${ref?.y ?? contentLeft}px`, width: `${Math.max(20, right - left)}px`, background: "#fff", font, lineHeight: `${pitch}px`, whiteSpace: "pre-wrap", overflowWrap: "anywhere", tabSize: "4", color: "#111", outline: "1px dashed rgba(26,86,219,.35)" });
    const paras: HTMLDivElement[] = [];
    for (let i = g.p0; i <= g.p1; i++) {
      const d = document.createElement("div");
      const text = this.dt.para(i).text;
      if (this.composing && this.composing.at.i === i) {
        const o = this.composing.at.o;
        d.append(document.createTextNode(text.slice(0, o)));
        const u = document.createElement("span");
        u.className = "docx-preedit";
        u.style.textDecoration = "underline";
        u.textContent = this.composing.data;
        d.append(u, document.createTextNode(text.slice(o)));
      } else d.append(document.createTextNode(text || "\u200b"));
      box.appendChild(d);
      paras.push(d);
    }
    this.layerOf(page).appendChild(box);
    this.preview = { page, box, paras };
  }

  private previewGeometry(pos: Pos): { page: number; x: number; y: number; h: number; font: string } | null {
    const pv = this.preview;
    const g = this.region;
    if (!pv || !g) return null;
    const d = pv.paras[pos.i - g.p0];
    if (!d) return null;
    const range = document.createRange();
    const node = d.firstChild as Text | null;
    if (!node) return null;
    let o = pos.o;
    let target: Node = node;
    if (this.composing && this.composing.at.i === pos.i) {
      const pre = d.childNodes[1]!.firstChild ?? d.childNodes[1]!;
      target = pre;
      o = (pre.textContent ?? "").length;
    } else if (!this.dt.para(pos.i).text) o = 0;
    range.setStart(target, Math.min(o, (target.textContent ?? "").length));
    range.collapse(true);
    const rects = range.getClientRects();
    const r = rects[rects.length - 1] ?? d.getBoundingClientRect();
    const pr = this.host.pageElement(pv.page).getBoundingClientRect();
    return { page: pv.page, x: r.left - pr.left, y: r.top - pr.top, h: r.height || 16, font: pv.box.style.font };
  }

  // ---------- input wiring ----------

  private wire(): void {
    const pages = () => Array.from({ length: this.host.doc.pageCount }, (_, i) => this.host.pageElement(i));
    const onDown = (e: PointerEvent) => {
      const page = pages().findIndex((el) => el.contains(e.target as Node));
      if (page < 0 || e.button !== 0) return;
      e.preventDefault();
      this.ime.focus({ preventScroll: true });
      const rect = this.host.pageElement(page).getBoundingClientRect();
      const x = e.clientX - rect.left, y = e.clientY - rect.top;
      const shift = e.shiftKey;
      this.dragging = true;
      void this.run(async () => {
        await this.flushIfPending();
        await this.switchStoryAt(page, y);
        const lay = this.r.layouts[page];
        const zone = this.r.dead.find((z) => z.page === page && x >= z.x && x < z.x + z.w && y >= z.y && y < z.y + z.h);
        const hit = lay ? hitTest(lay, x, y) : null;
        if (!hit && !zone) return;
        const pos = zone ? { i: zone.i, o: zone.o } : { i: hit!.i, o: hit!.o };
        this.caretLock = zone ? "tracked deletion" : null;
        if (shift) this.anchor ??= { ...this.caret };
        else this.anchor = null;
        this.caret = pos;
        this.goalX = null;
        this.notice = "";
        // Still composing: keep showing the preedit where it started.
        const c = this.composing;
        if (c && c.part === this.st.part && !this.region) this.region = { r0: c.at.i, r1: c.at.i, p0: c.at.i, p1: c.at.i };
        this.draw();
      });
    };
    const onMove = (e: PointerEvent) => {
      if (!this.dragging || !(e.buttons & 1) || this.region) return;
      const page = pages().findIndex((el) => el.contains(e.target as Node));
      const lay = this.r.layouts[page];
      if (!lay) return;
      const rect = this.host.pageElement(page).getBoundingClientRect();
      const hit = hitTest(lay, e.clientX - rect.left, e.clientY - rect.top);
      if (!hit) return;
      void this.run(() => {
        this.anchor ??= { ...this.caret };
        this.caret = { i: hit.i, o: hit.o };
        this.draw();
      });
    };
    const onUp = () => (this.dragging = false);
    document.addEventListener("pointerdown", onDown);
    document.addEventListener("pointermove", onMove);
    document.addEventListener("pointerup", onUp);
    this.unwire = () => {
      document.removeEventListener("pointerdown", onDown);
      document.removeEventListener("pointermove", onMove);
      document.removeEventListener("pointerup", onUp);
    };
    this.ime.addEventListener("keydown", (e) => this.onKeyDown(e));
    this.ime.addEventListener("beforeinput", (e) => this.onBeforeInput(e));
    this.ime.addEventListener("compositionstart", () => {
      void this.run(async () => {
        // Typing over a selection: the selection goes now (the preedit replaces it, as in Word),
        // but the state before is kept, so the commit is one undo step and a cancel restores it.
        let replaced: { before: Snapshot; caret: Pos; anchor: Pos } | undefined;
        if (this.anchor && cmp(this.anchor, this.caret) !== 0) {
          const before = this.snap();
          const caret = { ...this.caret }, anchor = { ...this.anchor };
          try {
            await this.deleteSelection();
          } catch (e) {
            this.restoreSnap(before);
            this.caret = caret;
            this.anchor = anchor;
            this.draw();
            throw e;
          }
          replaced = { before, caret, anchor };
        }
        await this.ensureRegion(this.caret.i, this.caret.i);
        this.composing = { at: { ...this.caret }, part: this.st.part, data: "", replaced };
        this.draw();
      });
    });
    this.ime.addEventListener("compositionupdate", (e) => {
      const data = e.data ?? "";
      void this.run(() => {
        if (!this.composing) return;
        this.composing.data = data;
        this.draw();
      });
    });
    this.ime.addEventListener("compositionend", (e) => {
      const data = e.data ?? "";
      this.ime.value = "";
      void this.run(async () => {
        const c = this.composing;
        this.composing = null;
        if (!c) return;
        if (!data) {
          // Cancelled: bring back the selected text and the selection.
          if (c.replaced) {
            if (this.st.part !== c.part) this.st = this.stories.get(c.part)!;
            await this.restoreTo(c.replaced.before, c.replaced.caret);
            this.anchor = c.replaced.anchor;
          }
          return this.draw();
        }
        // A click elsewhere during the composition moved the caret; the text still goes where it was typed.
        const moved = this.st.part === c.part && cmp(this.caret, c.at) !== 0 ? { ...this.caret } : null;
        if (this.st.part !== c.part) {
          this.st = this.stories.get(c.part)!;
          this.region = null;
          await this.rebuild();
        }
        this.caret = { ...c.at };
        this.anchor = null;
        this.caretLock = null;
        await this.edit("other", async () => this.typeAt(data), c.replaced ? { before: c.replaced.before, selBefore: c.replaced.caret } : {});
        if (moved) {
          this.caret = moved.i === c.at.i && moved.o >= c.at.o ? { i: moved.i, o: moved.o + data.length } : moved;
          this.draw();
        }
      });
    });
    this.ime.addEventListener("copy", (e) => {
      e.clipboardData?.setData("text/plain", this.selectionText());
      e.preventDefault();
    });
    // Paste as plain text; several lines become several paragraphs; one undo step.
    this.ime.addEventListener("paste", (e) => {
      const text = e.clipboardData?.getData("text/plain") ?? "";
      e.preventDefault();
      // A picture on the clipboard (a screenshot, a copied image) goes in as a picture.
      const file = [...(e.clipboardData?.files ?? [])].find((f) => /^image\/(png|jpeg|gif)$/.test(f.type));
      if (file) return void file.arrayBuffer().then((b) => this.insertImage(new Uint8Array(b)));
      if (text) void this.run(() => this.edit("other", () => this.typeAt(text)));
    });
    this.ime.addEventListener("cut", (e) => {
      e.clipboardData?.setData("text/plain", this.selectionText());
      e.preventDefault();
      void this.run(() => this.edit("other", () => this.deleteSelection()));
    });
  }

  /** Which story a click at page y lands in: the header band, the footer band, or the body. */
  private async switchStoryAt(page: number, y: number): Promise<void> {
    const doc = this.host.doc;
    const s = this.host.pageWidth(page) / doc.pageSize(page).widthPt;
    const sec = doc.document.section;
    const kind: HfKind | null = y < sec.marginTop * s ? "header" : y > (doc.pageSize(page).heightPt - sec.marginBottom) * s ? "footer" : null;
    let part = DOC_PART;
    if (kind) {
      const found = await this.hfPartAt(page, kind);
      if (!found) {
        if (this.st.part === DOC_PART) return; // nothing to edit there: stay in the body
        this.notice = `no ${kind} on this page`;
      } else part = found;
    }
    if (part === this.st.part && (part === DOC_PART || page === this.storyPage)) return;
    this.st = await this.openStory(part, part === DOC_PART ? "w:body" : kind === "header" ? "w:hdr" : "w:ftr");
    this.storyPage = page;
    this.region = null;
    this.anchor = null;
    await this.rebuild();
    if (part === DOC_PART) this.measureLater();
  }

  /** The header/footer part drawn on a page (from its runs), else the last section's default one. */
  private async hfPartAt(page: number, kind: HfKind): Promise<string | null> {
    const doc = this.host.doc;
    const sections = sectionParts(this.stories.get(DOC_PART)!.dt.text, this.rels);
    const runs = (await doc.collectPageRuns(page, { width: this.host.pageWidth(page) })) as unknown as RunInfo[];
    for (const name of new Set(runs.filter((r) => r.source?.story === kind).map((r) => r.source!.storyInstance))) {
      const hi = resolveInstance(name, kind, doc.document as never, sections);
      if (hi) return hi.part;
    }
    return sections[sections.length - 1]?.[kind].default ?? null;
  }

  private onBeforeInput(e: InputEvent): void {
    const t = e.inputType;
    if (t === "insertCompositionText" || t === "deleteCompositionText") return; // shown as preedit; committed at compositionend
    e.preventDefault();
    if (t === "insertFromComposition") return;
    if (t === "insertText" || t === "insertReplacementText" || t === "insertFromPaste" || t === "insertFromDrop") {
      const text = e.data ?? e.dataTransfer?.getData("text/plain") ?? "";
      if (!text) return;
      void this.run(() => this.edit(t === "insertText" ? "type" : "other", () => this.typeAt(text)));
    } else if (t === "insertParagraph" || t === "insertLineBreak") {
      void this.run(() => this.edit("other", () => this.enter()));
    } else if (t === "historyUndo") void this.undo();
    else if (t === "historyRedo") void this.redo();
    // Other input types (formatBold, ...) are refused in v1.
  }

  private onKeyDown(e: KeyboardEvent): void {
    if (e.isComposing || e.keyCode === 229) {
      // Tab during a composition must not move focus away: the commit would be lost.
      if (e.key === "Tab" || e.keyCode === 9) e.preventDefault();
      return;
    }
    const mod = e.ctrlKey || e.metaKey;
    const k = e.key;
    if (mod && !e.altKey) {
      const l = k.toLowerCase();
      if (l === "z" && !e.shiftKey) return void (e.preventDefault(), this.undo());
      if ((l === "z" && e.shiftKey) || l === "y") return void (e.preventDefault(), this.redo());
      if (l === "a") {
        e.preventDefault();
        void this.run(async () => {
          await this.flushIfPending();
          const last = this.dt.paras.length - 1;
          this.anchor = { i: 0, o: 0 };
          this.caret = { i: last, o: this.dt.para(last).text.length };
          this.draw();
        });
        return;
      }
    }
    if (k === "Backspace" || k === "Delete") {
      e.preventDefault();
      const back = k === "Backspace";
      void this.run(() => this.edit("other", () => this.deleteKey(back, mod)));
      return;
    }
    if (k === "Enter") {
      e.preventDefault();
      if (mod && !e.shiftKey && !e.altKey) return void this.insertPageBreak();
      void this.run(() => this.edit("other", () => this.enter()));
      return;
    }
    if (k === "Tab") {
      e.preventDefault();
      const dir = e.shiftKey ? -1 : 1;
      void this.run(async () => {
        await this.flushIfPending();
        if (this.inCell(this.caret.i)) {
          if (dir > 0 && this.isLastCell(this.caret.i)) await this.edit("other", () => this.addRow(), { redraw: true });
          else {
            this.cellStep(dir);
            this.draw();
          }
        } else if (this.listOf(this.caret.i)) await this.edit("other", () => this.changeLevel(dir), { redraw: true });
        else if (dir > 0) await this.edit("type", () => this.typeAt("\t"));
      });
      return;
    }
    if (mod && !e.altKey && !e.shiftKey && ["b", "i", "u"].includes(k.toLowerCase())) {
      e.preventDefault();
      void this.format(`w:${k.toLowerCase()}` as RunProp);
      return;
    }
    if (mod && e.shiftKey && (k === "*" || k === "8")) {
      e.preventDefault();
      void this.toggleList();
      return;
    }
    const nav: Record<string, () => Promise<Pos>> = {
      ArrowLeft: async () => this.horizontal(-1, mod),
      ArrowRight: async () => this.horizontal(1, mod),
      ArrowUp: () => this.vertical(-1),
      ArrowDown: () => this.vertical(1),
      Home: () => (mod ? Promise.resolve({ i: 0, o: 0 }) : this.lineEdge(-1)),
      End: () => (mod ? Promise.resolve(this.docEnd()) : this.lineEdge(1)),
    };
    const go = nav[k];
    if (!go) return;
    e.preventDefault();
    const shift = e.shiftKey;
    void this.run(async () => {
      if (shift || k === "ArrowUp" || k === "ArrowDown" || k === "Home" || k === "End") await this.flushIfPending();
      if (!shift && this.anchor && cmp(this.anchor, this.caret) !== 0 && (k === "ArrowLeft" || k === "ArrowRight")) {
        const [a, b] = order(this.anchor, this.caret);
        this.caret = k === "ArrowLeft" ? a : b;
        this.anchor = null;
      } else {
        const next = await go();
        if (shift) this.anchor ??= { ...this.caret };
        else this.anchor = null;
        this.caret = next;
      }
      if (k !== "ArrowUp" && k !== "ArrowDown") this.goalX = null;
      this.caretLock = null;
      this.notice = "";
      this.draw();
    });
  }

  private docEnd(): Pos {
    const last = this.dt.paras.length - 1;
    return { i: last, o: this.dt.para(last).text.length };
  }

  /** The next paragraph in direction `dir` that has a caret on the page (hidden ones are skipped). */
  private neighbour(i: number, dir: 1 | -1): number | null {
    for (let j = i + dir; j >= 0 && j < this.dt.paras.length; j += dir) {
      const r = this.toRendered(j);
      if (r == null || this.positionsOf(r).length) return j;
    }
    return null;
  }

  private horizontal(dir: 1 | -1, word: boolean): Pos {
    const { i, o } = this.caret;
    const text = this.dt.para(i).text;
    if (dir < 0 && o === 0) {
      const j = this.neighbour(i, -1);
      return j != null ? { i: j, o: this.dt.para(j).text.length } : { i, o };
    }
    if (dir > 0 && o >= text.length) {
      const j = this.neighbour(i, 1);
      return j != null ? { i: j, o: 0 } : { i, o };
    }
    if (word) {
      const ws = new Intl.Segmenter(undefined, { granularity: "word" });
      const bounds = [...ws.segment(text)].filter((s) => s.isWordLike).flatMap((s) => [s.index, s.index + s.segment.length]);
      bounds.push(0, text.length);
      const sorted = [...new Set(bounds)].sort((a, b) => a - b);
      return { i, o: dir > 0 ? (sorted.find((b) => b > o) ?? text.length) : ([...sorted].reverse().find((b) => b < o) ?? 0) };
    }
    return { i, o: nextBoundary(text, o, dir) };
  }

  private async vertical(dir: 1 | -1): Promise<Pos> {
    const g = this.geometry(this.caret);
    const L = this.lineOf(this.caret);
    if (!g || !L) return this.caret;
    this.goalX ??= g.x;
    const lines = this.r.layouts.flatMap((l) => l.lines).sort((a, b) => a.page - b.page || a.y - b.y || a.left - b.left);
    // Lines in the same column/cell: overlapping horizontally first, else any.
    const k = lines.indexOf(L);
    const step = (from: number): Line | undefined => {
      for (let j = from + dir; j >= 0 && j < lines.length; j += dir) {
        const c = lines[j]!;
        if (c.page !== L.page || Math.abs(c.y - L.y) > 0.5) return c;
      }
      return undefined;
    };
    const target = step(k);
    if (!target) return dir < 0 ? { i: this.caret.i, o: 0 } : this.docEnd();
    // Several lines can share a y (columns, cells): take the one nearest the goal x.
    const row = lines.filter((c) => c.page === target.page && Math.abs(c.y - target.y) <= 0.5);
    const best = row.reduce((b, c) => (dist(c, this.goalX!) < dist(b, this.goalX!) ? c : b));
    const cands = this.r.layouts[best.page]!.positions.filter((p) => p.line === best);
    const pos = cands.reduce((b, p) => (Math.abs(p.x - this.goalX!) < Math.abs(b.x - this.goalX!) ? p : b));
    return { i: pos.i, o: pos.o };
  }

  private async lineEdge(dir: 1 | -1): Promise<Pos> {
    const L = this.lineOf(this.caret);
    if (!L) return this.caret;
    const ps = this.r.layouts[L.page]!.positions.filter((p) => p.line === L);
    const p = dir < 0 ? ps[0] : ps[ps.length - 1];
    return p ? { i: p.i, o: p.o } : this.caret;
  }

  // ---------- edits ----------

  private async flushIfPending(): Promise<void> {
    if (this.region || this.dt.text !== this.r.text) await this.flush();
  }

  /** Make sure current paragraphs [from, to] are inside the preview region. */
  private async ensureRegion(from: number, to: number): Promise<void> {
    const g = this.region;
    if (g && from >= g.p0 && to <= g.p1) return;
    if (g || this.dt.text !== this.r.text) await this.flush();
    this.region = { r0: from, r1: to, p0: from, p1: to };
  }

  private checkEditable(i: number): void {
    if (this.toRendered(i) != null && this.r.mismatch.has(this.toRendered(i)!)) throw new EditRefused("this paragraph's text could not be matched to the layout; it is read-only");
  }

  private snap(): Snapshot {
    return { part: this.st.part, ...this.dt.snapshot(), num: this.num?.cur ?? null, numKeys: [...(this.num?.keys ?? [])], aux: this.aux.snapshot(), auxV: this.aux.version };
  }

  private restoreSnap(s: Snapshot): void {
    if (s.part !== this.st.part) {
      this.st = this.stories.get(s.part)!;
      this.region = null;
    }
    this.dt.restore(s);
    this.aux.restore(s.aux);
    if (this.num && s.num != null) {
      this.num.cur = s.num;
      this.num.keys = [...s.numKeys];
    }
  }

  /**
   * Run one undoable edit. `keepSelection` keeps the selection (formatting);
   * `redraw` redraws at once instead of after the typing pause.
   */
  /** `before` / `selBefore`: the state the undo step goes back to, when part of the edit already happened (IME over a selection). */
  private async edit(kind: "type" | "other", op: () => Promise<void>, opts: { keepSelection?: boolean; redraw?: boolean; before?: Snapshot; selBefore?: Pos } = {}): Promise<void> {
    const before = opts.before ?? this.snap();
    const selBefore = opts.selBefore ?? { ...this.caret };
    const anchorBefore = this.anchor;
    this.notice = "";
    // Review 15: ops noted before this edit began (an IME composition that replaced a selection) belong to it.
    try {
      await op();
    } catch (e) {
      this.restoreSnap(before);
      this.caret = selBefore;
      this.anchor = anchorBefore;
      this.draw();
      throw e;
    }
    if (this.dt.text === before.text && (this.num?.cur ?? null) === before.num && this.aux.version === before.auxV) return this.draw();
    const entry: HistoryEntry = { before, after: this.snap(), selBefore, selAfter: { ...this.caret }, kind, i: this.caret.i, at: Date.now() };
    const last = this.done[this.done.length - 1];
    if (last && kind === "type" && last.kind === "type" && last.after.part === entry.after.part && last.i === entry.i && entry.at - last.at < MERGE_MS && last.after.text === before.text) {
      last.after = entry.after;
      last.selAfter = entry.selAfter;
      last.at = entry.at;
    } else this.done.push(entry);
    this.undone = [];
    if (!opts.keepSelection) this.anchor = null;
    this.goalX = null;
    if (opts.redraw) await this.flush();
    else {
      this.draw();
      this.schedule();
    }
  }

  // ---------- bold / italic / underline ----------

  /** Toggle a run property on the selection: on unless every selected character already shows it. */
  format(prop: RunProp): Promise<void> {
    return this.run(() =>
      this.edit(
        "other",
        async () => {
          if (!this.anchor || cmp(this.anchor, this.caret) === 0) throw new EditRefused("select text first");
          await this.flushIfPending();
          const [a, b] = order(this.anchor, this.caret);
          const shows = (i: number) => (o: number) => this.renderedHas(i, o, prop);
          let all = true;
          for (let i = a.i; i <= b.i; i++) {
            const para = this.dt.para(i);
            const lo = i === a.i ? a.o : 0, hi = i === b.i ? b.o : para.text.length;
            for (const sg of para.segs) if (sg.off < hi && sg.off + sg.len > lo && !(explicitProp(para, sg.run, prop) ?? shows(i)(Math.max(lo, sg.off)))) all = false;
          }
          // New revision ids for split w:rPrChange runs: above every w:id in the story.
          let id = Math.max(0, ...[...this.dt.text.matchAll(/\sw:id="(\d+)"/g)].map((m) => Number(m[1])));
          const freshId = () => String(++id);
          for (let i = a.i; i <= b.i; i++) {
            this.checkEditable(i);
            const para = this.dt.para(i);
            const lo = i === a.i ? a.o : 0, hi = i === b.i ? b.o : para.text.length;
            const rv = this.rv();
            const next = formatRange(para, lo, hi, prop, !all, shows(i), rv ? rv.id : freshId, rv ? (o, n) => trackRPr(o, n, rv) : undefined);
            // A paragraph the selection holds no text of (an empty one: POI 59378.docx) stays as it is;
            // replacing it with its own bytes made the next Enter declare it and its neighbour.
            if (next !== para.src) this.dt.replace(i, i, [next], `rpr@${lo}-${hi}`);
          }
        },
        { keepSelection: true, redraw: true },
      ),
    );
  }

  /** Does the rendered text at (i, o) show the property? Bold/italic from the run's font; underline is not reported. */
  private renderedHas(i: number, o: number, prop: RunProp): boolean {
    if (prop === "w:u") return false;
    const ri = this.toRendered(i);
    if (ri == null) return false;
    const p = this.positionsOf(ri).find((q) => q.o === o && !q.end) ?? this.positionsOf(ri).find((q) => q.o <= o);
    const head = /^(.*?)\d+(?:\.\d+)?px/.exec(p?.font ?? "")?.[1] ?? "";
    return prop === "w:b" ? /\bbold\b|\b[6-9]00\b/.test(head) : /\b(italic|oblique)\b/.test(head);
  }

  // ---------- paragraph and character formatting (f3) ----------

  /** The style picker's list: Word's built-in shortlist (id null when the file lacks it), then every paragraph style. */
  paragraphStyles(): { quick: { label: string; id: string | null }[]; all: StyleInfo[] } {
    return { quick: quickStyles(this.styles), all: [...this.styles] };
  }

  /** The selected paragraphs (or the caret's). */
  private selectedParas(): number[] {
    const [a, b] = this.anchor ? order(this.anchor, this.caret) : [this.caret, this.caret];
    return Array.from({ length: b.i - a.i + 1 }, (_, k) => a.i + k);
  }

  /** Set a paragraph property (style, alignment, spacing, indent) on the selected paragraphs; one undo step. */
  setParagraph<P extends ParaProp>(prop: P, value: ParaValues[P]): Promise<void> {
    return this.run(() =>
      this.edit(
        "other",
        async () => {
          await this.flushIfPending();
          if (prop === "pStyle" && value && !this.styles.some((s) => s.id === value)) throw new EditRefused(`this file has no style ${String(value)}`);
          for (const i of this.selectedParas()) {
            this.checkEditable(i);
            const next = this.trackedPPr(i, setParaProp(this.dt.para(i), prop, value));
            if (next !== this.dt.src(i)) this.dt.replace(i, i, [next], `pp:${prop}`);
          }
        },
        { keepSelection: true, redraw: true },
      ),
    );
  }

  /** Set a character property (font, size, colour, highlight) on the selection; one undo step. */
  setCharacter<P extends CharProp>(prop: P, value: CharValues[P]): Promise<void> {
    return this.run(() =>
      this.edit(
        "other",
        async () => {
          if (!this.anchor || cmp(this.anchor, this.caret) === 0) throw new EditRefused("select text first");
          await this.flushIfPending();
          const [a, b] = order(this.anchor, this.caret);
          let id = Math.max(0, ...[...this.dt.text.matchAll(/\sw:id="(\d+)"/g)].map((m) => Number(m[1])));
          const freshId = () => String(++id);
          for (let i = a.i; i <= b.i; i++) {
            this.checkEditable(i);
            const para = this.dt.para(i);
            const lo = i === a.i ? a.o : 0, hi = i === b.i ? b.o : para.text.length;
            const rv = this.rv();
            const next = setCharProp(para, lo, hi, prop, value, rv ? rv.id : freshId, rv ? (o, n) => trackRPr(o, n, rv) : undefined);
            if (next !== para.src) this.dt.replace(i, i, [next], `rp:${prop}@${lo}-${hi}`);
          }
        },
        { keepSelection: true, redraw: true },
      ),
    );
  }

  /** Move the selected paragraphs' left indent by `twips` (not below 0). */
  indentBy(twips: number): Promise<void> {
    return this.run(() =>
      this.edit(
        "other",
        async () => {
          await this.flushIfPending();
          for (const i of this.selectedParas()) {
            this.checkEditable(i);
            const para = this.dt.para(i);
            const ind = para.pPr && para.idx.children(para.pPr).find((k) => k.name === "w:ind");
            const cur = Number(ind?.attributes["w:left"] ?? ind?.attributes["w:start"] ?? 0) || 0;
            const next = Math.max(0, Math.min(31680, cur + twips));
            if (next === cur) continue;
            this.dt.replace(i, i, [this.trackedPPr(i, setParaProp(para, "ind", { left: next }))], "pp:ind");
          }
        },
        { keepSelection: true, redraw: true },
      ),
    );
  }

  /** Ctrl+Enter: the paragraph ends with a page break at the caret, the rest starts the next page (as Word writes it). */
  insertPageBreak(): Promise<void> {
    return this.run(() =>
      this.edit(
        "other",
        async () => {
          this.checkLock();
          if (this.st.root !== "w:body") throw new EditRefused("a page break goes in the body, not a header or footer");
          if (this.anchor && cmp(this.anchor, this.caret) !== 0) await this.deleteSelection();
          if (this.inCell(this.caret.i)) throw new EditRefused("a page break inside a table cell is not supported");
          const { i, o } = this.caret;
          this.checkEditable(i);
          await this.ensureRegion(i, i);
          const [l, r] = this.splitSrc(i, o, this.rv());
          this.dt.replace(i, i, [appendPageBreak(parsePara(l)), r]);
          this.region!.p1 += 1;
          this.caret = { i: i + 1, o: 0 };
        },
        { redraw: true },
      ),
    );
  }

  // ---------- tracked changes (f3) ----------

  private trackOn = false;
  private author = "ooxml-editor";
  /** Revision ids this session made (all stories): text inside them is ours to change. */
  private readonly ownRevs = new Set<string>();
  private revCounter = 0;

  /** A reviser for one edit while Track changes is on; each id it gives is declared (rev:<id>). */
  private rv(): Reviser | null {
    if (!this.trackOn) return null;
    // shortcut: ids above every w:id of the story, read on each tracked edit (one pass over the part's text).
    for (const m of this.dt.text.matchAll(/\sw:id="(\d+)"/g)) this.revCounter = Math.max(this.revCounter, Number(m[1]));
    const dt = this.dt;
    return {
      id: () => {
        const id = String(++this.revCounter);
        dt.key(`rev:${id}`);
        return id;
      },
      author: this.author,
      date: new Date().toISOString().replace(/\.\d+Z$/, "Z"),
      own: this.ownRevs,
    };
  }

  /** A paragraph property change, recorded in w:pPrChange when tracking. */
  private trackedPPr(i: number, next: string): string {
    const rv = this.rv();
    return rv && next !== this.dt.src(i) ? trackPPr(this.dt.para(i), next, rv) : next;
  }

  /** Turn Track changes on or off; `author` names the new revisions. Tracked changes are drawn while it is on. */
  setTrackChanges(on: boolean, author?: string): Promise<void> {
    return this.run(async () => {
      if (author !== undefined) {
        const a = author.trim();
        if (!a || a.length > 255) throw new EditRefused("author: 1 to 255 characters");
        this.author = a;
      }
      if (on === this.trackOn) return;
      this.trackOn = on;
      await this.markup(on);
    });
  }

  private markupOn = false;
  /** Draw tracked changes (struck deleted text) or the final text; Track changes turns it on, this can turn it off again. */
  setShowChanges(on: boolean): Promise<void> {
    return this.run(() => this.markup(on));
  }
  private async markup(on: boolean): Promise<void> {
    if (!this.host.setMarkup || on === this.markupOn) return;
    // shortcut: the viewer lays a 100-page file out about 5 s slower with tracked changes drawn (f3.md); off keeps the plain speed.
    this.markupOn = on;
    this.host.setMarkup(on);
    this.region = { r0: 0, r1: -1, p0: 0, p1: -1 };
    await this.flush();
  }

  /** The revisions of the story being edited, in document order. */
  revisions(): RevInfo[] {
    return listRevisions(this.dt.paras.map((_, i) => this.dt.src(i)));
  }

  /** Accept (true) or reject (false) revision `id`, or every revision when id is null; one undo step. */
  resolveRevision(id: string | null, accept: boolean): Promise<void> {
    return this.run(() =>
      this.edit(
        "other",
        async () => {
          await this.flushIfPending();
          const ids = id === null ? this.revisions().map((r) => r.id) : [id];
          if (!ids.length) throw new EditRefused("no tracked changes here");
          for (const rid of ids) {
            const where = listRevisions(this.dt.paras.map((_, i) => this.dt.src(i))).find((r) => r.id === rid);
            // Accept/reject all: a join may already have taken a revision with the paragraph mark it sat on.
            if (!where && id === null) {
              this.dt.key(`rev:${rid}`);
              continue;
            }
            if (!where) throw new EditRefused(`no revision ${rid}`);
            for (const i of [...where.paras].sort((a, b) => b - a)) {
              this.checkEditable(i);
              const res = resolveIn(this.dt.src(i), rid, accept);
              this.dt.replace(i, i, [res.src]);
              if (res.join) {
                if (i + 1 >= this.dt.paras.length || this.dt.paras[i]!.parent !== this.dt.paras[i + 1]!.parent) throw new EditRefused("this paragraph mark ends a table cell or the story: it cannot go");
                this.checkNothingBetween(i, i + 1);
                this.checkEditable(i + 1);
                this.dt.replace(i, i + 1, [mergeParas(this.dt.para(i), this.dt.para(i + 1))]);
              }
            }
            this.dt.key(`rev:${rid}`);
          }
          this.anchor = null;
          this.caret = { i: Math.min(this.caret.i, this.dt.paras.length - 1), o: 0 };
        },
        { redraw: true },
      ),
    );
  }

  // ---------- footnotes (f3) ----------

  private async footnotesPart(create: boolean): Promise<string | null> {
    const relsText = await this.aux.text(DOC_RELS);
    if (relsText === null) return null;
    const r = relsOf(relsText).find((x) => x.type === REL.footnotes && !x.external);
    if (r) return r.target.startsWith("/") ? r.target.slice(1) : `word/${r.target}`;
    if (!create) return null;
    const name = "word/footnotes.xml";
    if (this.aux.has(name)) throw new EditRefused(`${name} exists but is not linked from the document`);
    await this.aux.set(name, "w:footnotes", NEW_FOOTNOTES);
    const nr = addRel(relsText, REL.footnotes, "footnotes.xml");
    await this.aux.set(DOC_RELS, relRoot(nr.text), nr.text, [nr.key]);
    const c = addOverride((await this.aux.text(CT_PART))!, `/${name}`, CT.footnotes);
    await this.aux.set(CT_PART, ctRoot(c.text), c.text, [c.key]);
    return name;
  }

  /** The document's footnotes (separators left out). */
  async footnotes(): Promise<NoteInfo[]> {
    await this.queue;
    const part = await this.footnotesPart(false);
    return listFootnotes(part ? await this.aux.text(part) : null);
  }

  /** Insert a footnote reference at the caret and its note with `text`; one undo step. */
  insertFootnote(text: string): Promise<void> {
    return this.run(() =>
      this.edit(
        "other",
        async () => {
          this.checkLock();
          this.bodyOnly();
          if (!text.trim()) throw new EditRefused("write the footnote first");
          await this.flushIfPending();
          if (this.anchor && cmp(this.anchor, this.caret) !== 0) await this.deleteSelection();
          const { i, o } = this.caret;
          this.checkEditable(i);
          const part = await this.footnotesPart(true);
          const cur = (await this.aux.text(part!))!;
          const id = nextFootnoteId(cur);
          const st = { text: this.styles.some((s) => s.id === "FootnoteText"), ref: this.charStyles.has("FootnoteReference") };
          this.dt.replace(i, i, [insertAt(this.dt.para(i), o, refRun(id, st.ref), "end")]);
          this.dt.key(`fn:${id}`);
          await this.aux.set(part!, "w:footnotes", appendChild(cur, footnoteXml(id, text, st)), this.aux.added().includes(part!) ? [] : [`footnote:${id}`]);
        },
        { redraw: true },
      ),
    );
  }

  /** Change footnote `id`'s text. */
  editFootnote(id: string, text: string): Promise<void> {
    return this.run(() =>
      this.edit("other", async () => {
        if (!text.trim()) throw new EditRefused("a footnote needs text");
        const part = await this.footnotesPart(false);
        if (!part) throw new EditRefused(`no footnote ${id}`);
        await this.aux.set(part, "w:footnotes", footnoteWithText((await this.aux.text(part))!, id, text), this.aux.added().includes(part) ? [] : [`footnote:${id}`]);
      }, { redraw: true }),
    );
  }

  // ---------- pictures (f3) ----------

  /** Insert a PNG, JPEG or GIF at the caret as an inline picture (a new media part); one undo step. */
  insertImage(bytes: Uint8Array, alt = ""): Promise<void> {
    return this.run(() =>
      this.edit(
        "other",
        async () => {
          this.checkLock();
          const kind = sniffImage(bytes);
          if (!kind) throw new EditRefused("pictures are PNG, JPEG or GIF files");
          if (bytes.length > 50 * 1024 * 1024) throw new EditRefused("a picture of at most 50 MB");
          await this.flushIfPending();
          if (this.anchor && cmp(this.anchor, this.caret) !== 0) await this.deleteSelection();
          const { i, o } = this.caret;
          this.checkEditable(i);
          const relsPart = this.relsPart();
          const rels = await this.aux.text(relsPart);
          if (rels === null) throw new EditRefused(`this story has no ${relsPart}; adding one is not supported`);
          let n = 1;
          while (this.aux.has(`word/media/image${n}.${kind.ext}`)) n++;
          const media = `word/media/image${n}.${kind.ext}`;
          this.aux.addBinary(media, bytes);
          const r = addRel(rels, REL.image, `${this.st.part.startsWith("word/") ? "" : "../word/"}media/image${n}.${kind.ext}`);
          await this.aux.set(relsPart, relRoot(r.text), r.text, [r.key]);
          const ctText = (await this.aux.text(CT_PART))!;
          if (!contentTypes(ctText).defaults.has(kind.ext)) {
            const c = addDefault(ctText, kind.ext, kind.mime);
            await this.aux.set(CT_PART, ctRoot(c.text), c.text, [c.key]);
          }
          // A docPr id above every one of the document's stories.
          let max = 0;
          for (const e of this.pkg.entries) if (/^word\/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$/.test(e.name)) {
            const t = this.stories.get(e.name)?.dt.text ?? (await this.pkg.readText(e.name));
            for (const m of t.matchAll(/<(?:[\w.-]+:)?docPr\b[^>]*\sid="(\d+)"/g)) max = Math.max(max, Number(m[1]));
          }
          const doc = this.host.doc;
          const sec = doc.document.section;
          const maxPx = ((doc.pageSize(0).widthPt - sec.marginLeft - sec.marginRight) * 96) / 72;
          const { cx, cy } = fitEmu(kind.w, kind.h, maxPx);
          const para = this.dt.para(i);
          const left = [...para.segs].reverse().find((s) => s.off + s.len === o), right = para.segs.find((s) => s.off === o);
          const rPr = left ? rPrOf(para, left.run) : right ? rPrOf(para, right.run) : markRPr(para);
          const run = `<w:r>${rPr}${drawingXml({ partText: this.dt.text, rid: r.id, docPrId: max + 1, name: media.slice("word/media/".length), descr: alt, cx, cy })}</w:r>`;
          this.dt.replace(i, i, [insertAt(para, o, run, "end")]);
          this.dt.key(`drawing:${max + 1}`);
        },
        { redraw: true },
      ),
    );
  }

  /** The picture at (or next to) the caret in its paragraph. */
  pictureAtCaret(): { id: string; cx: number; cy: number; descr: string } | null {
    const p = this.nearestPicture();
    return p ? { id: p.id, cx: p.cx, cy: p.cy, descr: p.descr } : null;
  }
  private nearestPicture(): PictureAt | null {
    const ps = picturesIn(this.dt.para(this.caret.i));
    return ps.sort((a, b) => Math.abs(a.at - this.caret.o) - Math.abs(b.at - this.caret.o))[0] ?? null;
  }

  /** Resize the caret's picture to `widthPx` CSS pixels wide, keeping its ratio. */
  resizePicture(widthPx: number): Promise<void> {
    return this.run(() =>
      this.edit(
        "other",
        async () => {
          await this.flushIfPending();
          const p = this.nearestPicture();
          if (!p) throw new EditRefused("put the caret next to a picture first");
          this.checkEditable(this.caret.i);
          const cx = Math.round(widthPx * EMU_PER_PX), cy = Math.round((p.cy * cx) / p.cx);
          this.dt.replace(this.caret.i, this.caret.i, [resizePicture(this.dt.para(this.caret.i), p, cx, cy)]);
          this.dt.key(`drawing:${p.id}`);
        },
        { redraw: true },
      ),
    );
  }

  /** Set the caret's picture's alt text. */
  setPictureAlt(text: string): Promise<void> {
    return this.run(() =>
      this.edit("other", async () => {
        await this.flushIfPending();
        const p = this.nearestPicture();
        if (!p) throw new EditRefused("put the caret next to a picture first");
        this.checkEditable(this.caret.i);
        this.dt.replace(this.caret.i, this.caret.i, [setPictureAlt(this.dt.para(this.caret.i), p, text)]);
        this.dt.key(`drawing:${p.id}`);
      }),
    );
  }

  // ---------- table structure (f3) ----------

  /** Each current w:tbl's place among the original part's w:tbl (null: added this session). */
  private tableOrigins(): (number | null)[] {
    if (!this.dt.ops.tables) this.dt.ops.tables = this.st.origIdx.elements.filter((e) => e.name === "w:tbl").map((_, k) => k);
    return this.dt.ops.tables;
  }

  /** Record a table operation for the declaration (rows Tab added before become trIns entries first). */
  private logTable(origin: number, op: string): void {
    const log = (this.dt.ops.tbl[origin] ??= []);
    const tabRows = this.dt.ops.rows[origin] ?? 0;
    if (tabRows) {
      const tbl = this.st.origIdx.elements.filter((e) => e.name === "w:tbl")[origin]!;
      const n = this.st.origIdx.children(tbl).filter((k) => k.name === "w:tr").length;
      for (let k = 0; k < tabRows; k++) log.push(`trIns:${n + k}`);
      delete this.dt.ops.rows[origin];
    }
    log.push(op);
  }

  /** The table, row and cell around paragraph i, in the current text. */
  private tableAt(i: number): { idx: XmlIndex; tbl: XmlElementSpan; pos: number; origin: number | null; r: number; k: number; col: number; span: number } {
    const idx = indexXml(this.dt.text);
    const c = this.cellOf(i, idx);
    if (!c) throw new EditRefused("put the caret in a table cell first");
    for (let e = idx.elements[c.tbl.parent]; e; e = idx.elements[e.parent]) if (e.name === "w:tbl") throw new EditRefused("tables inside tables are not supported");
    const all = idx.elements.filter((e) => e.name === "w:tbl");
    const pos = all.indexOf(c.tbl);
    const rows = idx.children(c.tbl).filter((x) => x.name === "w:tr");
    const cells = idx.children(c.tr).filter((x) => x.name === "w:tc");
    const k = cells.indexOf(c.tc);
    let col = 0;
    const span = (tc: XmlElementSpan) => {
      const tcPr = idx.children(tc).find((x) => x.name === "w:tcPr");
      const g = tcPr && idx.children(tcPr).find((x) => x.name === "w:gridSpan");
      return Math.max(1, Number(g?.attributes["w:val"] ?? 1) || 1);
    };
    for (let x = 0; x < k; x++) col += span(cells[x]!);
    return { idx, tbl: c.tbl, pos, origin: this.tableOrigins()[pos] ?? null, r: rows.indexOf(c.tr), k, col, span: span(c.tc) };
  }

  /** Run a table operation on the caret's table: read, change, write back, re-map the paragraphs; one undo step. */
  private tableOp(op: (m: TTable, at: ReturnType<DocxEditor["tableAt"]>) => { key?: string; caret?: { r: number; col: number } }): Promise<void> {
    return this.run(() =>
      this.edit(
        "other",
        async () => {
          this.checkLock();
          await this.flushIfPending();
          const at = this.tableAt(this.caret.i);
          const byStart = new Map(this.dt.paras.map((p, n) => [p.start, n]));
          for (const [s, n] of byStart) if (s > at.tbl.start && s < at.tbl.end) this.checkEditable(n);
          const m = readTable(at.idx, at.tbl, (s) => byStart.get(s));
          const res = op(m, at);
          if (at.origin === null && res.key && /^(merge|split)/.test(res.key)) throw new EditRefused("save the file before merging or splitting cells of a table added in this session");
          const text = writeTable(m);
          const from = m.rows.flatMap((r) => r.cells.flatMap((c) => c.from));
          const spans = readStory(indexXml(`<w:body>${text}</w:body>`)).paras.map((p) => ({ start: p.start - 8, end: p.end - 8 }));
          if (spans.length !== from.length) throw new Error(`table rewrite: ${spans.length} paragraphs written, ${from.length} tracked`);
          this.dt.rewrite(at.tbl.start, at.tbl.end, text, spans, from);
          if (res.key && at.origin !== null) this.logTable(at.origin, res.key);
          // The caret goes to the first paragraph of the cell at (r, col), else of the table.
          const want = res.caret ?? { r: at.r, col: at.col };
          const row = m.rows[Math.min(want.r, m.rows.length - 1)]!;
          const st = starts(row);
          let cellK = st.findIndex((s, x) => s <= want.col && want.col < s + row.cells[x]!.span);
          if (cellK < 0) cellK = 0;
          let n = 0;
          for (const r of m.rows) {
            if (r === row) break;
            for (const c of r.cells) n += c.from.length;
          }
          for (let x = 0; x < cellK; x++) n += row.cells[x]!.from.length;
          const first = this.dt.paras.findIndex((p) => p.start === at.tbl.start + spans[0]!.start);
          this.anchor = null;
          this.caret = { i: first + n, o: 0 };
        },
        { redraw: true },
      ),
    );
  }

  /** Insert a table of `rows` x `cols` after the caret's paragraph (body only). */
  insertTable(rows: number, cols: number): Promise<void> {
    return this.run(() =>
      this.edit(
        "other",
        async () => {
          this.checkLock();
          if (this.st.root !== "w:body") throw new EditRefused("tables go in the body, not a header or footer");
          await this.flushIfPending();
          const i = this.caret.i;
          const ref = this.dt.paras[i]!;
          const idx = indexXml(this.dt.text);
          const body = idx.elements.find((e) => e.name === "w:body")!;
          const p = idx.elements.find((e) => e.name === "w:p" && e.start === ref.start);
          if (!p || p.parent !== body.index) throw new EditRefused("a table goes after a paragraph of the body, not inside a table or content control");
          const doc = this.host.doc;
          const sec = doc.document.section;
          const width = Math.round((doc.pageSize(this.r.layouts[0]?.page ?? 0).widthPt - sec.marginLeft - sec.marginRight) * 20);
          const tbl = newTable(rows, cols, width);
          // Word keeps a paragraph after a table: add one when nothing but the section follows.
          const next = idx.children(body)[idx.children(body).indexOf(p) + 1];
          const tail = !next || (next.name !== "w:p" && next.name !== "w:tbl") ? blankLike(this.dt.src(i)) : "";
          const insert = tbl + tail;
          const spans = readStory(indexXml(`<w:body>${insert}</w:body>`)).paras.map((q) => ({ start: q.start - 8, end: q.end - 8 }));
          const pos = idx.elements.filter((e) => e.name === "w:tbl" && e.start < p.end).length;
          this.tableOrigins().splice(pos, 0, null);
          this.dt.ops.newTables++;
          this.dt.insertRaw(p.end, insert, spans, i, { parent: -1, container: -1 });
          this.anchor = null;
          this.caret = { i: i + 1, o: 0 };
        },
        { redraw: true },
      ),
    );
  }

  /** Insert a row above (dir -1) or below (1) the caret's row. */
  insertTableRow(dir: -1 | 1): Promise<void> {
    return this.tableOp((m, at) => {
      const r = dir < 0 ? at.r : at.r + 1;
      insertRow(m, r);
      return { key: `trIns:${r}`, caret: { r, col: at.col } };
    });
  }
  deleteTableRow(): Promise<void> {
    return this.tableOp((m, at) => {
      deleteRow(m, at.r);
      return { key: `trDel:${at.r}`, caret: { r: Math.max(0, at.r - 1), col: at.col } };
    });
  }
  /** Insert a column left (dir -1) or right (1) of the caret's cell. */
  insertTableColumn(dir: -1 | 1): Promise<void> {
    return this.tableOp((m, at) => {
      const c = dir < 0 ? at.col : at.col + at.span;
      insertColumn(m, c);
      return { key: `colIns:${c}`, caret: { r: at.r, col: c } };
    });
  }
  deleteTableColumn(): Promise<void> {
    return this.tableOp((m, at) => {
      deleteColumn(m, at.col);
      return { key: `colDel:${at.col}`, caret: { r: at.r, col: Math.max(0, at.col - 1) } };
    });
  }
  /** Width of the caret's grid column, in twips. */
  setTableColumnWidth(twips: number): Promise<void> {
    return this.tableOp((m, at) => {
      setColumnWidth(m, at.col, twips);
      return { key: `w:${at.col}` };
    });
  }
  /** Merge the selected cells of one row (anchor cell to caret cell). */
  mergeTableCells(): Promise<void> {
    const a = this.anchor;
    return this.tableOp((m, at) => {
      if (!a) throw new EditRefused("select from one cell to another in the same row");
      const other = this.tableAt(a.i);
      if (other.tbl.start !== at.tbl.start || other.r !== at.r) throw new EditRefused("select cells of one row");
      const c0 = Math.min(at.col, other.col), c1 = Math.max(at.col + at.span, other.col + other.span);
      mergeCells(m, at.r, c0, c1 - c0);
      return { key: `merge:${at.r}:${c0}:${c1 - c0}`, caret: { r: at.r, col: c0 } };
    });
  }
  /** Split the caret's merged cell into one cell per grid column. */
  splitTableCell(): Promise<void> {
    return this.tableOp((m, at) => {
      splitCell(m, at.r, at.col);
      return { key: `split:${at.r}:${at.col}`, caret: { r: at.r, col: at.col } };
    });
  }

  // ---------- comments (f3) ----------

  /** The comments part and its commentsExtended part, by the document's relationships; created when `create`. */
  private async commentParts(create: "none" | "comments" | "extended"): Promise<{ part: string | null; ex: string | null }> {
    const relsText = await this.aux.text(DOC_RELS);
    if (relsText === null) {
      if (create !== "none") throw new EditRefused("this file has no word/_rels/document.xml.rels; adding one is not supported");
      return { part: null, ex: null };
    }
    const rels = relsOf(relsText);
    const at = (type: string) => {
      const r = rels.find((x) => x.type === type && !x.external);
      return r ? (r.target.startsWith("/") ? r.target.slice(1) : `word/${r.target}`) : null;
    };
    let part = at(REL.comments), ex = at(REL.commentsExtended);
    const addPart = async (name: string, root: string, text: string, type: string, ct: string) => {
      if (this.aux.has(name)) throw new EditRefused(`${name} exists but is not linked from the document`);
      await this.aux.set(name, root, text);
      const r = addRel((await this.aux.text(DOC_RELS))!, type, name.slice("word/".length));
      await this.aux.set(DOC_RELS, relRoot(r.text), r.text, [r.key]);
      const c = addOverride((await this.aux.text(CT_PART))!, `/${name}`, ct);
      await this.aux.set(CT_PART, ctRoot(c.text), c.text, [c.key]);
    };
    if (!part && create !== "none") {
      await addPart("word/comments.xml", "w:comments", NEW_COMMENTS, REL.comments, CT.comments);
      part = "word/comments.xml";
    }
    if (!ex && create === "extended") {
      await addPart("word/commentsExtended.xml", "w15:commentsEx", NEW_COMMENTS_EX, REL.commentsExtended, CT.commentsExtended);
      ex = "word/commentsExtended.xml";
    }
    return { part, ex };
  }

  /** The document's comments (reply parent and resolved state from commentsExtended, when the file has it). */
  async comments(): Promise<CommentInfo[]> {
    await this.queue;
    const { part, ex } = await this.commentParts("none");
    return listComments(part ? await this.aux.text(part) : null, ex ? await this.aux.text(ex) : null);
  }

  private async setComments(part: string, text: string, ids: string[]): Promise<void> {
    await this.aux.set(part, "w:comments", text, this.aux.added().includes(part) ? [] : ids.map((i) => `comment:${i}`));
  }
  private async setCommentsEx(ex: string, text: string, key: string): Promise<void> {
    await this.aux.set(ex, "w15:commentsEx", text, this.aux.added().includes(ex) ? [] : [key]);
  }

  private nextCommentId(comments: string | null): string {
    const ids = [...(comments ?? "").matchAll(/<w:comment\b[^>]*\sw:id="(\d+)"/g), ...this.stories.get(DOC_PART)!.dt.text.matchAll(/<w:comment(?:RangeStart|RangeEnd|Reference)\b[^>]*\sw:id="(\d+)"/g)].map((m) => Number(m[1]));
    return String(Math.max(-1, ...ids) + 1);
  }

  private commentStyles() {
    return { text: this.styles.some((s) => s.id === "CommentText"), ref: this.charStyles.has("CommentReference") };
  }

  /** A paragraph id for a new comment, when the comments part declares the w14 namespace (else null: no reply / resolve record). */
  private async paraIdFor(part: string, seed: string): Promise<string | null> {
    const t = (await this.aux.text(part))!;
    if (!/<w:comments\b[^>]*\sxmlns:w14="http:\/\/schemas\.microsoft\.com\/office\/word\/2010\/wordml"/.test(t)) return null;
    const ex = (await this.commentParts("none")).ex;
    return freshParaId(Number(seed), t, ex ? ((await this.aux.text(ex)) ?? "") : "", this.dt.text);
  }

  private bodyOnly(): void {
    if (this.st.root !== "w:body") throw new EditRefused("comments go in the body, not a header or footer");
  }

  /** Add a comment on the selection; one undo step. */
  addComment(text: string): Promise<void> {
    return this.run(() =>
      this.edit(
        "other",
        async () => {
          this.bodyOnly();
          if (!text.trim()) throw new EditRefused("write the comment first");
          if (!this.anchor || cmp(this.anchor, this.caret) === 0) throw new EditRefused("select the text to comment on first");
          await this.flushIfPending();
          const [a, b] = order(this.anchor, this.caret);
          for (let k = a.i; k <= b.i; k++) this.checkEditable(k);
          const { part } = await this.commentParts("comments");
          const id = this.nextCommentId(await this.aux.text(part!));
          const st = this.commentStyles();
          if (a.i === b.i) {
            const end = insertAt(this.dt.para(a.i), b.o, rangeEnd(id, st.ref), "end");
            this.dt.replace(a.i, a.i, [insertAt(parsePara(end), a.o, rangeStart(id), "start")]);
          } else {
            this.dt.replace(b.i, b.i, [insertAt(this.dt.para(b.i), b.o, rangeEnd(id, st.ref), "end")]);
            this.dt.replace(a.i, a.i, [insertAt(this.dt.para(a.i), a.o, rangeStart(id), "start")]);
          }
          this.dt.key(`comment:${id}`);
          const xml = commentXml({ id, author: this.author, initials: initials(this.author), date: isoNow(), text, paraId: await this.paraIdFor(part!, id), styles: st });
          await this.setComments(part!, appendChild((await this.aux.text(part!))!, xml), [id]);
        },
        { keepSelection: true, redraw: true },
      ),
    );
  }

  /** Paragraphs of the body holding any marker of these comments. */
  private commentParas(ids: ReadonlySet<string>): number[] {
    const out: number[] = [];
    this.dt.paras.forEach((_, i) => {
      const src = this.dt.src(i);
      if ([...src.matchAll(/<w:comment(?:RangeStart|RangeEnd|Reference)\b[^>]*\sw:id="([^"]*)"/g)].some((m) => ids.has(m[1]!))) out.push(i);
    });
    return out;
  }

  /** Reply to comment `id`: a new comment on the same range, linked as its reply (commentsExtended) when the file can hold that. */
  replyComment(id: string, text: string): Promise<void> {
    return this.run(() =>
      this.edit(
        "other",
        async () => {
          this.bodyOnly();
          if (!text.trim()) throw new EditRefused("write the reply first");
          await this.flushIfPending();
          const { part } = await this.commentParts("none");
          const list = listComments(part ? await this.aux.text(part) : null, null);
          const parent = list.find((c) => c.id === id);
          if (!parent || !part) throw new EditRefused(`no comment ${id}`);
          const rid = this.nextCommentId(await this.aux.text(part));
          const st = this.commentStyles();
          let found = 0;
          for (const i of this.commentParas(new Set([id]))) {
            this.checkEditable(i);
            let src = this.dt.src(i);
            src = src.replace(rangeStart(id), () => (found++, rangeStart(id) + rangeStart(rid)));
            // After the parent's reference run.
            src = src.replace(new RegExp(`<w:r\\b(?:(?!<w:r\\b)[\\s\\S])*?<w:commentReference w:id="${id}"\\/><\\/w:r>`), (m) => (found++, m + rangeEnd(rid, st.ref)));
            if (src !== this.dt.src(i)) this.dt.replace(i, i, [src]);
          }
          if (found < 2) throw new EditRefused("the comment's range is not inside the body's paragraphs");
          this.dt.key(`comment:${rid}`);
          const paraId = parent.paraId ? await this.paraIdFor(part, rid) : null;
          const xml = commentXml({ id: rid, author: this.author, initials: initials(this.author), date: isoNow(), text, paraId, styles: st });
          await this.setComments(part, appendChild((await this.aux.text(part))!, xml), [rid]);
          if (paraId && parent.paraId) {
            const { ex } = await this.commentParts("extended");
            const r = setCommentEx((await this.aux.text(ex!))!, paraId, { parent: parent.paraId });
            await this.setCommentsEx(ex!, r.text, r.key);
          }
        },
        { redraw: true },
      ),
    );
  }

  /** Mark comment `id` resolved (done) or open again; needs the comment's paragraph id (commentsExtended). */
  resolveComment(id: string, done = true): Promise<void> {
    return this.run(() =>
      this.edit("other", async () => {
        const { part } = await this.commentParts("none");
        const c = listComments(part ? await this.aux.text(part) : null, null).find((x) => x.id === id);
        if (!c) throw new EditRefused(`no comment ${id}`);
        if (!c.paraId) throw new EditRefused("this file's comments have no paragraph ids, so a resolved state cannot be saved");
        const { ex } = await this.commentParts("extended");
        const r = setCommentEx((await this.aux.text(ex!))!, c.paraId, { done });
        await this.setCommentsEx(ex!, r.text, r.key);
      }),
    );
  }

  /** Change comment `id`'s text. */
  editComment(id: string, text: string): Promise<void> {
    return this.run(() =>
      this.edit("other", async () => {
        if (!text.trim()) throw new EditRefused("a comment needs text; delete it instead");
        const { part } = await this.commentParts("none");
        if (!part) throw new EditRefused(`no comment ${id}`);
        await this.setComments(part, withText((await this.aux.text(part))!, id, text), [id]);
      }),
    );
  }

  /** Delete comment `id` and its replies: the markers in the body and the comments. */
  deleteComment(id: string): Promise<void> {
    return this.run(() =>
      this.edit(
        "other",
        async () => {
          this.bodyOnly();
          await this.flushIfPending();
          const { part, ex } = await this.commentParts("none");
          if (!part) throw new EditRefused(`no comment ${id}`);
          const list = listComments(await this.aux.text(part), ex ? await this.aux.text(ex) : null);
          if (!list.some((c) => c.id === id)) throw new EditRefused(`no comment ${id}`);
          const ids = new Set([id]);
          for (let more = true; more; ) {
            more = false;
            for (const c of list) if (c.parent && ids.has(c.parent) && !ids.has(c.id)) (ids.add(c.id), (more = true));
          }
          const paras = this.commentParas(ids);
          const all = [...this.dt.text.matchAll(/<w:comment(?:RangeStart|RangeEnd|Reference)\b[^>]*\sw:id="([^"]*)"/g)].filter((m) => ids.has(m[1]!)).length;
          const inParas = paras.reduce((n, i) => n + [...this.dt.src(i).matchAll(/<w:comment(?:RangeStart|RangeEnd|Reference)\b[^>]*\sw:id="([^"]*)"/g)].filter((m) => ids.has(m[1]!)).length, 0);
          if (all !== inParas) throw new EditRefused("part of this comment's range sits between paragraphs or tables; deleting it is not supported");
          for (const i of paras) {
            this.checkEditable(i);
            this.dt.replace(i, i, [dropMarkers(this.dt.src(i), ids)]);
          }
          let t = (await this.aux.text(part))!;
          for (const c of ids) {
            t = replaceComment(t, c, "");
            this.dt.key(`comment:${c}`);
          }
          await this.setComments(part, t, [...ids]);
          const pids = new Set(list.filter((c) => ids.has(c.id) && c.paraId).map((c) => c.paraId!));
          if (ex && pids.size) {
            const before = (await this.aux.text(ex))!;
            const after = removeCommentEx(before, pids);
            if (after !== before) await this.aux.set(ex, "w15:commentsEx", after, this.aux.added().includes(ex) ? [] : [...pids].map((p) => `commentEx:${p}`));
          }
        },
        { redraw: true },
      ),
    );
  }

  // ---------- hyperlinks (f3) ----------

  /** The external link at the caret: its address and relationship id. */
  async linkAtCaret(): Promise<{ url: string; rid: string } | null> {
    await this.queue;
    const l = linkAt(this.dt.para(this.caret.i), this.caret.o);
    if (!l) return null;
    const r = relsOf((await this.aux.text(this.relsPart())) ?? "").find((x) => x.id === l.rid);
    return r?.external ? { url: r.target, rid: l.rid } : null;
  }

  /** The story's relationships part (document.xml.rels, or the header's / footer's own). */
  private relsPart(): string {
    const name = this.st.part.slice(this.st.part.lastIndexOf("/") + 1);
    return `${this.st.part.slice(0, this.st.part.lastIndexOf("/"))}/_rels/${name}.rels`;
  }

  private async newLinkRel(url: string): Promise<string> {
    const part = this.relsPart();
    const text = await this.aux.text(part);
    if (text === null) throw new EditRefused(`this story has no ${part}; adding one is not supported`);
    const r = addRel(text, REL.hyperlink, url, true);
    await this.aux.set(part, relRoot(r.text), r.text, [r.key]);
    return r.id;
  }

  /**
   * With a selection: link it to `url`. With the caret in a link: point the link at `url`
   * (its relationship is changed when no other link uses it, else the link gets a new one).
   */
  setLink(url: string): Promise<void> {
    return this.run(() =>
      this.edit(
        "other",
        async () => {
          const u = checkUrl(url);
          await this.flushIfPending();
          if (this.anchor && cmp(this.anchor, this.caret) !== 0) {
            const [a, b] = order(this.anchor, this.caret);
            if (a.i !== b.i) throw new EditRefused("a link stays inside one paragraph");
            this.checkEditable(a.i);
            const rid = await this.newLinkRel(u);
            this.dt.replace(a.i, a.i, [wrapLink(this.dt.para(a.i), a.o, b.o, rid, this.charStyles.has("Hyperlink"), this.dt.text)]);
            this.dt.key(`link:${rid}`);
            return;
          }
          const i = this.caret.i;
          const l = linkAt(this.dt.para(i), this.caret.o);
          if (!l) throw new EditRefused("select text, or put the caret in a link");
          this.checkEditable(i);
          const part = this.relsPart();
          const text = (await this.aux.text(part))!;
          const uses = [...this.dt.text.matchAll(/\s[\w.-]+:id="([^"]*)"/g)].filter((m) => m[1] === l.rid).length;
          if (uses === 1 && relsOf(text).find((r) => r.id === l.rid)?.external) await this.aux.set(part, relRoot(text), setRelTarget(text, l.rid, u), [`rel:${l.rid}`]);
          else {
            const rid = await this.newLinkRel(u);
            this.dt.replace(i, i, [relinkTo(this.dt.para(i), l, rid)]);
            this.dt.key(`link:${l.rid}`);
            this.dt.key(`link:${rid}`);
          }
        },
        { keepSelection: true, redraw: true },
      ),
    );
  }

  /** Remove the link at the caret (its text stays); its relationship goes when nothing else uses it. */
  removeLink(): Promise<void> {
    return this.run(() =>
      this.edit(
        "other",
        async () => {
          await this.flushIfPending();
          const i = this.caret.i;
          const l = linkAt(this.dt.para(i), this.caret.o);
          if (!l) throw new EditRefused("put the caret in a link first");
          this.checkEditable(i);
          this.dt.replace(i, i, [unwrapLink(this.dt.para(i), l)]);
          this.dt.key(`link:${l.rid}`);
          const part = this.relsPart();
          const text = await this.aux.text(part);
          const used = [...this.dt.text.matchAll(/\s[\w.-]+:(?:id|embed|link)="([^"]*)"/g)].some((m) => m[1] === l.rid && !/w:id/.test(m[0]));
          if (text && !used) await this.aux.set(part, relRoot(text), removeRel(text, l.rid), [`rel:${l.rid}`]);
        },
        { redraw: true },
      ),
    );
  }

  // ---------- find and replace (f3) ----------

  private findQ: { query: string; opt: FindOptions } | null = null;
  private matches: Match[] = [];

  private texts(): string[] {
    return this.dt.paras.map((_, i) => this.dt.para(i).text);
  }

  private currentMatch(): number {
    if (!this.anchor) return -1;
    const [a, b] = order(this.anchor, this.caret);
    return this.matches.findIndex((m) => m.i === a.i && m.i === b.i && m.o === a.o && m.o + m.len === b.o);
  }

  /** Every match gets a yellow box; the selected one is also the selection. Matches inside the typing preview are left out. */
  private drawMatches(): void {
    const g = this.region;
    for (const m of this.matches) if (!g || m.i < g.p0 || m.i > g.p1) this.drawRange({ i: m.i, o: m.o }, { i: m.i, o: m.o + m.len }, "docx-match", "rgba(250,204,21,.45)");
  }

  private selectMatch(m: Match | null): void {
    if (!m) return;
    this.anchor = { i: m.i, o: m.o };
    this.caret = { i: m.i, o: m.o + m.len };
  }

  /** Search the story for `query` and select the first match at or after the caret. Resolves to the number of matches. */
  find(query: string, opt: FindOptions = {}): Promise<number> {
    let n = 0;
    return this.run(async () => {
      await this.flushIfPending();
      this.findQ = query ? { query, opt } : null;
      this.matches = query ? findAll(this.texts(), query, opt) : [];
      const from = this.anchor ? order(this.anchor, this.caret)[0] : this.caret;
      this.selectMatch(nextMatch(this.matches, from));
      n = this.matches.length;
      this.notice = query && !n ? `"${query}" not found` : "";
      this.draw();
    }).then(() => n);
  }

  /** Select the next (dir 1) or previous (-1) match. */
  findNext(dir: 1 | -1 = 1): Promise<void> {
    return this.run(async () => {
      if (!this.findQ) return;
      await this.flushIfPending();
      this.matches = findAll(this.texts(), this.findQ.query, this.findQ.opt);
      const ms = this.matches;
      if (!ms.length) return this.draw();
      const cur = this.currentMatch();
      let k: number;
      if (cur >= 0) k = (cur + dir + ms.length) % ms.length;
      else if (dir > 0) k = ms.indexOf(nextMatch(ms, this.caret)!);
      else {
        const at = this.caret;
        const before = ms.filter((m) => m.i < at.i || (m.i === at.i && m.o < at.o));
        k = before.length ? ms.indexOf(before[before.length - 1]!) : ms.length - 1;
      }
      this.selectMatch(ms[k]!);
      this.draw();
    });
  }

  /** Replace the selected match (when the selection is one) and select the next; else select the next match. */
  replace(text: string): Promise<void> {
    return this.run(async () => {
      // Review 13, finding 8: nothing to replace without a search, and the status bar says so.
      if (!this.findQ) return void (this.notice = "Type the text to find in Find what first.");
      await this.flushIfPending();
      const k = this.currentMatch();
      if (k < 0) {
        this.selectMatch(nextMatch(this.matches, this.caret));
        return this.draw();
      }
      const m = this.matches[k]!;
      await this.edit("other", async () => this.replaceAt(m, text), { redraw: true });
      this.matches = findAll(this.texts(), this.findQ.query, this.findQ.opt);
      this.selectMatch(nextMatch(this.matches, { i: m.i, o: m.o + text.length }));
      this.draw();
    });
  }

  /** Replace every match; one undo step. Matches in read-only text (field results, tracked text) stay and are counted. */
  replaceAll(text: string): Promise<number> {
    let done = 0;
    return this.run(async () => {
      // Review 13, finding 8: nothing to replace without a search, and the status bar says so.
      if (!this.findQ) return void (this.notice = "Type the text to find in Find what first.");
      await this.flushIfPending();
      const ms = findAll(this.texts(), this.findQ.query, this.findQ.opt);
      let skipped = 0;
      await this.edit(
        "other",
        async () => {
          for (const m of [...ms].reverse()) {
            try {
              this.replaceAt(m, text);
              done++;
            } catch (e) {
              if (!(e instanceof EditRefused)) throw e;
              skipped++;
            }
          }
          this.anchor = null;
        },
        { redraw: true },
      );
      this.matches = findAll(this.texts(), this.findQ.query, this.findQ.opt);
      this.notice = `${done} replaced${skipped ? `, ${skipped} in read-only text left as they are` : ""}`;
      this.draw();
    }).then(() => done);
  }

  private replaceAt(m: Match, text: string): void {
    this.checkEditable(m.i);
    const del = parsePara(deleteRange(this.dt.para(m.i), m.o, m.o + m.len));
    this.dt.replace(m.i, m.i, [text ? insertText(del, m.o, text) : del.src]);
    this.caret = { i: m.i, o: m.o + text.length };
  }

  /** Hide the matches. */
  clearFind(): Promise<void> {
    return this.run(() => {
      this.findQ = null;
      this.matches = [];
      this.draw();
    });
  }

  // ---------- lists ----------

  /** The list paragraph i belongs to: its own w:numPr, else what the viewer numbered (style). */
  private listOf(i: number): { numId: string; ilvl: number; direct: boolean } | null {
    const np = numPrOf(this.dt.para(i));
    if (np && np.numId != null) return np.numId === "0" ? null : { numId: np.numId, ilvl: np.ilvl, direct: true };
    const ri = this.toRendered(i);
    const l = ri != null ? this.r.lists.get(ri) : undefined;
    return l ? { numId: l.numId, ilvl: l.level, direct: false } : null;
  }

  private pStyleOf(i: number): string | null {
    const para = this.dt.para(i);
    const st = para.pPr && para.idx.children(para.pPr).find((k) => k.name === "w:pStyle");
    return st?.attributes["w:val"] ?? null;
  }

  /** End the list at paragraph i (Enter on an empty item). */
  private async endList(i: number): Promise<void> {
    const l = this.listOf(i);
    if (!l) return;
    await this.ensureRegion(i, i);
    const para = this.dt.para(i);
    const style = this.pStyleOf(i);
    // A style that numbers needs an explicit "no list" (numId 0); otherwise drop the paragraph's own numPr.
    const next = !l.direct || (style && this.listStyles.has(style)) ? setPPrChild(para, "w:numPr", numPrElement("0", 0)) : setPPrChild(para, "w:numPr", "");
    this.dt.replace(i, i, [next], "ppr");
  }

  /** Tab / Shift+Tab in a list item: one level deeper / shallower, within the levels its list defines. */
  /** Is paragraph i the first paragraph of its list (no earlier paragraph uses the same w:num)? */
  private isFirstListItem(i: number): boolean {
    const l = this.listOf(i);
    if (!l) return false;
    for (let j = 0; j < i; j++) if (this.listOf(j)?.numId === l.numId) return false;
    return true;
  }

  private async changeLevel(dir: 1 | -1): Promise<void> {
    const [a, b] = this.anchor ? order(this.anchor, this.caret) : [this.caret, this.caret];
    // Word: Tab / Shift+Tab on the first item of a list moves the whole list (its level indents).
    if (a.i === b.i && this.num && this.isFirstListItem(a.i)) {
      const moved = shiftListIndent(this.num.cur, this.listOf(a.i)!.numId, dir * LIST_STEP_TWIPS);
      if (moved) {
        this.num.cur = moved.text;
        if (!this.num.keys.includes(`abstractNum:${moved.abstractId}`)) this.num.keys.push(`abstractNum:${moved.abstractId}`);
        return;
      }
      if (dir < 0) throw new EditRefused("the list is already at the left edge");
    }
    await this.ensureRegion(a.i, b.i);
    for (let i = a.i; i <= b.i; i++) {
      const l = this.listOf(i);
      if (!l) continue;
      const lvl = l.ilvl + dir;
      if (lvl < 0) continue;
      if (lvl > 8 || (this.num && !levelsOf(this.num.cur, l.numId).has(lvl))) throw new EditRefused(`this list has no level ${lvl + 1}`);
      const para = this.dt.para(i);
      const np = para.pPr && para.idx.children(para.pPr).find((k) => k.name === "w:numPr");
      const next = l.direct && np ? setPPrChild(para, "w:numPr", setChild(para.src.slice(np.start, np.end), "w:ilvl", `<w:ilvl w:val="${lvl}"/>`, ["w:ilvl", "w:numId", "w:numberingChange", "w:ins"])) : setPPrChild(para, "w:numPr", numPrElement(l.numId, lvl));
      this.dt.replace(i, i, [next], "ppr");
    }
  }

  /** Bullet list on/off for the selected paragraphs (reuses a bullet w:num; adds one only when none exists). */
  toggleList(): Promise<void> {
    return this.run(() =>
      this.edit(
        "other",
        async () => {
          await this.flushIfPending();
          const [a, b] = this.anchor ? order(this.anchor, this.caret) : [this.caret, this.caret];
          const ids = Array.from({ length: b.i - a.i + 1 }, (_, k) => a.i + k);
          for (const i of ids) this.checkEditable(i);
          if (ids.every((i) => this.listOf(i))) {
            for (const i of ids) await this.endList(i);
            return;
          }
          let numId: string | null;
          if (!this.num) numId = await this.addedNumbering();
          else {
            numId = findBulletNum(this.num.cur);
            if (!numId) {
              const added = addBulletDefinition(this.num.cur);
              this.num.cur = added.text;
              numId = added.numId;
              this.num.keys.push(`abstractNum:${added.abstractId}`, `num:${added.numId}`);
            }
          }
          await this.ensureRegion(a.i, b.i);
          for (const i of ids) if (!this.listOf(i)) this.dt.replace(i, i, [setPPrChild(this.dt.para(i), "w:numPr", numPrElement(numId, 0))], "ppr");
        },
        { keepSelection: true, redraw: true },
      ),
    );
  }

  /**
   * A file with no numbering part (p-docx: 21 Apache POI files): Word adds word/numbering.xml with
   * the first list. Added here as a new part (a relationship and a content type with it) holding
   * one bullet definition; a later list in the session reuses it. Undo takes the part back out.
   */
  private async addedNumbering(): Promise<string> {
    const made = await this.aux.text(NUMBERING_PART);
    if (made !== null) {
      if (!this.aux.added().includes(NUMBERING_PART)) throw new EditRefused(`${NUMBERING_PART} exists but is not linked from the document`);
      return findBulletNum(made)!;
    }
    // A document with no relationships part at all (2 POI files) gets one, added like the numbering part.
    const relsText = (await this.aux.text(DOC_RELS)) ?? `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>`;
    const ctText = await this.aux.text(CT_PART);
    if (ctText === null) throw new EditRefused("this file has no [Content_Types].xml, so a numbering part cannot be given a content type");
    const added = addBulletDefinition(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<w:numbering xmlns:w="${W_NS}"/>`);
    await this.aux.set(NUMBERING_PART, "w:numbering", added.text);
    const nr = addRel(relsText, REL.numbering, "numbering.xml");
    await this.aux.set(DOC_RELS, relRoot(nr.text), nr.text, [nr.key]);
    const c = addOverride(ctText, `/${NUMBERING_PART}`, CT.numbering);
    await this.aux.set(CT_PART, ctRoot(c.text), c.text, [c.key]);
    return added.numId;
  }

  // ---------- tables ----------

  private inCell(i: number): boolean {
    return this.dt.paras[i]!.container !== this.r.bodyIndex;
  }

  /** Tab / Shift+Tab in a table cell: select the next / previous cell's text. */
  /** The w:tc, w:tr and w:tbl around paragraph i, in the current text. */
  private cellOf(i: number, idx: XmlIndex): { tc: XmlElementSpan; tr: XmlElementSpan; tbl: XmlElementSpan } | null {
    const at = this.dt.paras[i]!.start;
    const p = idx.elements.find((e) => e.name === "w:p" && e.start === at);
    let tc: XmlElementSpan | undefined, tr: XmlElementSpan | undefined, tbl: XmlElementSpan | undefined;
    for (let e = p; e; e = e.parent >= 0 ? idx.elements[e.parent] : undefined) {
      if (!tc && e.name === "w:tc") tc = e;
      else if (tc && !tr && e.name === "w:tr") tr = e;
      else if (tr && e.name === "w:tbl") {
        tbl = e;
        break;
      }
    }
    return tc && tr && tbl ? { tc, tr, tbl } : null;
  }

  private isLastCell(i: number): boolean {
    const idx = indexXml(this.dt.text);
    const c = this.cellOf(i, idx);
    if (!c) return false;
    const rows = idx.children(c.tbl).filter((k) => k.name === "w:tr");
    const cells = idx.children(c.tr).filter((k) => k.name === "w:tc");
    return rows[rows.length - 1] === c.tr && cells[cells.length - 1] === c.tc;
  }

  /**
   * Tab in the last cell (Word): add a row after the last one. It copies the
   * row's w:tblPrEx and w:trPr and each cell's w:tcPr verbatim (except
   * w:vMerge, so the new row starts no merge and is not hidden in one), with
   * one empty paragraph per cell that keeps the cell's first w:pPr.
   */
  private async addRow(): Promise<void> {
    const i = this.caret.i;
    this.checkEditable(i);
    const idx = indexXml(this.dt.text);
    const c = this.cellOf(i, idx)!;
    const t = this.dt.text;
    // Under any prefix (docx2python writes wp14:paraId); only the 2010 namespace has these names.
    const strip = (tag: string) => tag.replace(/\s+[\w.-]+:(paraId|textId)\s*=\s*("[^"]*"|'[^']*')/g, "");
    const open = (e: XmlElementSpan) => strip(e.selfClosing ? t.slice(e.start, e.end).replace(/\s*\/>$/, ">") : t.slice(e.start, e.contentStart));
    let insert = open(c.tr);
    for (const k of idx.children(c.tr)) if (k.name === "w:tblPrEx" || k.name === "w:trPr") insert += t.slice(k.start, k.end);
    const spans: { start: number; end: number }[] = [];
    for (const tc of idx.children(c.tr).filter((k) => k.name === "w:tc")) {
      insert += open(tc);
      const tcPr = idx.children(tc).find((k) => k.name === "w:tcPr");
      if (tcPr) {
        const vm = idx.children(tcPr).find((k) => k.name === "w:vMerge");
        insert += vm ? t.slice(tcPr.start, vm.start) + t.slice(vm.end, tcPr.end) : t.slice(tcPr.start, tcPr.end);
      }
      const p0 = idx.children(tc).find((k) => k.name === "w:p");
      const pPr = p0 && idx.children(p0).find((k) => k.name === "w:pPr");
      let pPrSrc = pPr ? t.slice(pPr.start, pPr.end) : "";
      const sect = pPr && idx.children(pPr).find((k) => k.name === "w:sectPr");
      if (sect) pPrSrc = t.slice(pPr!.start, sect.start) + t.slice(sect.end, pPr!.end);
      const pSrc = `<w:p>${pPrSrc}</w:p>`;
      spans.push({ start: insert.length, end: insert.length + pSrc.length });
      insert += pSrc + "</w:tc>";
    }
    insert += "</w:tr>";
    let after = i;
    while (after + 1 < this.dt.paras.length && this.dt.paras[after + 1]!.start < c.tr.end) after++;
    // The table's place among the original part's tables (a table added this session needs no key).
    const tblN = this.tableOrigins()[idx.elements.filter((e) => e.name === "w:tbl").indexOf(c.tbl)] ?? null;
    const rowAt = idx.children(c.tbl).filter((k) => k.name === "w:tr").length;
    this.dt.insertRaw(c.tr.end, insert, spans, after, { parent: -1, container: -1 });
    if (tblN !== null && this.dt.ops.tbl[tblN]) this.dt.ops.tbl[tblN]!.push(`trIns:${rowAt}`);
    else if (tblN !== null) this.dt.ops.rows[tblN] = (this.dt.ops.rows[tblN] ?? 0) + 1;
    this.anchor = null;
    this.caret = { i: after + 1, o: 0 };
  }

  private cellStep(dir: 1 | -1): void {
    const { i } = this.caret;
    const here = this.dt.paras[i]!.container;
    let j = i;
    while (j >= 0 && j < this.dt.paras.length && this.dt.paras[j]!.container === here) j += dir;
    if (j < 0 || j >= this.dt.paras.length || !this.inCell(j)) throw new EditRefused(dir > 0 ? "last cell of the table" : "first cell of the table");
    const c = this.dt.paras[j]!.container;
    let first = j, last = j;
    while (first > 0 && this.dt.paras[first - 1]!.container === c) first--;
    while (last < this.dt.paras.length - 1 && this.dt.paras[last + 1]!.container === c) last++;
    this.anchor = { i: first, o: 0 };
    this.caret = { i: last, o: this.dt.para(last).text.length };
  }

  private checkLock(): void {
    if (this.caretLock) throw new EditRefused(`cannot type inside a ${this.caretLock}`);
  }

  private async typeAt(text: string): Promise<void> {
    this.checkLock();
    if (this.anchor && cmp(this.anchor, this.caret) !== 0) await this.deleteSelection();
    const lines = text.replace(/\r\n?/g, "\n").split("\n");
    for (let k = 0; k < lines.length; k++) {
      if (k > 0) await this.split();
      const piece = lines[k]!;
      if (!piece) continue;
      const { i, o } = this.caret;
      this.checkEditable(i);
      await this.ensureRegion(i, i);
      const rv = this.rv();
      this.dt.replace(i, i, [rv ? insertTracked(this.dt.para(i), o, piece, rv) : insertText(this.dt.para(i), o, piece)], undefined, { a: o, b: o, len: piece.length });
      this.caret = { i, o: o + piece.length };
    }
  }

  /** Enter: splits the paragraph; on an empty list item it ends the list instead. */
  private async enter(): Promise<void> {
    this.checkLock();
    if (this.anchor && cmp(this.anchor, this.caret) !== 0) await this.deleteSelection();
    const { i } = this.caret;
    if (!this.dt.para(i).text && this.listOf(i)) {
      this.checkEditable(i);
      return this.endList(i);
    }
    return this.split();
  }

  /** splitAt, and a w:pPrChange both halves would carry gets a new id in the first (ids are unique in a part). */
  private splitSrc(i: number, o: number, rv: Reviser | null): [string, string] {
    let [l, r] = splitAt(this.dt.para(i), o);
    if (/<w:pPrChange\b/.test(l)) {
      let max = Math.max(this.revCounter, ...[...this.dt.text.matchAll(/\sw:id="(\d+)"/g)].map((m) => Number(m[1])));
      l = l.replace(/(<w:pPrChange\b[^>]*?\sw:id=")(\d+)"/, (_m, h: string) => {
        const id = rv ? rv.id() : String((this.revCounter = ++max));
        this.dt.key(`rev:${id}`);
        return `${h}${id}"`;
      });
    }
    return [l, r];
  }

  private async split(): Promise<void> {
    const { i, o } = this.caret;
    this.checkEditable(i);
    await this.ensureRegion(i, i);
    const rv = this.rv();
    const [l, r] = this.splitSrc(i, o, rv);
    // Tracked: the new paragraph mark (the first half's) is an inserted one.
    this.dt.replace(i, i, [rv ? markMark(parsePara(l), "ins", rv) : l, r]);
    this.region!.p1 += 1;
    this.caret = { i: i + 1, o: 0 };
  }

  private async deleteKey(back: boolean, word: boolean): Promise<void> {
    this.checkLock();
    if (this.anchor && cmp(this.anchor, this.caret) !== 0) return this.deleteSelection();
    const { i, o } = this.caret;
    const text = this.dt.para(i).text;
    const rv = this.rv();
    if (back && o === 0) {
      if (i === 0) return;
      return rv ? this.deleteMark(i - 1, rv, { i: i - 1, o: this.dt.para(i - 1).text.length }) : this.join(i - 1);
    }
    if (!back && o >= text.length) {
      if (i >= this.dt.paras.length - 1) return;
      return rv ? this.deleteMark(i, rv, { i: i + 1, o: 0 }) : this.join(i);
    }
    this.checkEditable(i);
    const to = word ? this.horizontal(back ? -1 : 1, true).o : nextBoundary(text, o, back ? -1 : 1);
    const [a, b] = back ? [to, o] : [o, to];
    await this.ensureRegion(i, i);
    this.dt.replace(i, i, [rv ? deleteTracked(this.dt.para(i), a, b, rv) : deleteRange(this.dt.para(i), a, b)], undefined, { a, b, len: 0 });
    this.caret = { i, o: a };
  }

  /**
   * Review 7, finding 4: what sits between paragraphs a..b at body level (a bookmark, a
   * comment range, a stray w:br, an XML comment) would go with a join: refuse instead.
   */
  private checkNothingBetween(a: number, b: number): void {
    for (let k = a; k < b; k++) {
      const gap = this.dt.text.slice(this.dt.paras[k]!.end, this.dt.paras[k + 1]!.start);
      if (gap.trim()) {
        const what = /^\s*<(!--|[\w.:-]+)/.exec(gap)?.[1];
        throw new EditRefused(`cannot join these paragraphs: ${what === "!--" ? "an XML comment" : what ? `<${what}>` : "content"} sits between them`);
      }
    }
  }

  /** Tracked join: paragraph i's mark is marked deleted; the paragraphs stay apart until it is accepted. */
  private async deleteMark(i: number, rv: Reviser, caret: Pos): Promise<void> {
    if (this.dt.paras[i]!.parent !== this.dt.paras[i + 1]!.parent) throw new EditRefused("cannot join paragraphs across a table, cell or content-control boundary");
    this.checkEditable(i);
    await this.ensureRegion(i, i + 1);
    this.dt.replace(i, i, [markMark(this.dt.para(i), "del", rv)]);
    this.caret = caret;
  }

  /** Join paragraph i+1 onto i. */
  private async join(i: number): Promise<void> {
    if (this.dt.paras[i]!.parent !== this.dt.paras[i + 1]!.parent) throw new EditRefused("cannot join paragraphs across a table, cell or content-control boundary");
    this.checkNothingBetween(i, i + 1);
    this.checkEditable(i);
    this.checkEditable(i + 1);
    await this.ensureRegion(i, i + 1);
    const len = this.dt.para(i).text.length;
    this.dt.replace(i, i + 1, [mergeParas(this.dt.para(i), this.dt.para(i + 1))]);
    this.region!.p1 -= 1;
    this.caret = { i, o: len };
  }

  private async deleteSelection(): Promise<void> {
    if (!this.anchor) return;
    const [a, b] = order(this.anchor, this.caret);
    this.anchor = null;
    const rv = this.rv();
    if (a.i === b.i) {
      this.checkEditable(a.i);
      await this.ensureRegion(a.i, a.i);
      this.dt.replace(a.i, a.i, [rv ? deleteTracked(this.dt.para(a.i), a.o, b.o, rv) : deleteRange(this.dt.para(a.i), a.o, b.o)], undefined, { a: a.o, b: b.o, len: 0 });
      this.caret = a;
      return;
    }
    for (let k = a.i; k <= b.i; k++) {
      if (this.dt.paras[k]!.parent !== this.dt.paras[a.i]!.parent) throw new EditRefused("cannot delete across a table, cell or content-control boundary");
      this.checkEditable(k);
    }
    if (rv) {
      // Tracked: each paragraph's part of the text and every mark but the last are marked deleted; nothing is joined.
      await this.ensureRegion(a.i, b.i);
      for (let k = a.i; k <= b.i; k++) {
        const p = this.dt.para(k);
        let next = parsePara(deleteTracked(p, k === a.i ? a.o : 0, k === b.i ? b.o : p.text.length, rv));
        if (k < b.i) next = parsePara(markMark(next, "del", rv));
        if (next.src !== p.src) this.dt.replace(k, k, [next.src]);
      }
      this.caret = a;
      return;
    }
    this.checkNothingBetween(a.i, b.i);
    await this.ensureRegion(a.i, b.i);
    const left = parsePara(deleteRange(this.dt.para(a.i), a.o, this.dt.para(a.i).text.length, undefined, "first"));
    const right = parsePara(deleteRange(this.dt.para(b.i), 0, b.o, undefined, "last"));
    this.dt.replace(a.i, b.i, [mergeParas(left, right)]);
    this.region!.p1 -= b.i - a.i;
    this.caret = a;
  }

  // ---------- undo / redo ----------

  undo(): Promise<void> {
    return this.run(async () => {
      if (this.composing) return;
      const e = this.done.pop();
      if (!e) return;
      this.undone.push(e);
      await this.restoreTo(e.before, e.selBefore);
    });
  }

  redo(): Promise<void> {
    return this.run(async () => {
      if (this.composing) return;
      const e = this.undone.pop();
      if (!e) return;
      this.done.push(e);
      await this.restoreTo(e.after, e.selAfter);
    });
  }

  private async restoreTo(s: Snapshot, sel: Pos): Promise<void> {
    this.restoreSnap(s);
    this.region = { r0: 0, r1: -1, p0: 0, p1: -1 };
    this.anchor = null;
    this.caret = sel;
    await this.flush();
  }

  // ---------- selection ----------

  private selectionText(): string {
    if (!this.anchor || cmp(this.anchor, this.caret) === 0) return "";
    const [a, b] = order(this.anchor, this.caret);
    if (a.i === b.i) return this.dt.para(a.i).text.slice(a.o, b.o);
    const out = [this.dt.para(a.i).text.slice(a.o)];
    for (let k = a.i + 1; k < b.i; k++) out.push(this.dt.para(k).text);
    out.push(this.dt.para(b.i).text.slice(0, b.o));
    return out.join("\n");
  }

  /** Test hook: put the caret (and optionally an anchor) at model positions. */
  setCaret(pos: Pos, anchor?: Pos): Promise<void> {
    return this.run(async () => {
      await this.flushIfPending();
      // Review 7, finding 11: an offset past the paragraph's end is its end, as a click past the text.
      const clamp = (p: Pos): Pos => {
        const i = Math.max(0, Math.min(this.dt.paras.length - 1, Math.trunc(p.i)));
        return { i, o: Math.max(0, Math.min(this.dt.para(i).text.length, Math.trunc(p.o))) };
      };
      this.caret = clamp(pos);
      this.anchor = anchor ? clamp(anchor) : null;
      this.caretLock = null;
      this.draw();
      this.ime.focus({ preventScroll: true });
    });
  }

  /** Test hook: page geometry of the caret. */
  caretGeometry(): { page: number; x: number; y: number; h: number; estimated: boolean; measured: boolean } | null {
    const g = this.geometry(this.caret);
    if (!g) return null;
    const ri = this.toRendered(this.caret.i);
    const est = ri != null && this.positionsOf(ri).some((p) => p.estimated);
    const meas = ri != null && this.positionsOf(ri).some((p) => p.measured);
    return { page: g.page, x: g.x, y: g.y, h: g.h, estimated: est, measured: meas };
  }

  /** Test hook: our paragraphs with no text whose caret was measured or estimated. */
  emptyParagraphs(): number[] {
    return [...new Set(this.r.layouts.flatMap((l) => l.positions.filter((p) => p.estimated || p.measured).map((p) => p.i)))];
  }

  /** Test hook: can paragraph i be edited (its text matched the layout)? */
  editable(i: number): boolean {
    const ri = this.toRendered(i);
    return ri != null && !this.r.mismatch.has(ri);
  }

  /** Remove listeners and layers (the page opens another file). */
  destroy(): void {
    if (this.timer) clearTimeout(this.timer);
    this.unwire();
    this.ime.remove();
    this.caretEl.remove();
    for (const l of this.layer) l?.remove();
  }

  focus(): void {
    this.ime.focus({ preventScroll: true });
  }
}

/**
 * Our paragraph text against the renderer's. Two atoms may come back as another single
 * character, so offsets still agree: a `w:sym` (U+FFFC in ours) as the symbol's own `w:char`
 * (U+F094 in a Symbol font: POI form_footnotes.docx), a `w:noBreakHyphen` (U+2011) as "-"
 * (POI stress008.docx).
 */
function sameText(ours: string, drawn: string): boolean {
  if (ours === drawn) return true;
  if (ours.length !== drawn.length) return false;
  for (let k = 0; k < ours.length; k++) if (ours[k] !== drawn[k] && ours[k] !== "\uFFFC" && !(ours[k] === "\u2011" && drawn[k] === "-")) return false;
  return true;
}

/** Replace a part's text by `next`, writing only the range that differs from `current`. */
async function setPartText(pkg: OpcPackage, part: string, current: string, next: string): Promise<void> {
  if (current === next) return;
  let p = 0;
  while (p < current.length && p < next.length && current[p] === next[p]) p++;
  let s = 0;
  while (s < current.length - p && s < next.length - p && current[current.length - 1 - s] === next[next.length - 1 - s]) s++;
  await pkg.editPart(part, [{ start: p, end: current.length - s, insert: next.slice(p, next.length - s) }]);
}

function cmp(a: Pos, b: Pos): number {
  return a.i - b.i || a.o - b.o;
}
function order(a: Pos, b: Pos): [Pos, Pos] {
  return cmp(a, b) <= 0 ? [a, b] : [b, a];
}
function dist(L: Line, x: number): number {
  return x < L.left ? L.left - x : x > L.right ? x - L.right : 0;
}
function cmpPath(a: string, b: string): number {
  const x = a.split(".").map(Number), y = b.split(".").map(Number);
  for (let k = 0; k < Math.max(x.length, y.length); k++) {
    const d = (x[k] ?? -1) - (y[k] ?? -1);
    if (d) return d;
  }
  return 0;
}
