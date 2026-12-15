/**
 * PPTX text editing on top of a viewer that renders with @silurus/ooxml.
 *
 * Flow: click a slide shape (origin "slide", with a shapeId) -> read its
 * <p:txBody> from the slide XML -> render a copy of the deck with that shape's
 * text emptied so the canvas text does not double -> lay an HTML box over the
 * shape -> every input changes the model and writes the shape's paragraphs
 * back into the part through opc-patch -> leaving the box re-renders the deck.
 *
 * Shapes: the first click selects a shape (frame + handles); dragging moves
 * or resizes it, arrows nudge it, Delete removes it; a second click (or Enter)
 * edits its text. Geometry, insertions and deletions go through the same
 * history of part-text snapshots as typing.
 *
 * Tables (a p:graphicFrame with an a:tbl): a click goes straight into the
 * cell under it, in the same edit box; Tab / Shift+Tab move to the next /
 * previous cell (table.ts). A cell's edits are recorded under
 * `<frame id>/tc:<r>:<c>` and declared as a:tbl{tc:<r>:<c>/txBody,tc:<r>:<c>/p:<n>}.
 */
import { openPackage, indexXml, type XmlElementSpan, type XmlIndex } from "@ooxml-editor/opc-patch";
import { Deck, type PartValue } from "./deck.js";
import { addSlide, copySlide, deleteSlide, duplicateSlide, layouts, moveSlide, pasteSlide, PRES, PRES_RELS, slideList, Work, addMedia, declare, type ChangeSet, type SlideClip } from "./slides.js";
import { formatParas, formatRuns, wholeBody, type ParaFormat, type RunFormat } from "./format.js";
import { remapRanges } from "./fmt-ranges.js";
import { basicShapeXml, copyWithNewIds, findObject, imageSize, pictureXml, relIdsIn, reorder, setAltText, setShapeColor, type BasicShape } from "./shapes.js";
import { addRel, readRels, relBase, relative, relsOf, contentTypeOf } from "./package-xml.js";
import { notesBody, notesPartOf } from "./notes.js";
import type { PptxElementContext, PptxPresentation, PptxTextRunInfo } from "@silurus/ooxml/pptx";
import { applyBody, comparePos, deleteRange, emptiedText, findShape, insertLineBreak, itemLength, paraLength, parseBody, plainText, replaceText, splitParagraph, type Body, type Pos } from "./txbody.js";
import { Overlay } from "./overlay.js";
import { History, type HistoryEntry, type ParaOps } from "./history.js";
import { slideParts } from "./parts.js";
import { idsIn, insertShape, nextShapeId, readGeometry, referencesTo, removeShape, resizeBox, textBoxXml, toLocal, writeGeometry, type Box } from "./geometry.js";
import { SelectionFrame } from "./selection.js";
import { cellAt, cellBox, cellMargins, findTable, hitCell, originOf, rowEdges, slideTables, stepCell, type CellRef, type Table } from "./table.js";

/** "shape": the whole shape is declared (shape:<id>): colour, z-order, alt text. */
type EditKind = "text" | "geom" | "add" | "delete" | "shape";
type Bounds = { x: number; y: number; width: number; height: number; rotation: number };

interface Selected {
  slide: number;
  part: string;
  shapeId: string;
  tag: string; // p:sp or p:cxnSp
  abs: Box; // slide EMU, as the viewer reports it
  rotation: number;
  frame: SelectionFrame;
  movable: boolean;
  pending: Box | null; // arrow-key nudges not yet written
  timer: ReturnType<typeof setTimeout> | null;
}

/** Arrow-key nudge: 0.1 inch; with Alt, 1 pt. */
const NUDGE = 91440, NUDGE_FINE = 12700;

/** What the editor needs from the page that shows the deck. */
export interface ViewerHost {
  /** Positioned element that holds the canvas; the edit box is added to it. */
  readonly stage: HTMLElement;
  readonly canvas: HTMLCanvasElement;
  readonly slide: number;
  /** CSS width the slide is drawn at. */
  readonly cssWidth: number;
  /** The presentation on screen (used for hit tests and run metrics). */
  readonly pres: PptxPresentation;
  /** Load bytes and draw the current slide. `temporary` draws without replacing `pres`. */
  show(bytes: ArrayBuffer, opts?: { temporary?: boolean }): Promise<void>;
  goTo(slide: number): Promise<void>;
  /** Returns a function that removes the listener. */
  onSlideChange(cb: () => void): () => void;
  /** Where speaker notes are shown and edited (optional). */
  readonly notes?: HTMLElement;
  /** The slide whose thumbnail has focus (copy, cut and paste then act on slides), or null. */
  focusedSlide?(): number | null;
}

interface Session {
  part: string;
  slide: number;
  /** The shape's id, or for a table cell `<frame id>/tc:<r>:<c>` (the key its edits are recorded under). */
  shapeId: string;
  /** A table cell: its graphicFrame and position. */
  cell: { frameId: string; ref: CellRef } | null;
  hadTxBody: boolean;
  base: string;
  current: string;
  body: Body;
  overlay: Overlay;
  composing: { a: Pos; b: Pos } | null;
  /** Where the caret goes after the last change. */
  caret: Pos;
  /** The latest preedit text (compositionupdate), committed if the box closes mid-composition. */
  preedit: string;
  /** Speaker notes: the box sits in this panel, not over the slide. */
  notes?: HTMLElement;
  /** The box's last selection, for toolbar controls that take the focus (a colour picker, a list). */
  lastSel?: { a: Pos; b: Pos };
}

export interface EditorState {
  editing: { slide: number; shapeId: string; cell?: CellRef } | null;
  /** `seq` grows with every new selection, so a caller can wait for the one after a change. */
  selected: { slide: number; shapeId: string; movable: boolean; seq: number } | null;
  /** Why the last action was refused, if it was. */
  notice: string | null;
  composing: boolean;
  editedParts: readonly string[];
  canUndo: boolean;
  canRedo: boolean;
  /** Grows with every change to the slide list (add, delete, move), for a thumbnail rail. */
  slideSeq: number;
  /** Grows with every write to the deck. */
  seq: number;
}


export class PptxEditor {
  private session: Session | null = null;
  private readonly history = new History();
  private queue: Promise<void> = Promise.resolve();
  /** part -> how its edits must be declared to the harness. */
  private readonly touched = new Map<string, Map<string, Set<EditKind>>>();
  private selected: Selected | null = null;
  private selectSeq = 0;
  /** Bumped when a session ends; a Tab to the next cell still running sees it and stops. */
  private switching = 0;
  /** Text typed while a Tab opens the next cell; it goes into that cell. */
  private typeAhead: string[] | null = null;
  private escapeAfterSwitch = false;
  private switchFrom: Session | null = null;
  private notice: string | null = null;
  private readonly txBodyLess = new Set<string>();
  /** `part#<frame>/tc:<r>:<c>` of table cells that had no a:txBody: the cell itself is declared. */
  private readonly cellNoTx = new Set<string>();
  /** `part#shapeId` -> that shape's paragraph op log (paragraph keys of the declaration). */
  private readonly paraOps = new Map<string, ParaOps>();
  /** part -> its text before the first edit, to tell when undo brought a shape back (review 4, finding 13). */
  private readonly originals = new Map<string, string>();
  private readonly parked = new Map<string, Map<string, { kinds: Set<EditKind>; ops: ParaOps | undefined }>>();
  private parts: string[] = [];
  private onState: ((s: EditorState) => void) | null = null;
  private teardown: (() => void)[] = [];

  /** part -> the element and keys its package-level changes declare (presentation.xml, rels, content types). */
  private readonly structDecl = new Map<string, { element: string; keys: Set<string> }>();
  /** `part#shapeId` of text bodies a format button changed (declared with the fmt key). */
  private readonly fmtShapes = new Set<string>();
  /**
   * Review 13, finding 1: the selections a run format was applied to in the edit box (`p.o-p.o`, a caret: its
   * paragraph); null once a format applied to the whole shape. Declared `fmt@<range>;…`: run formats only there.
   */
  private readonly fmtRanges = new Map<string, string[] | null>();
  /** Slide parts pasted (declared --pasted). */
  private readonly pastedSlides = new Set<string>();
  /** Added part -> the part it copies (Duplicate Slide) and its value when copied; declared --copy while it still has that value. */
  private readonly copies = new Map<string, { src: string; value: PartValue }>();
  /**
   * Review 13, finding 4: the slide order the user asked for (r:ids), kept apart from the XML: a move
   * applies its (from, to) to the order before it; an add, duplicate, paste or delete takes the deck's
   * order after it. Declared as presentation.xml's `order:` key, so a save that puts a slide elsewhere FAILs.
   */
  private slideOrder: string[] | null = null;
  private slideSeq = 0;
  private seq = 0;
  /** This deck, for copy and paste between decks. */
  readonly deckId = Math.random().toString(36).slice(2);

  private constructor(private readonly host: ViewerHost, private readonly pkg: Deck) {}

  static async create(host: ViewerHost, bytes: Uint8Array): Promise<PptxEditor> {
    const ed = new PptxEditor(host, new Deck(await openPackage(bytes)));
    ed.parts = await slideParts(ed.pkg);
    const down = (e: PointerEvent) => void ed.onPointerDown(e);
    const key = (e: KeyboardEvent) => ed.onKeyDown(e);
    host.stage.addEventListener("pointerdown", down);
    window.addEventListener("keydown", key);
    const off = host.onSlideChange(() => {
      ed.clearSelection();
      void ed.endSession().then(() => ed.showNotes());
    });
    const copy = (e: ClipboardEvent) => void ed.onClipboard(e, "copy");
    const cut = (e: ClipboardEvent) => void ed.onClipboard(e, "cut");
    const paste = (e: ClipboardEvent) => void ed.onClipboard(e, "paste");
    window.addEventListener("copy", copy);
    window.addEventListener("cut", cut);
    window.addEventListener("paste", paste);
    const selchange = () => {
      const s = ed.session;
      const sel = s?.overlay.getSelection();
      if (s && sel) s.lastSel = sel;
    };
    document.addEventListener("selectionchange", selchange);
    ed.teardown.push(() => document.removeEventListener("selectionchange", selchange));
    ed.teardown.push(() => host.stage.removeEventListener("pointerdown", down), () => window.removeEventListener("keydown", key), off);
    ed.teardown.push(() => window.removeEventListener("copy", copy), () => window.removeEventListener("cut", cut), () => window.removeEventListener("paste", paste));
    void ed.showNotes();
    return ed;
  }

  /** Detach from the page (another file was opened). Unsaved edits are dropped. */
  destroy(): void {
    for (const f of this.teardown) f();
    this.teardown = [];
    if (this.selected?.timer) clearTimeout(this.selected.timer);
    this.selected?.frame.destroy();
    this.selected = null;
    this.session?.overlay.destroy();
    this.session = null;
    this.onState = null;
  }

  subscribe(cb: (s: EditorState) => void): void {
    this.onState = cb;
    this.emit();
  }

  get state(): EditorState {
    return {
      // While Tab opens the next cell, the cell being left still counts as edited (callers wait on this).
      editing: this.editingState(this.session ?? this.switchFrom),
      selected: this.selected ? { slide: this.selected.slide, shapeId: this.selected.shapeId, movable: this.selected.movable, seq: this.selectSeq } : null,
      notice: this.notice,
      composing: !!this.session?.composing,
      editedParts: this.pkg.editedParts,
      canUndo: this.history.canUndo,
      canRedo: this.history.canRedo,
      slideSeq: this.slideSeq,
      seq: this.seq,
    };
  }

  private editingState(s: Session | null): EditorState["editing"] {
    return s ? (s.cell ? { slide: s.slide, shapeId: s.cell.frameId, cell: s.cell.ref } : { slide: s.slide, shapeId: s.shapeId }) : null;
  }

  private emit(): void {
    this.seq++;
    this.onState?.(this.state);
  }

  /** `part#element` declarations for ooxml-roundtrip --edit, one per edited part. */
  declaredEdits(): string[] {
    return this.declaredPartEdits();
  }

  /** The part declarations without the op log. */
  declaredPartEdits(): string[] {
    // The smallest element holding every edit to the part, plus the keys of the
    // children inside it that changed (harness L11 checks the rest is intact):
    // one shape's text -> p:txBody{p:<n>,p:+<k>}; its geometry -> p:spPr{xfrm}; both -> p:sp{xfrm,txBody,p:<n>};
    // anything else -> p:spTree{shape:N | shape:N/txBody,shape:N/p:<n> | shape:N/xfrm, ...}.
    // The paragraph keys come from the editing operations (paraOps), never from a diff.
    // Review 14, finding 4: an added slide (a duplicate, a new slide) the user edited is declared too, in the long
    // form that names each shape (the harness compares a duplicate with its source and a new slide with an empty one).
    const edited = this.pkg.editedParts, added = this.pkg.addedParts;
    return [...edited, ...added.filter((p) => this.touched.has(p) && !edited.includes(p))].map((p) => {
      const st = this.structDecl.get(p);
      const shapes = this.touched.get(p);
      const isAdded = added.includes(p);
      const order = p === PRES && this.slideOrder ? [`order:${this.slideOrder.join(" ")}`] : [];
      if (st && !shapes) return `${p}#${st.element}{${[...st.keys, ...order].join(",")}}`;
      if (!shapes) return `${p}#p:spTree`;
      const fmt = (id: string, prefix = "") => {
        if (!this.fmtShapes.has(`${p}#${id}`)) return [];
        const r = this.fmtRanges.get(`${p}#${id}`);
        return [r ? `${prefix}fmt@${r.join(";")}` : `${prefix}fmt`];
      };
      // Table cells (`<frame>/tc:<r>:<c>`): one table only -> a:tbl{tc:<r>:<c>/txBody,tc:<r>:<c>/p:<n>};
      // with other edits in the part -> shape:<frame>/tc:<r>:<c>/... under p:spTree.
      const cellKeys = (id: string, prefix: string) => {
        const tc = id.slice(id.indexOf("/") + 1);
        return this.cellNoTx.has(`${p}#${id}`) ? [`${prefix}${tc}`] : [`${prefix}${tc}/txBody`, ...fmt(id, `${prefix}${tc}/`), ...this.paraKeys(p, id, `${prefix}${tc}/`)];
      };
      const ids = [...shapes.keys()];
      const frames = new Set(ids.map((id) => (id.includes("/tc:") ? id.split("/")[0] : `shape ${id}`)));
      if (!isAdded && ids.every((id) => id.includes("/tc:")) && frames.size === 1) return `${p}#a:tbl{${ids.flatMap((id) => cellKeys(id, "")).join(",")}}`;
      const [[onlyId, only] = []] = [...shapes.entries()];
      if (!isAdded && shapes.size === 1 && only && onlyId && !onlyId.includes("/tc:") && !only.has("add") && !only.has("delete") && !only.has("shape")) {
        const para = only.has("text") ? [...fmt(onlyId), ...this.paraKeys(p, onlyId)] : [];
        const brace = (k: string[]) => (k.length ? `{${k.join(",")}}` : "");
        if (only.has("geom") && only.has("text")) return `${p}#p:sp{${["xfrm", "txBody", ...para].join(",")}}`;
        if (only.has("geom")) return `${p}#p:spPr{xfrm}`;
        return this.txBodyLess.has(p) ? `${p}#p:sp{${["txBody", ...para].join(",")}}` : `${p}#p:txBody${brace(para)}`;
      }
      const keys: string[] = [];
      for (const [id, kinds] of shapes) {
        if (id.includes("/tc:")) keys.push(...cellKeys(id, `shape:${id.split("/")[0]}/`));
        else if (kinds.has("add") || kinds.has("delete") || kinds.has("shape")) keys.push(`shape:${id}`);
        else {
          if (kinds.has("text")) keys.push(`shape:${id}/txBody`, ...fmt(id, `shape:${id}/`), ...this.paraKeys(p, id, `shape:${id}/`));
          if (kinds.has("geom")) keys.push(`shape:${id}/xfrm`);
        }
      }
      return `${p}#p:spTree{${keys.join(",")}}`;
    });
  }

  /** Parts the save adds and removes, for ooxml-roundtrip --add / --remove. */
  declaredParts(): { added: string[]; removed: string[]; pasted: string[]; copies: [string, string][] } {
    const added = this.pkg.addedParts;
    // A copy of a part that is itself added (a duplicate of a duplicate) is not a copy of an original part.
    // ... and a copy edited since (text typed on the duplicate) is no longer declared one: the added-part rules check it.
    // Review 14, finding 1: a copy stays declared one when it is edited later: its edits are declared on it, and the
    // edits its source had when it was copied came with it (applyChangeSet), so the harness compares it with the source.
    const copies = [...this.copies].filter(([n, c]) => added.includes(n) && !added.includes(c.src)).map(([n, c]) => [n, c.src] as [string, string]);
    return { added, removed: this.pkg.removedParts, pasted: added.filter((n) => this.pastedSlides.has(n)), copies };
  }

  async partText(part: string): Promise<string> {
    await this.queue;
    return this.pkg.readText(part);
  }

  async save(): Promise<Uint8Array> {
    await this.flushNudge();
    await this.queue;
    return this.pkg.save();
  }

  // ---------- sessions ----------

  private async onPointerDown(e: PointerEvent): Promise<void> {
    const s = this.session;
    if (s && s.overlay.el.contains(e.target as Node)) return;
    if (this.selected?.frame.el.contains(e.target as Node)) return; // the frame handles it
    const was = this.selected;
    this.clearSelection();
    if (s) await this.endSession();
    else this.switching++; // a Tab to the next cell still running stops
    const rect = this.host.canvas.getBoundingClientRect();
    const scale = this.host.cssWidth / this.host.pres.slideWidth;
    const point = { x: (e.clientX - rect.left) / scale, y: (e.clientY - rect.top) / scale };
    if (point.x < 0 || point.y < 0 || point.x > this.host.pres.slideWidth || point.y > this.host.pres.slideHeight) return;
    let ctx = await this.host.pres.getElementContextAt(this.host.slide, point);
    if (!ctx) {
      ctx = await this.overflowTextAt(point);
      // A second click on the overflowing text of the selected shape edits it, as a click in its frame does.
      if (ctx && was && was.slide === this.host.slide && was.shapeId === ctx.shapeId && was.tag === "p:sp") {
        e.preventDefault();
        await this.select(ctx.shapeId, ctx.bounds);
        await this.editSelected({ x: e.clientX, y: e.clientY });
        return;
      }
    }
    // A table on the slide: a click goes straight into the cell under it (no frame selection).
    if (ctx?.origin === "slide" && ctx.elementType === "table") {
      e.preventDefault();
      await this.editCellAt(point, ctx.bounds, { x: e.clientX, y: e.clientY });
      return;
    }
    // A picture has no shapeId from the viewer: it is the slide's own p:pic drawn at those bounds.
    if (ctx?.origin === "slide" && ctx.elementType === "picture") {
      const part = this.parts[this.host.slide];
      const id = part ? picAt(indexXml(await this.pkg.readText(part)), ctx.bounds) : null;
      if (id) {
        e.preventDefault();
        await this.select(id, ctx.bounds);
      }
      return;
    }
    // v1: only shapes drawn from the slide itself, with an id to find them in the XML.
    if (!ctx || ctx.origin !== "slide" || ctx.elementType !== "shape" || !ctx.shapeId) return;
    e.preventDefault();
    await this.select(ctx.shapeId, ctx.bounds);
  }

  /**
   * Text drawn outside its shape's box (a bottom-anchored body that overflows upward: POI
   * ae.ac.uaeu…GeomLec1.pptx) is not under the viewer's hit test, which uses the box. PowerPoint selects
   * the shape on a click on its text, so a click on a slide shape's drawn text line selects that shape.
   */
  private async overflowTextAt(point: { x: number; y: number }): Promise<PptxElementContext | null> {
    const k = this.scale;
    const x = point.x * k, y = point.y * k;
    const runs = await this.host.pres.collectSlideRuns(this.host.slide, this.host.cssWidth);
    const r = runs.find((r) => {
      const rx = r.shapeX + r.inShapeX, ry = r.shapeY + r.inShapeY;
      return r.shapeId && !r.tableCell && x >= rx && x <= rx + r.w && y >= ry && y <= ry + r.h;
    });
    if (!r) return null;
    const els = await this.host.pres.collectSlideElements(this.host.slide);
    return els.find((e) => e.shapeId === r.shapeId && e.origin === "slide" && e.elementType === "shape") ?? null;
  }

  // ---------- selection ----------

  private async select(shapeId: string, bounds: Bounds): Promise<void> {
    await this.queue;
    const slide = this.host.slide;
    const part = this.parts[slide];
    if (!part) return;
    const idx = indexXml(await this.pkg.readText(part));
    const el = findDrawable(idx, shapeId);
    if (!el) return;
    // A late reselect (after Escape or an undo) must not land on an edit session opened
    // meanwhile: the frame would take the keys and Escape would reach neither.
    if (this.session) return;
    this.clearSelection();
    const g = readGeometry(idx, el);
    const movable = !!g && !g.refuse;
    const rotation = bounds.rotation || 0;
    const scale = this.scale;
    const sel: Selected = {
      slide, part, shapeId, tag: el.name, rotation, movable, pending: null, timer: null,
      abs: { x: bounds.x, y: bounds.y, cx: bounds.width, cy: bounds.height },
      frame: new SelectionFrame(this.host.stage, { left: bounds.x * scale, top: bounds.y * scale, width: bounds.width * scale, height: bounds.height * scale }, {
        rotation,
        movable,
        // shortcut: no resize for rotated shapes (handles would need the rotated frame); move works.
        resizable: movable && rotation === 0,
        note: g?.refuse ? `Can't move: ${g.refuse}` : !g ? "Can't move: no p:spPr" : undefined,
        onMove: (dx, dy) => void this.commitGeometry(sel, { ...sel.abs, x: sel.abs.x + dx / scale, y: sel.abs.y + dy / scale }),
        onResize: (dir, dx, dy) => void this.commitGeometry(sel, resizeBox(sel.abs, dir, dx / scale, dy / scale)),
        onClick: (x, y) => void this.editSelected({ x, y }),
      }),
    };
    this.selected = sel;
    this.selectSeq++;
    // Keys go to the stage while a shape is selected (arrows, Delete, Enter, Escape).
    if (this.host.stage.tabIndex < 0) this.host.stage.tabIndex = -1;
    this.host.stage.style.outline = "none";
    this.host.stage.focus({ preventScroll: true });
    this.notice = g?.refuse ? `This shape can't be moved: ${g.refuse}.` : null;
    this.emit();
  }

  clearSelection(): void {
    const s = this.selected;
    if (!s) return;
    if (s.timer) clearTimeout(s.timer);
    if (s.pending) void this.commitGeometry(s, s.pending);
    s.frame.destroy();
    this.selected = null;
    this.emit();
  }

  private get scale(): number {
    return this.host.cssWidth / this.host.pres.slideWidth;
  }

  /** Select a shape by id on the current slide, if the viewer still draws it. */
  private async reselect(shapeId: string): Promise<void> {
    const els = await this.host.pres.collectSlideElements(this.host.slide);
    let ctx = els.find((c) => c.shapeId === shapeId && c.origin === "slide");
    if (!ctx) {
      // A picture: the drawn picture whose bounds are this p:pic's.
      const part = this.parts[this.host.slide];
      const idx = part ? indexXml(await this.pkg.readText(part)) : null;
      ctx = idx ? els.filter((c) => c.origin === "slide" && c.elementType === "picture" && picAt(idx, c.bounds) === shapeId).pop() : undefined;
    }
    if (ctx) await this.select(shapeId, ctx.bounds);
  }

  private async editSelected(click?: { x: number; y: number }): Promise<void> {
    const s = this.selected;
    if (!s || s.tag !== "p:sp") return;
    const bounds = { x: s.abs.x, y: s.abs.y, width: s.abs.cx, height: s.abs.cy, rotation: s.rotation };
    this.clearSelection();
    await this.beginSession(s.shapeId, bounds, click);
  }

  private async commitGeometry(sel: Selected, abs: Box): Promise<void> {
    sel.pending = null;
    await this.queue;
    const before = await this.pkg.readText(sel.part);
    const idx = indexXml(before);
    const el = findDrawable(idx, sel.shapeId);
    const g = el ? readGeometry(idx, el) : null;
    if (!el || !g || g.refuse) return;
    const after = writeGeometry(before, g, toLocal(g, sel.abs, abs));
    await this.commit(sel.part, sel.slide, sel.shapeId, "geom", before, after);
    if (this.selected === sel) {
      sel.frame.destroy();
      this.selected = null;
    }
    await this.refresh();
    await this.reselect(sel.shapeId);
  }

  private nudge(dx: number, dy: number): void {
    const s = this.selected;
    if (!s || !s.movable) return;
    const b = s.pending ?? s.abs;
    s.pending = { ...b, x: b.x + dx, y: b.y + dy };
    const k = this.scale;
    s.frame.place({ left: s.pending.x * k, top: s.pending.y * k, width: s.pending.cx * k, height: s.pending.cy * k });
    if (s.timer) clearTimeout(s.timer);
    // One write (and one undo step) per burst of key presses.
    s.timer = setTimeout(() => {
      s.timer = null;
      if (s.pending) void this.commitGeometry(s, s.pending);
    }, 350);
  }

  /** Insert an empty text box in the middle of the current slide and start typing in it. */
  async addTextBox(): Promise<void> {
    this.clearSelection();
    await this.endSession();
    await this.queue;
    const slide = this.host.slide;
    const part = this.parts[slide];
    if (!part) return;
    const before = await this.pkg.readText(part);
    const idx = indexXml(before);
    const id = nextShapeId(idx);
    const W = this.host.pres.slideWidth, H = this.host.pres.slideHeight;
    const box = { cx: Math.round(W * 0.4), cy: 369332 }; // one line of 18 pt, as PowerPoint sizes a new box
    const after = insertShape(before, idx, textBoxXml(id, { x: Math.round((W - box.cx) / 2), y: Math.round((H - box.cy) / 2), ...box }));
    await this.commit(part, slide, String(id), "add", before, after);
    await this.refresh();
    const ctx = (await this.host.pres.collectSlideElements(slide)).find((c) => c.shapeId === String(id));
    if (ctx) await this.beginSession(String(id), ctx.bounds);
  }

  /** Delete the selected shape (with its children, for a group child that is a group). */
  async deleteSelected(): Promise<void> {
    const s = this.selected;
    if (!s) return;
    if (s.timer) clearTimeout(s.timer);
    s.pending = null;
    await this.queue;
    const before = await this.pkg.readText(s.part);
    const idx = indexXml(before);
    const el = findDrawable(idx, s.shapeId);
    if (!el) return;
    // References from outside the deleted subtree would dangle; PowerPoint may then offer repair.
    const outside = indexXml(before.slice(0, el.start) + before.slice(el.end));
    const refs = idsIn(idx, el).flatMap((id) => referencesTo(outside, id));
    if (refs.length) {
      this.notice = `Not deleted: ${[...new Set(refs)].join(" and ")} on this slide uses this shape.`;
      this.emit();
      return;
    }
    s.frame.destroy();
    this.selected = null;
    await this.commit(s.part, s.slide, s.shapeId, "delete", before, removeShape(before, el));
    await this.refresh();
    this.emit();
  }

  /** Write a non-typing change: part text, history entry, declared-edit bookkeeping. */
  private async commit(part: string, slide: number, shapeId: string, kind: EditKind, before: string, after: string): Promise<void> {
    if (before === after) return;
    if (!this.originals.has(part)) this.originals.set(part, before);
    this.record(part, shapeId, kind);
    this.notice = null;
    const zero = { p: 0, o: 0 };
    this.history.push({ part, slide, shapeId, before, after, selBefore: zero, selAfter: zero, kind: "other", at: Date.now() });
    await setPartText(this.pkg, part, before, after);
    this.emit();
  }

  /**
   * Give a freshly parsed body the paragraph keys of earlier edits to the shape.
   * The first time, the session base is the original text, so key = position.
   */
  private adoptOps(part: string, shapeId: string, body: Body): void {
    const st = this.paraOps.get(`${part}#${shapeId}`);
    if (!st) return;
    if (st.keys.length === body.paras.length) body.paras.forEach((p, i) => (p.key = st.keys[i]!));
    else {
      // shortcut: should not happen (the text came from our own edits); declare every original paragraph touched.
      body.paras.forEach((p) => (p.key = null));
      st.keys.forEach((k) => k !== null && body.touched.add(k));
    }
    for (const k of st.touched) body.touched.add(k);
  }

  /** Paragraph keys of a shape's text edits: `p:<n>` per original paragraph touched, `p:+<k>` for new ones. */
  private paraKeys(part: string, shapeId: string, prefix = ""): string[] {
    const st = this.paraOps.get(`${part}#${shapeId}`);
    if (!st) return [];
    const fresh = st.keys.filter((k) => k === null).length;
    return [...st.touched.map((n) => `${prefix}p:${n}`), ...(fresh ? [`${prefix}p:+${fresh}`] : [])];
  }

  /**
   * After undo/redo: a shape of `part` back to its original bytes leaves the
   * declaration (parked, with its paragraph op log); a parked shape that differs
   * again (redo) comes back.
   */
  private forgetRestored(part: string, text: string): void {
    const orig = this.originals.get(part);
    if (orig === undefined) return;
    const shapes = this.touched.get(part) ?? new Map<string, Set<EditKind>>();
    const parked = this.parked.get(part) ?? new Map<string, { kinds: Set<EditKind>; ops: ParaOps | undefined }>();
    const oi = indexXml(orig), ni = indexXml(text);
    const same = (id: string) => {
      const a = findEntry(oi, id), b = findEntry(ni, id);
      return (a ? orig.slice(a.start, a.end) : null) === (b ? text.slice(b.start, b.end) : null);
    };
    for (const [id, kinds] of [...shapes]) {
      if (!same(id)) continue;
      parked.set(id, { kinds, ops: this.paraOps.get(`${part}#${id}`) });
      shapes.delete(id);
      this.paraOps.delete(`${part}#${id}`);
    }
    for (const [id, p] of [...parked]) {
      if (same(id)) continue;
      shapes.set(id, p.kinds);
      if (p.ops && !this.paraOps.has(`${part}#${id}`)) this.paraOps.set(`${part}#${id}`, p.ops);
      parked.delete(id);
    }
    if (shapes.size) this.touched.set(part, shapes);
    else this.touched.delete(part);
    this.parked.set(part, parked);
  }

  private record(part: string, shapeId: string, kind: EditKind): void {
    let shapes = this.touched.get(part);
    if (!shapes) this.touched.set(part, (shapes = new Map()));
    let kinds = shapes.get(shapeId);
    if (!kinds) shapes.set(shapeId, (kinds = new Set()));
    kinds.add(kind);
  }

  private async beginSession(shapeId: string, bounds: { x: number; y: number; width: number; height: number; rotation: number }, click?: { x: number; y: number }, sel?: Pos): Promise<void> {
    await this.queue;
    const slide = this.host.slide;
    const part = this.parts[slide];
    if (!part) return;
    const text = await this.pkg.readText(part);
    const idx = indexXml(text);
    const sp = findShape(idx, shapeId);
    if (!sp) return;
    const runs = (await this.host.pres.collectSlideRuns(slide, this.host.cssWidth)).filter((r) => r.shapeId === shapeId);
    await this.open({ part, slide, text, idx, container: sp, shapeId, cell: null, bounds, runs, click, sel });
  }

  /** Edit the table cell under a slide point (EMU) of the table drawn at `bounds`. */
  private async editCellAt(point: { x: number; y: number }, bounds: Bounds, client: { x: number; y: number }): Promise<void> {
    await this.queue;
    const part = this.parts[this.host.slide];
    if (!part) return;
    const idx = indexXml(await this.pkg.readText(part));
    // The viewer gives a table no shape id: find its frame by where it is drawn (its
    // p:xfrm offset; a table drawn taller than its p:xfrm, rows grown, still starts there).
    const all = slideTables(idx);
    const at = all.filter((t) => Math.abs(t.x - bounds.x) < 2 && Math.abs(t.y - bounds.y) < 2);
    const table = at.length === 1 ? at[0] : undefined;
    if (!table) {
      this.notice = "This table's text can't be edited here.";
      this.emit();
      return;
    }
    const rows = await this.drawnRows(table);
    const ref = hitCell(table, rows, point);
    const cell = ref ? originOf(table, ref) : null;
    if (cell) await this.beginCellSession(table.id, cell, { client });
  }

  /** The table's rows as drawn (a row grows with its text), EMU. */
  private async drawnRows(table: Table): Promise<{ top: number; bottom: number }[]> {
    const k = this.scale;
    const drawn = new Map<number, { top: number; height: number }>();
    for (const r of await this.host.pres.collectSlideRuns(this.host.slide, this.host.cssWidth)) {
      if (r.shapeId !== table.id || !r.tableCell) continue;
      const cell = cellAt(table, { r: r.tableCell.row, c: r.tableCell.column });
      if (!cell || cell.rowSpan !== 1) continue;
      const d = drawn.get(cell.r), top = r.shapeY / k, height = r.shapeH / k;
      drawn.set(cell.r, { top: Math.min(d?.top ?? top, top), height: Math.max(d?.height ?? 0, height) });
    }
    return rowEdges(table, drawn);
  }

  private async beginCellSession(frameId: string, at: CellRef, opt: { client?: { x: number; y: number }; selectAll?: boolean; token?: number }): Promise<void> {
    const ref = { r: at.r, c: at.c };
    await this.queue;
    const slide = this.host.slide;
    const part = this.parts[slide];
    if (!part) return;
    const text = await this.pkg.readText(part);
    const idx = indexXml(text);
    const table = findTable(idx, frameId);
    const cell = table ? cellAt(table, ref) : null;
    if (!table || !cell || cell.el.selfClosing) {
      this.notice = "This table cell can't be edited.";
      this.emit();
      return;
    }
    const box = cellBox(table, await this.drawnRows(table), cell);
    const runs = (await this.host.pres.collectSlideRuns(slide, this.host.cssWidth)).filter((r) => r.shapeId === frameId && r.tableCell?.row === ref.r && r.tableCell.column === ref.c);
    const m = cellMargins(idx, cell);
    await this.open({
      part, slide, text, idx, container: cell.el, shapeId: `${frameId}/tc:${ref.r}:${ref.c}`, cell: { frameId, ref }, runs,
      bounds: { x: box.x, y: box.y, width: box.cx, height: box.cy, rotation: 0 },
      click: opt.client, insets: m, anchor: m.anchor, selectAll: opt.selectAll, token: opt.token,
    });
  }

  private async open(o: {
    part: string; slide: number; text: string; idx: XmlIndex; container: XmlElementSpan;
    shapeId: string; cell: Session["cell"]; bounds: Bounds; runs: PptxTextRunInfo[]; click?: { x: number; y: number }; sel?: Pos;
    insets?: { l: number; r: number; t: number; b: number }; anchor?: string; selectAll?: boolean; token?: number; notes?: HTMLElement;
  }): Promise<void> {
    const { part, slide, text, shapeId, bounds, runs, click, sel } = o;
    const body = parseBody(o.idx, o.container);
    this.adoptOps(part, shapeId, body);

    // Draw the deck with this text emptied, so only the edit box shows it (notes are not drawn on the slide).
    if (!o.notes) {
      const tmp = await openPackage(await this.pkg.save());
      await setPartText(tmp, part, text, emptiedText(text, body));
      await this.host.show(toArrayBuffer(await tmp.save()), { temporary: true });
    }
    if (o.token !== undefined && o.token !== this.switching) return; // cancelled meanwhile; the caller redraws

    const scale = this.host.cssWidth / this.host.pres.slideWidth;
    const overlay = new Overlay(o.notes ?? this.host.stage, {
      left: bounds.x * scale,
      top: bounds.y * scale,
      width: bounds.width * scale,
      height: bounds.height * scale,
      rotation: bounds.rotation,
      scale,
      font: runs[0]?.font ? fontFamilyOf(runs[0].font) : undefined,
      fontPx: runs[0]?.fontSize,
      fontWeight: runs[0] && /\bbold\b/.test(fontHead(runs[0].font)) ? "bold" : undefined,
      fontStyle: runs[0] && /\bitalic\b/.test(fontHead(runs[0].font)) ? "italic" : undefined,
      // Only for left-aligned first lines: there the first run's x is the text inset.
      textLeft: runs.length && isLeft(body) ? Math.min(...runs.map((r) => r.inShapeX)) : undefined,
      textTop: runs.length && !/^(ctr|b)$/.test(o.anchor ?? /anchor="(\w+)"/.exec(body.bodyPr)?.[1] ?? "t") ? Math.max(0, Math.min(...runs.map((r) => r.inShapeY))) : undefined,
      insets: o.insets,
      anchor: o.anchor,
      label: o.cell ? `Table cell, row ${o.cell.ref.r + 1}, column ${o.cell.ref.c + 1}` : o.notes ? "Speaker notes" : undefined,
    });
    if (o.notes) overlay.el.classList.add("ooxml-notes-box");
    this.session = { notes: o.notes, part, slide, shapeId, cell: o.cell, hadTxBody: body.insertTxBodyAt === null, base: text, current: text, body, overlay, composing: null, preedit: "", caret: { p: 0, o: 0 } };
    overlay.render(body);
    this.wire(overlay);
    overlay.el.focus();
    const caret = click ? caretFromPoint(click.x, click.y) : null;
    if (sel) overlay.setSelection(sel);
    else if (o.selectAll) overlay.setSelection({ p: 0, o: 0 }, endOf(body));
    else if (caret && overlay.el.contains(caret.node)) overlay.setSelection(overlay.posFromDom(caret.node, caret.offset));
    else overlay.setSelection(endOf(body));
    this.emit();
  }

  async endSession(): Promise<void> {
    this.switching++;
    const s = this.session;
    if (!s) return;
    // Leaving mid-composition (click away, slide change, save): keep the preedit,
    // as a browser does when an input loses focus.
    if (s.composing && s.preedit) this.commitComposition(s, s.preedit, { render: false });
    s.composing = null;
    this.session = null;
    s.overlay.destroy();
    await this.refresh();
    if (s.notes) await this.showNotes();
    this.emit();
  }

  private async refresh(): Promise<void> {
    await this.queue;
    await this.host.show(toArrayBuffer(await this.pkg.save()));
  }

  // ---------- input ----------

  private wire(ov: Overlay): void {
    ov.el.addEventListener("beforeinput", (e) => this.onBeforeInput(e));
    ov.el.addEventListener("compositionstart", () => {
      const s = this.session;
      if (!s) return;
      // Nothing is committed while composing; the browser shows the preedit.
      s.composing = ov.getSelection() ?? { a: endOf(s.body), b: endOf(s.body) };
      s.preedit = "";
      this.emit();
    });
    ov.el.addEventListener("compositionupdate", (e) => {
      if (this.session) this.session.preedit = e.data ?? "";
    });
    ov.el.addEventListener("compositionend", (e) => {
      const s = this.session;
      if (!s || !s.composing) return;
      // Commit now, so closing the box right after cannot lose the text; only the
      // re-render waits until the browser has finished its own composition DOM work.
      const r = s.composing, data = e.data ?? "";
      this.commitComposition(s, data, { render: false });
      setTimeout(() => {
        if (this.session === s) {
          s.overlay.render(s.body);
          if (data) s.overlay.setSelection(s.caret);
          else s.overlay.setSelection(r.a, r.b);
        }
      }, 0);
    });
    ov.el.addEventListener("keydown", (e) => {
      // Tab stays in the box (review 3, finding 11a): it types a tab character, as
      // PowerPoint does inside a line; Shift+Tab does nothing. While composing the
      // input method owns the key, but focus must still not leave the box.
      if (e.key === "Tab" && !e.ctrlKey && !e.metaKey && !e.altKey) {
        e.preventDefault();
        const s = this.session;
        if (!s || e.isComposing || s.composing) return;
        // In a table cell, Tab and Shift+Tab go to the next and previous cell, with its text
        // selected, as in PowerPoint. shortcut: Tab in the last cell does nothing (PowerPoint adds a row).
        if (s.cell) {
          void this.stepToCell(s, e.shiftKey ? -1 : 1);
          return;
        }
        if (e.shiftKey) return;
        const sel = s.overlay.getSelection() ?? { a: endOf(s.body), b: endOf(s.body) };
        const [a, b] = comparePos(sel.a, sel.b) <= 0 ? [sel.a, sel.b] : [sel.b, sel.a];
        this.apply("type", a, () => replaceText(s.body, a, b, "\t"));
        return;
      }
      // Esc while composing belongs to the input method (cancel the candidates).
      if (e.key === "Escape" && (e.isComposing || this.session?.composing)) return;
      if (e.key === "Escape") {
        e.preventDefault();
        // Escape while Tab is opening the next cell: close that cell once it is open, with
        // the text typed meanwhile in it (review 6 sweep: Tab, type, Escape lost the text).
        if (this.typeAhead) return void (this.escapeAfterSwitch = true);
        const id = this.session?.cell || this.session?.notes ? undefined : this.session?.shapeId;
        void this.endSession().then(() => (id ? this.reselect(id) : undefined));
      }
    });
  }

  private onBeforeInput(e: InputEvent): void {
    const s = this.session;
    if (this.typeAhead) {
      e.preventDefault();
      if (e.inputType === "insertText" && e.data) this.typeAhead.push(e.data);
      return;
    }
    if (!s) return;
    const t = e.inputType;
    if (t === "insertCompositionText" || t === "deleteCompositionText") return; // not cancelable; handled at compositionend
    e.preventDefault();
    if (s.composing || t === "insertFromComposition") return;
    const sel = s.overlay.getSelection() ?? { a: endOf(s.body), b: endOf(s.body) };
    const [a, b] = comparePos(sel.a, sel.b) <= 0 ? [sel.a, sel.b] : [sel.b, sel.a];
    const target = e.getTargetRanges?.()[0];
    switch (t) {
      case "insertText":
      case "insertReplacementText":
      case "insertFromPaste":
      case "insertFromDrop": {
        const text = e.data ?? e.dataTransfer?.getData("text/plain") ?? "";
        if (!text && t === "insertText") return; // an empty insert (after a cancelled composition) deletes nothing
        this.apply(t === "insertText" ? "type" : "other", a, () => replaceText(s.body, a, b, text));
        return;
      }
      case "insertParagraph":
        this.apply("other", a, () => splitParagraph(s.body, deleteRange(s.body, a, b)));
        return;
      case "insertLineBreak":
        this.apply("other", a, () => insertLineBreak(s.body, deleteRange(s.body, a, b)));
        return;
      case "historyUndo":
        void this.undo();
        return;
      case "historyRedo":
        void this.redo();
        return;
    }
    if (t.startsWith("delete")) {
      let r = { a, b };
      if (target && !target.collapsed) {
        const m = s.overlay.rangeToModel(target);
        r = comparePos(m.a, m.b) <= 0 ? m : { a: m.b, b: m.a };
      } else if (comparePos(a, b) === 0) {
        const back = t.includes("Backward");
        const len = paraLength(s.body.paras[a.p]!);
        if (back) r = { a: a.o > 0 ? { p: a.p, o: a.o - 1 } : a.p > 0 ? { p: a.p - 1, o: paraLength(s.body.paras[a.p - 1]!) } : a, b: a };
        else r = { a, b: a.o < len ? { p: a.p, o: a.o + 1 } : a.p < s.body.paras.length - 1 ? { p: a.p + 1, o: 0 } : a };
      }
      if (comparePos(r.a, r.b) === 0) return;
      this.apply("other", a, () => deleteRange(s.body, r.a, r.b));
    }
    // Ctrl/Cmd+B, I, U in the box: toggle on the selection, from its first run.
    if (t === "formatBold" || t === "formatItalic" || t === "formatUnderline") {
      const k = t === "formatBold" ? "b" : t === "formatItalic" ? "i" : "u";
      void this.formatState().then((st) => this.format({ kind: k, on: !st[k] }));
    }
  }

  /** Change the model, show it, and queue the part write and the history entry. */
  /** Write a committed composition (one undo step). */
  private commitComposition(s: Session, text: string, opt: { render: boolean }): void {
    const r = s.composing!;
    s.composing = null;
    s.preedit = "";
    // A cancelled composition changes nothing: the selection it replaced comes back (review 4, finding 11).
    if (!text) {
      if (opt.render) s.overlay.render(s.body);
      s.overlay.setSelection(r.a, r.b);
      return;
    }
    this.apply("other", r.a, () => replaceText(s.body, r.a, r.b, text), opt);
  }

  private apply(kind: "type" | "other", selBefore: Pos, op: () => Pos, opt: { render: boolean } = { render: true }): void {
    const s = this.session;
    if (!s) return;
    const texts = () => s.body.paras.map((p) => p.items.map((it) => (it.kind === "r" ? it.text : "\u0001")).join(""));
    const textsBefore = texts();
    const pos = op();
    // Review 14, finding 3: the formatted selections move with the text edited after the format.
    const fk = `${s.part}#${s.shapeId}`, ranges = this.fmtRanges.get(fk);
    if (ranges) this.fmtRanges.set(fk, remapRanges(ranges, textsBefore, texts(), selBefore));
    s.caret = pos;
    const before = s.current;
    const after = applyBody(s.base, s.body);
    s.current = after;
    if (opt.render) {
      s.overlay.render(s.body);
      s.overlay.setSelection(pos);
    }
    if (after === before) return;
    if (!this.originals.has(s.part)) this.originals.set(s.part, before);
    this.mark(s);
    const key = `${s.part}#${s.shapeId}`;
    const ops = { key, before: this.paraOps.get(key), after: { keys: s.body.paras.map((p) => p.key), touched: [...s.body.touched].sort((a, b) => a - b) } };
    this.paraOps.set(key, ops.after);
    this.history.push({ part: s.part, slide: s.slide, shapeId: s.shapeId, before, after, selBefore, selAfter: pos, kind, at: Date.now(), ops });
    this.enqueue(() => setPartText(this.pkg, s.part, before, after));
  }

  private mark(s: Session): void {
    this.record(s.part, s.shapeId, "text");
    if (!s.hadTxBody) (s.cell ? this.cellNoTx.add(`${s.part}#${s.shapeId}`) : this.txBodyLess.add(s.part));
  }

  private async stepToCell(s: Session, dir: 1 | -1): Promise<void> {
    if (!s.cell || this.session !== s || this.typeAhead) return;
    const c = s as Session & { cell: NonNullable<Session["cell"]> };
    // From the Tab on, typed text and Escape wait for the next cell (review 6 sweep: Tab,
    // type, Escape lost the text): text goes to typeAhead, Escape closes once it is open.
    this.typeAhead = [];
    this.switchFrom = s;
    try {
      await this.switchCell(c, dir);
    } finally {
      // An error part-way must not leave typing captured.
      this.typeAhead = null;
      this.switchFrom = null;
      this.escapeAfterSwitch = false;
    }
  }

  private async switchCell(s: Session & { cell: NonNullable<Session["cell"]> }, dir: 1 | -1): Promise<void> {
    const token = ++this.switching;
    await this.queue;
    const table = findTable(indexXml(await this.pkg.readText(s.part)), s.cell.frameId);
    const next = table ? stepCell(table, s.cell.ref, dir) : null;
    let ns: Session | null = s;
    if (next && this.session === s && token === this.switching) {
      // No full redraw between the cells: the next cell's own redraw follows. The old box
      // stays focused until the next one is open.
      this.session = null;
      try {
        await this.beginCellSession(s.cell.frameId, next, { selectAll: true, token });
      } finally {
        s.overlay.destroy();
      }
      ns = this.session as Session | null;
      if (!ns) await this.refresh();
    } else if (this.session !== s) ns = null;
    // shortcut: no next cell (Tab in the last one): the typed text stays in this cell.
    const typed = (this.typeAhead ?? []).join("");
    this.typeAhead = null;
    this.switchFrom = null;
    const close = this.escapeAfterSwitch;
    this.escapeAfterSwitch = false;
    if (ns && typed) {
      const sel = ns.overlay.getSelection() ?? { a: endOf(ns.body), b: endOf(ns.body) };
      const [a, b] = comparePos(sel.a, sel.b) <= 0 ? [sel.a, sel.b] : [sel.b, sel.a];
      this.apply("type", a, () => replaceText(ns!.body, a, b, typed));
    }
    if (close && this.session) await this.endSession();
    this.emit();
  }


  private enqueue(job: () => Promise<void>): void {
    this.queue = this.queue.then(job).finally(() => this.emit());
  }

  // ---------- undo / redo ----------

  private onKeyDown(e: KeyboardEvent): void {
    const mod = e.ctrlKey || e.metaKey;
    const sel = this.selected;
    if (sel && !this.session && !mod && !(e.target instanceof HTMLInputElement)) {
      const step = e.altKey ? NUDGE_FINE : NUDGE;
      const arrows: Record<string, [number, number]> = { ArrowLeft: [-step, 0], ArrowRight: [step, 0], ArrowUp: [0, -step], ArrowDown: [0, step] };
      const d = arrows[e.key];
      if (d) {
        e.preventDefault();
        this.nudge(d[0], d[1]);
        return;
      }
      if (e.key === "Delete" || e.key === "Backspace") {
        e.preventDefault();
        void this.deleteSelected();
        return;
      }
      if (e.key === "Enter" || e.key === "F2") {
        e.preventDefault();
        void this.editSelected();
        return;
      }
      if (e.key === "Escape") {
        e.preventDefault();
        this.clearSelection();
        return;
      }
    }
    if (!mod || e.altKey) return;
    const k = e.key.toLowerCase();
    // Ctrl/Cmd+D duplicates the selected shape (PowerPoint's shortcut).
    if (k === "d" && sel && !this.session && !(e.target instanceof HTMLInputElement)) {
      e.preventDefault();
      void this.duplicateSelected();
      return;
    }
    if (k === "z" && !e.shiftKey) {
      e.preventDefault();
      void this.undo();
    } else if ((k === "z" && e.shiftKey) || k === "y") {
      e.preventDefault();
      void this.redo();
    }
  }

  async undo(): Promise<void> {
    if (this.session?.composing) return;
    await this.flushNudge();
    const e = this.history.undo();
    if (e?.order) this.slideOrder = e.order.before;
    if (e?.changes) return this.restoreChanges(e.changes, "before", e.slide);
    if (e) await this.restore(e.part, e.slide, e.shapeId, e.after, e.before, e.selBefore, e.ops ? [e.ops.key, e.ops.before] : null);
  }

  async redo(): Promise<void> {
    if (this.session?.composing) return;
    await this.flushNudge();
    const e = this.history.redo();
    if (e?.order) this.slideOrder = e.order.after;
    if (e?.changes) return this.restoreChanges(e.changes, "after", e.showAfter ?? e.slide);
    if (e) await this.restore(e.part, e.slide, e.shapeId, e.before, e.after, e.selAfter, e.ops ? [e.ops.key, e.ops.after] : null);
  }

  private async restore(part: string, slide: number, shapeId: string, from: string, to: string, sel: Pos, ops: [string, ParaOps | undefined] | null): Promise<void> {
    const s = this.session;
    await this.queue;
    await setPartText(this.pkg, part, from, to);
    if (ops) (ops[1] ? this.paraOps.set(ops[0], ops[1]) : this.paraOps.delete(ops[0]));
    // shortcut: undo and redo do not move the formatted selections back; the shape's format is declared whole then.
    if (this.fmtRanges.get(`${part}#${shapeId}`)) this.fmtRanges.set(`${part}#${shapeId}`, null);
    this.forgetRestored(part, to);
    if (s && s.part === part && s.shapeId === shapeId) {
      // Same shape: rebuild the model from the restored text and keep editing.
      const idx = indexXml(to);
      const sp = findEntry(idx, shapeId);
      if (sp) {
        s.base = s.current = to;
        s.body = parseBody(idx, sp);
        this.adoptOps(part, shapeId, s.body);
        s.overlay.render(s.body);
        s.overlay.setSelection(clampPos(s.body, sel));
        this.emit();
        return;
      }
    }
    if (s) {
      this.session = null;
      s.overlay.destroy();
    }
    this.clearSelection();
    if (this.host.slide !== slide) await this.host.goTo(slide);
    await this.refresh();
    // Show what the undo changed: select that shape if it is (still / again) there (a notes edit: the notes panel).
    if (this.parts.includes(part)) await this.reselect(shapeId);
    await this.showNotes();
    this.emit();
  }

  private async flushNudge(): Promise<void> {
    const s = this.selected;
    if (s?.timer) {
      clearTimeout(s.timer);
      s.timer = null;
      if (s.pending) await this.commitGeometry(s, s.pending);
    }
  }
  // ---------- package actions (slides, pictures, paste): one history entry over several parts ----------

  /** Write a change set: every part's new value, its declarations, one undo step. */
  private async rIdOrder(): Promise<string[]> {
    return slideList(await this.pkg.readText(PRES), readRels(await this.pkg.readText(PRES_RELS), PRES)).map((e) => e.rId);
  }

  private async applyChangeSet(cs: ChangeSet, opts: { slideList?: boolean; select?: string; move?: [number, number] } = {}): Promise<void> {
    const orderBefore = opts.slideList ? (this.slideOrder ?? (await this.rIdOrder())) : null;
    const changes: { name: string; before: PartValue; after: PartValue }[] = [];
    for (const [name, after] of cs.parts) changes.push({ name, before: await this.pkg.get(name), after });
    for (const c of changes) await this.pkg.put(c.name, c.after);
    for (const [n, src] of cs.copies ?? []) {
      this.copies.set(n, { src, value: cs.parts.get(n) ?? null });
      // The copy is the source as the user had it: it carries the source's declared edits (review 14, finding 1).
      const shapes = this.touched.get(src);
      if (shapes) this.touched.set(n, new Map([...shapes].map(([id, k]) => [id, new Set(k)])));
      for (const m of [this.paraOps, this.fmtRanges] as Map<string, unknown>[])
        for (const [k, v] of [...m]) if (k.startsWith(`${src}#`)) m.set(`${n}#${k.slice(src.length + 1)}`, Array.isArray(v) ? [...v] : v);
      for (const set of [this.fmtShapes, this.cellNoTx]) for (const k of [...set]) if (k.startsWith(`${src}#`)) set.add(`${n}#${k.slice(src.length + 1)}`);
      if (this.txBodyLess.has(src)) this.txBodyLess.add(n);
    }
    for (const [part, d] of cs.decl) {
      const cur = this.structDecl.get(part);
      if (!cur) this.structDecl.set(part, { element: d.element, keys: new Set(d.keys) });
      else {
        if (d.element === "p:presentation") cur.element = d.element;
        for (const k of d.keys) cur.keys.add(k);
      }
    }
    const zero = { p: 0, o: 0 };
    let order: { before: string[] | null; after: string[] } | undefined;
    if (orderBefore) {
      const after = [...orderBefore];
      if (opts.move) after.splice(opts.move[1], 0, ...after.splice(opts.move[0], 1));
      order = { before: this.slideOrder, after: opts.move ? after : await this.rIdOrder() };
      this.slideOrder = order.after;
    }
    this.history.push({ part: PRES, slide: this.host.slide, shapeId: "", before: "", after: "", selBefore: zero, selAfter: zero, kind: "other", at: Date.now(), changes, showAfter: cs.show, order });
    this.notice = null;
    if (opts.slideList) this.slideSeq++;
    this.parts = await slideParts(this.pkg);
    await this.refresh();
    if (this.host.slide !== cs.show || opts.slideList) await this.host.goTo(Math.min(cs.show, this.parts.length - 1));
    if (opts.select) await this.reselect(opts.select);
    await this.showNotes();
    this.emit();
  }

  private async restoreChanges(changes: { name: string; before: PartValue; after: PartValue }[], side: "before" | "after", slide: number): Promise<void> {
    if (this.session) {
      const s = this.session;
      this.session = null;
      s.overlay.destroy();
    }
    this.clearSelection();
    await this.queue;
    const list = side === "before" ? [...changes].reverse() : changes;
    for (const c of list) await this.pkg.put(c.name, c[side]);
    const before = this.parts.join("\n");
    this.parts = await slideParts(this.pkg);
    if (this.parts.join("\n") !== before) this.slideSeq++;
    await this.refresh();
    await this.host.goTo(Math.max(0, Math.min(slide, this.parts.length - 1)));
    await this.showNotes();
    this.emit();
  }

  private refuse(why: string): void {
    this.notice = why;
    this.emit();
  }

  private async quiet(): Promise<void> {
    this.clearSelection();
    await this.endSession();
    await this.flushNudge();
    await this.queue;
  }

  /** The deck's layouts with their names, for a slide picker. */
  async layouts(): Promise<{ part: string; name: string }[]> {
    return layouts(this.pkg);
  }

  /** The layout of slide i (its slideLayout relationship). */
  private async layoutOf(i: number): Promise<string | null> {
    const part = this.parts[i];
    if (!part || !this.pkg.has(relsOf(part))) return null;
    return readRels(await this.pkg.readText(relsOf(part)), part).find((r) => r.type.endsWith("/slideLayout"))?.part ?? null;
  }

  /** New slide after the current one, from `layoutPart` (default: the current slide's layout). */
  async addSlide(layoutPart?: string): Promise<void> {
    await this.quiet();
    const layout = layoutPart ?? (await this.layoutOf(this.host.slide)) ?? (await layouts(this.pkg))[0]?.part;
    if (!layout) return this.refuse("This deck has no slide layout to add a slide from.");
    await this.applyChangeSet(await addSlide(this.pkg, this.host.slide, layout), { slideList: true });
  }

  async duplicateSlide(i = this.host.slide): Promise<void> {
    await this.quiet();
    const cs = await duplicateSlide(this.pkg, i);
    if (typeof cs === "string") return this.refuse(cs);
    await this.applyChangeSet(cs, { slideList: true });
  }

  async deleteSlide(i = this.host.slide): Promise<void> {
    await this.quiet();
    const cs = await deleteSlide(this.pkg, i);
    if (typeof cs === "string") return this.refuse(cs);
    await this.applyChangeSet(cs, { slideList: true });
  }

  /** Move slide `from` to position `to` (the thumbnail rail's drag). */
  async moveSlide(from: number, to: number): Promise<void> {
    await this.quiet();
    const cs = await moveSlide(this.pkg, from, to);
    if (cs === "") return;
    if (typeof cs === "string") return this.refuse(cs);
    await this.applyChangeSet(cs, { slideList: true, move: [from, to] });
  }

  // ---------- text format ----------

  /**
   * Bold, italic, underline, size, colour (runs) or alignment, bullets, line
   * spacing (paragraphs). In the edit box: the selection (a caret: its
   * paragraph); with a shape selected: all of its text.
   */
  async format(f: RunFormat | ParaFormat): Promise<void> {
    const isRun = f.kind === "b" || f.kind === "i" || f.kind === "u" || f.kind === "sz" || f.kind === "color";
    const run = (body: Body, a: Pos, b: Pos) => (isRun ? formatRuns(body, a, b, f as RunFormat) : formatParas(body, a, b, f as ParaFormat));
    const s = this.session;
    if (s) {
      if (s.composing) return;
      const sel = s.overlay.getSelection() ?? s.lastSel ?? { a: s.caret, b: s.caret };
      const [a, b] = comparePos(sel.a, sel.b) <= 0 ? [sel.a, sel.b] : [sel.b, sel.a];
      const fk = `${s.part}#${s.shapeId}`;
      if (!this.fmtShapes.has(fk)) this.fmtRanges.set(fk, []);
      this.fmtShapes.add(fk);
      const ranges = this.fmtRanges.get(fk);
      if (ranges && isRun) ranges.push(comparePos(a, b) === 0 ? `${a.p}.0-${a.p}.${Number.MAX_SAFE_INTEGER}` : `${a.p}.${a.o}-${b.p}.${b.o}`);
      this.apply("other", a, () => (run(s.body, a, b), b));
      s.overlay.el.focus();
      s.overlay.setSelection(a, b);
      return;
    }
    const sel = this.selected;
    if (!sel || sel.tag !== "p:sp") return this.refuse("Select a shape with text, or click into its text, to format it.");
    await this.flushNudge();
    await this.queue;
    const before = await this.pkg.readText(sel.part);
    const idx = indexXml(before);
    const sp = findShape(idx, sel.shapeId);
    if (!sp) return;
    const body = parseBody(idx, sp);
    if (body.insertTxBodyAt !== null) return this.refuse("This shape has no text to format.");
    this.adoptOps(sel.part, sel.shapeId, body);
    const [a, b] = wholeBody(body);
    run(body, a, b);
    const after = applyBody(before, body);
    if (after === before) return;
    if (!this.originals.has(sel.part)) this.originals.set(sel.part, before);
    this.record(sel.part, sel.shapeId, "text");
    const key = `${sel.part}#${sel.shapeId}`;
    this.fmtShapes.add(key);
    this.fmtRanges.set(key, null);
    const ops = { key, before: this.paraOps.get(key), after: { keys: body.paras.map((p) => p.key), touched: [...body.touched].sort((x, y) => x - y) } };
    this.paraOps.set(key, ops.after);
    const zero = { p: 0, o: 0 };
    this.history.push({ part: sel.part, slide: sel.slide, shapeId: sel.shapeId, before, after, selBefore: zero, selAfter: zero, kind: "other", at: Date.now(), ops });
    await setPartText(this.pkg, sel.part, before, after);
    const id = sel.shapeId;
    this.clearSelection();
    await this.refresh();
    await this.reselect(id);
    this.emit();
  }

  /** Is the run of the selection's first character (a caret: its paragraph's first run; or the selected shape's) bold / italic / underlined? */
  async formatState(): Promise<{ b: boolean; i: boolean; u: boolean }> {
    let rPr = "";
    const s = this.session;
    // The first run with text (an empty run keeps a format the formatting skips).
    const firstRun = (items: { kind: string; rPr?: string; text?: string }[]) => (items.find((it) => it.kind === "r" && it.text)?.rPr ?? items.find((it) => it.kind === "r")?.rPr ?? "");
    if (s) {
      const sel = s.overlay.getSelection();
      const at = sel ? (comparePos(sel.a, sel.b) <= 0 ? sel.a : sel.b) : s.caret;
      const items = s.body.paras[at.p]?.items ?? [];
      // A selection toggles from its own first character's run, not its paragraph's first run (the r17 input-path
      // property test: italic in the middle of a paragraph that starts italic turned italic off).
      let o = 0, hit: string | null = null;
      if (sel && comparePos(sel.a, sel.b) !== 0)
        for (const it of items) {
          const n = itemLength(it);
          if (it.kind === "r" && it.text && at.o < o + n) {
            hit = it.rPr ?? "";
            break;
          }
          o += n;
        }
      rPr = hit ?? firstRun(items);
    } else if (this.selected?.tag === "p:sp") {
      const idx = indexXml(await this.pkg.readText(this.selected.part));
      const sp = findShape(idx, this.selected.shapeId);
      rPr = sp ? firstRun(parseBody(idx, sp).paras.flatMap((p) => p.items)) : "";
    }
    const tag = /^<a:rPr\b[^>]*/.exec(rPr)?.[0] ?? "";
    const on = (k: string) => / (?:1|true)$/.test(` ${tag.match(new RegExp(` ${k}="([^"]*)"`))?.[1] ?? ""}`);
    return { b: on("b"), i: on("i"), u: /\su="(?!none)[^"]+"/.test(rPr) };
  }

  // ---------- shapes ----------

  /** Insert a basic shape in the middle of the slide and select it. */
  async addShape(kind: BasicShape, colors = { fill: "4472C4", line: "2F528F" }): Promise<void> {
    await this.quiet();
    const slide = this.host.slide, part = this.parts[slide];
    if (!part) return;
    const before = await this.pkg.readText(part);
    const idx = indexXml(before);
    const id = nextShapeId(idx);
    const W = this.host.pres.slideWidth, H = this.host.pres.slideHeight;
    const line = kind === "line" || kind === "arrow";
    const box = { cx: Math.round(W * 0.2), cy: line ? 0 : Math.round(H * 0.2) };
    const after = insertShape(before, idx, basicShapeXml(kind, id, { x: Math.round((W - box.cx) / 2), y: Math.round((H - box.cy) / 2), ...box }, colors));
    await this.commit(part, slide, String(id), "add", before, after);
    await this.refresh();
    await this.reselect(String(id));
  }

  /** Change the selected shape: one whole-shape write (declared shape:<id>), then reselect it. */
  private async changeSelected(fn: (text: string, id: string) => string): Promise<void> {
    const s = this.selected;
    if (!s) return this.refuse("Select a shape first.");
    await this.flushNudge();
    await this.queue;
    const before = await this.pkg.readText(s.part);
    const after = fn(before, s.shapeId);
    if (after === before) return;
    this.clearSelection();
    await this.commit(s.part, s.slide, s.shapeId, "shape", before, after);
    await this.refresh();
    await this.reselect(s.shapeId);
  }

  async setColor(which: "fill" | "line", rgb: string): Promise<void> {
    await this.changeSelected((t, id) => setShapeColor(t, id, which, rgb.replace(/^#/, "").toUpperCase()));
  }

  async zOrder(to: "front" | "back"): Promise<void> {
    await this.changeSelected((t, id) => reorder(t, id, to));
  }

  async setAltText(descr: string): Promise<void> {
    await this.changeSelected((t, id) => setAltText(t, id, descr));
  }

  async altText(): Promise<string | null> {
    const s = this.selected;
    if (!s) return null;
    const idx = indexXml(await this.pkg.readText(s.part));
    const el = findObject(idx, s.shapeId);
    const c = el ? idx.elements.find((e) => e.name === "p:cNvPr" && e.parent === idx.children(el)[0]?.index) : undefined;
    return c?.attributes.descr ?? "";
  }

  /** Duplicate the selected shape, 0.1 inch down and right. */
  async duplicateSelected(): Promise<void> {
    const s = this.selected;
    if (!s) return this.refuse("Select a shape first.");
    await this.flushNudge();
    await this.queue;
    const before = await this.pkg.readText(s.part);
    const idx = indexXml(before);
    const el = findObject(idx, s.shapeId);
    if (!el) return;
    const { xml, ids } = copyWithNewIds(before.slice(el.start, el.end), nextShapeId(idx), NUDGE, NUDGE);
    // Right after the original, as PowerPoint puts a duplicate (above it in z-order).
    const after = before.slice(0, el.end) + xml + before.slice(el.end);
    this.clearSelection();
    await this.commit(s.part, s.slide, ids[0]!, "add", before, after);
    await this.refresh();
    await this.reselect(ids[0]!);
  }

  // ---------- pictures ----------

  /** Insert a PNG, JPEG or GIF on the current slide, fitted into 60 % of it, and select it. */
  async insertImage(data: Uint8Array, descr = ""): Promise<void> {
    await this.quiet();
    const size = imageSize(data);
    if (!size || !size.w || !size.h) return this.refuse("Only PNG, JPEG and GIF pictures can be inserted.");
    const slide = this.host.slide, part = this.parts[slide];
    if (!part) return;
    const W = this.host.pres.slideWidth, H = this.host.pres.slideHeight;
    // 96 px per inch; shrink to fit 60 % of the slide, never enlarge.
    let cx = size.w * 9525, cy = size.h * 9525;
    const k = Math.min(1, (W * 0.6) / cx, (H * 0.6) / cy);
    cx = Math.round(cx * k);
    cy = Math.round(cy * k);
    const w = new Work(this.pkg, slide);
    const media = await addMedia(w, data, size.ext, size.type);
    const relsName = relsOf(part);
    const rels = this.pkg.has(relsName) ? await this.pkg.readText(relsName) : null;
    const r = addRel(rels, part, relBase(readRels(rels ?? "", part)) + "image", relative(part, media));
    w.set(relsName, r.text);
    if (rels !== null) declare(w.cs, relsName, "Relationships", `rel:${r.id}`);
    const text = await this.pkg.readText(part);
    const idx = indexXml(text);
    const id = nextShapeId(idx);
    w.set(part, insertShape(text, idx, pictureXml(id, r.id, { x: Math.round((W - cx) / 2), y: Math.round((H - cy) / 2), cx, cy }, descr)));
    this.record(part, String(id), "add");
    await this.applyChangeSet(w.cs, { select: String(id) });
  }

  // ---------- speaker notes ----------

  /** Show the current slide's notes text in the host's notes panel; a click there edits it. */
  async showNotes(): Promise<void> {
    const el = this.host.notes;
    if (!el || this.session?.notes) return;
    const part = this.parts[this.host.slide];
    const np = part ? await notesPartOf(this.pkg, part) : null;
    el.replaceChildren();
    el.dataset.part = np ?? "";
    const view = document.createElement("div");
    view.className = "ooxml-notes-text";
    Object.assign(view.style, { whiteSpace: "pre-wrap", minHeight: "3em", cursor: np ? "text" : "default" });
    if (!np) view.textContent = "This slide has no notes page.";
    else {
      const idx = indexXml(await this.pkg.readText(np));
      const b = notesBody(idx);
      view.textContent = b ? plainText(parseBody(idx, b.sp)) || "Click to add notes" : "This notes page has no notes text box.";
      if (b)
        view.addEventListener("pointerdown", (e) => {
          e.preventDefault();
          void this.editNotes();
        });
    }
    el.appendChild(view);
  }

  /** Edit the current slide's speaker notes in the notes panel (same typing, IME and undo rules as a shape). */
  async editNotes(): Promise<void> {
    const el = this.host.notes;
    if (!el) return;
    await this.quiet();
    const slide = this.host.slide, part = this.parts[slide];
    const np = part ? await notesPartOf(this.pkg, part) : null;
    if (!np) return this.refuse("This slide has no notes page.");
    const text = await this.pkg.readText(np);
    const idx = indexXml(text);
    const b = notesBody(idx);
    if (!b) return this.refuse("This notes page has no notes text box.");
    el.replaceChildren();
    const w = el.clientWidth || this.host.cssWidth;
    await this.open({ part: np, slide, text, idx, container: b.sp, shapeId: b.id, cell: null, runs: [], notes: el, bounds: { x: 0, y: 0, width: w / this.scale, height: 80 / this.scale, rotation: 0 } });
  }

  // ---------- copy, cut, paste ----------

  /**
   * Clipboard events on the page: shapes (a shape selected) or slides (a thumbnail focused).
   * The system clipboard must be written while the event runs, and reading the parts is
   * async, so copy writes a marker (text/plain) at once and the clip itself is kept in this
   * page (decks opened here, one after another, paste it); paste waits for a copy still
   * reading. An image file on the clipboard (a screenshot) is pasted as a picture unless our
   * marker is newer. shortcut: no clip through the system clipboard to another tab (clipData()/paste(data) is the seam).
   */
  async onClipboard(e: ClipboardEvent, kind: "copy" | "cut" | "paste"): Promise<void> {
    if (this.session || e.target instanceof HTMLInputElement || e.target instanceof HTMLTextAreaElement) return;
    const slideFocus = this.host.focusedSlide?.() ?? null;
    if (kind === "paste") {
      e.preventDefault();
      const file = [...(e.clipboardData?.files ?? [])].find((f) => /^image\/(png|jpeg|gif)$/.test(f.type));
      const text = e.clipboardData?.getData("text/plain") ?? "";
      const bytes = file && !text.startsWith(CLIP_MARK) ? new Uint8Array(await file.arrayBuffer()) : null;
      await clipPending;
      return bytes ? this.insertImage(bytes) : this.paste();
    }
    if (slideFocus === null && !this.selected) return;
    e.preventDefault();
    e.clipboardData?.setData("text/plain", `${CLIP_MARK} ${slideFocus !== null ? "slide" : "shape"}]`);
    clipPending = (async () => {
      const c = slideFocus !== null ? await this.copySlideClip(slideFocus) : await this.copyShapeClip();
      if (typeof c === "string") return this.refuse(c);
      clip = c;
      if (kind === "cut") await (c.kind === "slide" ? this.deleteSlide(slideFocus!) : this.deleteSelected());
    })();
    await clipPending;
  }

  /** Copy without a clipboard event (toolbar, tests): the selected shape, else slide `slide`. */
  async copy(what: "shape" | "slide" = this.selected ? "shape" : "slide", slide = this.host.slide): Promise<void> {
    const c = what === "slide" ? await this.copySlideClip(slide) : await this.copyShapeClip();
    if (typeof c === "string") return this.refuse(c);
    clip = c;
  }

  /** The clip as the system clipboard carries it (tests: hand it to another page). */
  clipData(): string | null {
    return clip ? encodeClip(clip) : null;
  }

  private async copySlideClip(i: number): Promise<Clip | string> {
    await this.quiet();
    const c = await copySlide(this.pkg, i, this.deckId);
    return typeof c === "string" ? c : { kind: "slide", slide: c };
  }

  private async copyShapeClip(): Promise<Clip | string> {
    const s = this.selected;
    if (!s) return "Select a shape first.";
    await this.flushNudge();
    await this.queue;
    const text = await this.pkg.readText(s.part);
    const el = findObject(indexXml(text), s.shapeId);
    if (!el) return "This shape can't be copied.";
    const xml = text.slice(el.start, el.end);
    const rels = this.pkg.has(relsOf(s.part)) ? readRels(await this.pkg.readText(relsOf(s.part)), s.part) : [];
    const ct = await this.pkg.readText("[Content_Types].xml");
    const out: ShapeClip["rels"] = [];
    for (const id of relIdsIn(xml)) {
      const r = rels.find((x) => x.id === id);
      if (!r || !/\/(image|hyperlink)$/.test(r.type)) return `This shape can't be copied yet: it uses ${r ? r.type.slice(r.type.lastIndexOf("/") + 1) : `a missing relationship ${id}`}.`;
      if (r.external || !r.part) out.push({ id, type: r.type, target: r.target, external: true });
      else out.push({ id, type: r.type, target: r.target, external: false, part: r.part, data: await this.pkg.readPart(r.part), ext: r.part.slice(r.part.lastIndexOf(".") + 1), contentType: contentTypeOf(ct, r.part) ?? "application/octet-stream" });
    }
    return { kind: "shape", shape: { xml, rels: out, source: this.deckId, slidePart: s.part } };
  }

  /** Paste the clip (or `data`, a clip from clipData()): a shape onto the current slide, a slide after the current one. */
  async paste(data?: string): Promise<void> {
    if (data) clip = decodeClip(data);
    if (!clip) return;
    await this.quiet();
    const slide = this.host.slide, part = this.parts[slide];
    if (!part) return;
    const same = (clip.kind === "slide" ? clip.slide.source : clip.shape.source) === this.deckId;
    if (clip.kind === "slide") {
      const fallback = (await this.layoutOf(slide)) ?? (await layouts(this.pkg))[0]?.part;
      if (!fallback) return this.refuse("This deck has no slide layout.");
      const cs = await pasteSlide(this.pkg, slide, clip.slide, same, fallback);
      if (typeof cs === "string") return this.refuse(cs);
      // Declared as pasted (from another deck its names are that deck's, harness L5; from this deck too, review 14:
      // a pasted slide is the clip as it was copied, not a new slide from a layout, which the harness holds to
      // empty placeholders).
      for (const n of cs.parts.keys()) if (/^ppt\/slides\/[^/]+\.xml$/.test(n) && !this.pkg.has(n)) this.pastedSlides.add(n);
      return this.applyChangeSet(cs, { slideList: true });
    }
    const c = clip.shape;
    const w = new Work(this.pkg, slide);
    const relsName = relsOf(part);
    let rels = this.pkg.has(relsName) ? await this.pkg.readText(relsName) : null;
    const relsBefore = rels;
    const map = new Map<string, string>();
    for (const r of c.rels) {
      let target = r.target;
      if (!r.external && r.part) target = relative(part, same && this.pkg.has(r.part) ? r.part : await addMedia(w, r.data!, r.ext!, r.contentType!));
      // A relationship this slide already has to the same target is reused.
      const have = readRels(rels ?? "", part).find((x) => x.type === r.type && x.target === target && x.external === r.external);
      if (have) {
        map.set(r.id, have.id);
        continue;
      }
      const a = addRel(rels, part, r.type, target, { external: r.external });
      rels = a.text;
      map.set(r.id, a.id);
      if (relsBefore !== null) declare(w.cs, relsName, "Relationships", `rel:${a.id}`);
    }
    if (rels !== relsBefore && rels !== null) w.set(relsName, rels);
    const text = await this.pkg.readText(part);
    const idx = indexXml(text);
    const off = same && c.slidePart === part ? NUDGE : 0;
    const copied = copyWithNewIds(c.xml, nextShapeId(idx), off, off);
    const xml = copied.xml.replace(/(\br:(?:embed|link|id|pict)=")([^"]*)"/g, (m, a: string, v: string) => (map.has(v) ? `${a}${map.get(v)}"` : m));
    w.set(part, insertShape(text, idx, xml));
    this.record(part, copied.ids[0]!, "add");
    await this.applyChangeSet(w.cs, { select: copied.ids[0] });
  }

}

// ---------- helpers ----------

/** A copied shape: its XML and the relationships it uses, with the bytes of the parts they point at. */
interface ShapeClip {
  xml: string;
  rels: { id: string; type: string; target: string; external: boolean; part?: string; data?: Uint8Array; ext?: string; contentType?: string }[];
  source: string;
  slidePart: string;
}
type Clip = { kind: "shape"; shape: ShapeClip } | { kind: "slide"; slide: SlideClip };
/** The page's clipboard for shapes and slides, kept here: decks opened in this page one after another share it. */
let clip: Clip | null = null;
/** Marker our copy puts on the system clipboard (so a screenshot copied before it is not pasted instead). */
const CLIP_MARK = "[ooxml-editor";
let clipPending: Promise<void> = Promise.resolve();
const b64 = (d: Uint8Array) => {
  let s = "";
  for (let i = 0; i < d.length; i += 0x8000) s += String.fromCharCode(...d.subarray(i, i + 0x8000));
  return btoa(s);
};
const unb64 = (s: string) => Uint8Array.from(atob(s), (ch) => ch.charCodeAt(0));
function encodeClip(c: Clip): string {
  return JSON.stringify(c, (_k, v) => (v instanceof Uint8Array ? { b64: b64(v) } : v));
}
function decodeClip(s: string): Clip {
  const c = JSON.parse(s, (_k, v) => (v && typeof v === "object" && typeof v.b64 === "string" && Object.keys(v).length === 1 ? unb64(v.b64) : v)) as Clip;
  if (c.kind !== "shape" && c.kind !== "slide") throw new Error("not a clip");
  return c;
}

/**
 * The slide's own p:pic (not in a group) drawn at `b` (slide EMU), the topmost when
 * several are. shortcut: by its a:off/a:ext within 1/100 mm; a picture in a group is not found.
 */
function picAt(idx: XmlIndex, b: { x: number; y: number; width: number; height: number }): string | null {
  let hit: string | null = null;
  for (const pic of idx.elements.filter((e) => e.name === "p:pic" && idx.elements[e.parent]?.name === "p:spTree")) {
    const g = readGeometry(idx, pic);
    const c = idx.elements.find((e) => e.name === "p:cNvPr" && e.start > pic.start && e.end < pic.end);
    if (!g?.local || !c) continue;
    const near = (p: number, q: number) => Math.abs(p - q) <= 360;
    if (near(g.local.x, b.x) && near(g.local.y, b.y) && near(g.local.cx, b.width) && near(g.local.cy, b.height)) hit = c.attributes.id ?? null;
  }
  return hit;
}

/** What an edit is recorded under: a shape by id, or a table cell (`<frame id>/tc:<r>:<c>`). */
function findEntry(idx: XmlIndex, id: string): XmlElementSpan | null {
  const m = /^(.+)\/tc:(\d+):(\d+)$/.exec(id);
  if (!m) return findDrawable(idx, id);
  const t = findTable(idx, m[1]!);
  return (t && cellAt(t, { r: Number(m[2]), c: Number(m[3]) })?.el) ?? null;
}

/** The p:sp or p:cxnSp that owns p:cNvPr[@id = shapeId]. */
function findDrawable(idx: ReturnType<typeof indexXml>, shapeId: string) {
  const hits = [];
  for (const el of idx.elements) {
    if (el.name !== "p:cNvPr" || el.attributes.id !== shapeId) continue;
    const nv = idx.elements[el.parent];
    const sp = nv ? idx.elements[nv.parent] : undefined;
    if ((nv?.name === "p:nvSpPr" && sp?.name === "p:sp") || (nv?.name === "p:nvCxnSpPr" && sp?.name === "p:cxnSp") || (nv?.name === "p:nvPicPr" && sp?.name === "p:pic")) hits.push(sp);
  }
  return hits.length === 1 ? hits[0]! : null;
}

/** Replace the part's text by `next`, writing only the range that differs from `current`. */
export async function setPartText(pkg: { editPart(part: string, edits: { start: number; end: number; insert: string }[]): Promise<void> }, part: string, current: string, next: string): Promise<void> {
  if (current === next) return;
  let p = 0;
  while (p < current.length && p < next.length && current[p] === next[p]) p++;
  let s = 0;
  while (s < current.length - p && s < next.length - p && current[current.length - 1 - s] === next[next.length - 1 - s]) s++;
  await pkg.editPart(part, [{ start: p, end: current.length - s, insert: next.slice(p, next.length - s) }]);
}

function endOf(body: Body): Pos {
  const p = body.paras.length - 1;
  return { p, o: paraLength(body.paras[p]!) };
}

function clampPos(body: Body, pos: Pos): Pos {
  const p = Math.min(pos.p, body.paras.length - 1);
  return { p, o: Math.min(pos.o, paraLength(body.paras[p]!)) };
}

function caretFromPoint(x: number, y: number): { node: Node; offset: number } | null {
  const d = document as Document & { caretPositionFromPoint?: (x: number, y: number) => { offsetNode: Node; offset: number } | null };
  const cp = d.caretPositionFromPoint?.(x, y);
  if (cp) return { node: cp.offsetNode, offset: cp.offset };
  const r = document.caretRangeFromPoint?.(x, y);
  return r ? { node: r.startContainer, offset: r.startOffset } : null;
}

/** The style/weight words before the size in a CSS font shorthand. */
function fontHead(font: string): string {
  return /^(.*?)\d+(?:\.\d+)?px/.exec(font)?.[1] ?? "";
}

function isLeft(body: Body): boolean {
  const algn = /\balgn="(\w+)"/.exec(body.paras[0]?.pPr ?? "")?.[1];
  return !algn || algn === "l";
}

/** The family part of a CSS font shorthand ("bold 24px Calibri" -> "Calibri"). */
function fontFamilyOf(font: string): string {
  const m = /\d+(?:\.\d+)?px(?:\/\S+)?\s+(.+)$/.exec(font);
  return m ? m[1]! : font;
}

function toArrayBuffer(b: Uint8Array): ArrayBuffer {
  return b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength) as ArrayBuffer;
}
