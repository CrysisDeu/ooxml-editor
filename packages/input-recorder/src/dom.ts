/**
 * The page's input as the user gave it (review 16, finding 1): keys, text input, IME commits, pastes, the selection in a
 * PPTX text box and the shape a click went to, recorded in the capture phase, before any editor handler runs.
 *
 * Positions in a PPTX text box are the recorder's own mapping of the browser's selection (`document.getSelection()`,
 * the selection the user made on screen) onto the box's paragraphs: the n-th child element of the box is paragraph n,
 * and an offset counts the characters of its text nodes, a non-editable element (a line break, a field) as one. It does
 * not ask the editor (not its getSelection, not its model). DOCX has no on-screen selection the page can read (the
 * editor draws the caret on a canvas): its positions come from the commands (setCaret) and the keys, which the oracle
 * replays.
 */
import { sha256, type InputRecorder } from "./index.js";

export interface DomOptions {
  /** The PPTX text box element now, if one is open (the app shell knows its selector). */
  box(): HTMLElement | null;
  /** The element that takes DOCX typing (the editor's input element), if a DOCX document is open. */
  docx(): HTMLElement | null;
  /** The slide shown now (the shell's own state). */
  slide(): number;
  /** The shape under a click on the slide canvas, by the viewer's layout (not the editor's); null: no shape there;
   * undefined: the click is not on the slide. */
  shapeAt(e: PointerEvent): Promise<string | null | undefined> | string | null | undefined;
  /** The DOCX pages: a click there moves the caret to a place only the layout knows (event tg "docpage"). */
  docxPages?(): HTMLElement | null;
  /** r18: a DOCX page point under a pointer event (page index, CSS px in the page's layout); null: not on a page. */
  docxPageAt?(e: PointerEvent): { page: number; x: number; y: number } | null;
  /** r18: the DOCX layout the viewer drew (the shell's own viewer, not the editor): every paragraph's text and pieces. */
  docxLayout?(): Promise<DocxLayoutPara[] | null>;
  /** r18: the DOCX editor has typing it has not drawn yet (the shell's status): the layout would be stale. */
  docxBusy?(): boolean;
  /** The element whose text is the app's notice line (a refusal shows there). */
  notice(): HTMLElement | null;
}

/** One paragraph of the DOCX layout: its story, its text as drawn, and its drawn pieces (one per word or run part). */
export interface DocxLayoutPara {
  story: string;
  /** Sort key: the paragraph's place in its story (the viewer's source path). */
  path: readonly number[];
  txt: string;
  pieces: { page: number; x: number; y: number; w: number; h: number; off: number; len: number; clusters: readonly { start: number; end: number; x: number; width: number }[] | null }[];
}

/**
 * r18 (review 17, finding 1): a click on a DOCX page as a paragraph and an offset, from the layout alone. The line under
 * the point (or the nearest within 24 px), the piece on it nearest in x, and in it the character boundary nearest the
 * point. The paragraph is named by its text and its place among the body's paragraphs with the same text, which the
 * oracle finds again in its own model.
 */
export function docxPlace(paras: readonly DocxLayoutPara[], page: number, x: number, y: number): { story: string; txt: string; ord: number; n: number; o: number } | null {
  let best: { p: DocxLayoutPara; q: DocxLayoutPara["pieces"][number]; dy: number } | null = null;
  for (const p of paras)
    for (const q of p.pieces) {
      if (q.page !== page) continue;
      const dy = y < q.y ? q.y - y : y > q.y + q.h ? y - (q.y + q.h) : 0;
      if (dy > 24) continue;
      if (!best || dy < best.dy) best = { p, q, dy };
    }
  if (!best) return null;
  // The pieces on that line (same page, same top within 1 px), nearest in x.
  const line = paras.flatMap((p) => p.pieces.filter((q) => q.page === page && Math.abs(q.y - best!.q.y) <= 1).map((q) => ({ p, q })));
  const dx = (q: DocxLayoutPara["pieces"][number]) => (x < q.x ? q.x - x : x > q.x + q.w ? x - (q.x + q.w) : 0);
  const hit = line.reduce((b, c) => (dx(c.q) < dx(b.q) ? c : b));
  const { p, q } = hit;
  let o: number;
  const cs = q.clusters;
  if (cs && cs.length) {
    // Cluster boxes are in the piece's own x (0 at its left edge).
    const lx = x - q.x;
    const c = cs.find((k) => lx >= k.x && lx <= k.x + k.width) ?? (lx < cs[0]!.x ? cs[0]! : cs[cs.length - 1]!);
    o = q.off + (lx < c.x + c.width / 2 ? c.start : c.end);
  } else o = q.off + (x < q.x + q.w / 2 ? 0 : q.len);
  const body = paras.filter((k) => k.story === p.story);
  const same = body.filter((k) => k.txt === p.txt);
  return { story: p.story, txt: p.txt, ord: same.indexOf(p), n: same.length, o: Math.max(0, Math.min(p.txt.length, o)) };
}

/** r18: each body paragraph's text and the offsets where its drawn lines start (for Home, End, Up, Down). */
export function docxLines(paras: readonly DocxLayoutPara[]): { txt: string; ls: number[] }[] {
  return paras
    .filter((p) => p.story === "body")
    .map((p) => {
      const ls: number[] = [];
      let prev: DocxLayoutPara["pieces"][number] | null = null;
      for (const q of [...p.pieces].sort((a, b) => a.off - b.off)) {
        if (!prev || q.page !== prev.page || Math.abs(q.y - prev.y) > 1) ls.push(q.off);
        prev = q;
      }
      if (!ls.length || ls[0] !== 0) ls.unshift(0);
      return { txt: p.txt, ls };
    });
}

export interface Sel {
  a: { p: number; o: number };
  b: { p: number; o: number };
}

/** Text nodes and non-editable elements of one paragraph element, in order, with their lengths. */
function units(div: Element): { node: Node; len: number }[] {
  const out: { node: Node; len: number }[] = [];
  const walk = (n: Node) => {
    for (const c of n.childNodes) {
      if (c.nodeType === 3) out.push({ node: c, len: (c as Text).length });
      else if (c instanceof HTMLElement && c.isContentEditable === false && c.getAttribute("contenteditable") === "false") out.push({ node: c, len: 1 });
      else walk(c);
    }
  };
  walk(div);
  return out;
}

/** A DOM boundary point inside the box as a position: the box's child index and the characters before the point. */
export function boxPos(box: HTMLElement, node: Node, offset: number): { p: number; o: number } | null {
  const divs = [...box.children];
  let div: Node | null = node;
  while (div && div.parentNode !== box) div = div.parentNode;
  if (!div) {
    if (node !== box) return null;
    // A point between paragraphs: the start of the next one, or the end of the last.
    if (offset < divs.length) return { p: offset, o: 0 };
    const last = divs[divs.length - 1];
    return last ? { p: divs.length - 1, o: units(last).reduce((n, u) => n + u.len, 0) } : null;
  }
  const p = divs.indexOf(div as Element);
  const r = document.createRange();
  r.setStart(node, offset);
  let o = 0;
  for (const u of units(div as Element)) {
    if (u.node === node && node.nodeType === 3) return { p, o: o + offset };
    if (u.node.contains(node) && u.node !== node) return { p, o }; // inside a non-editable element: before it
    if (r.comparePoint(u.node, 0) < 0) o += u.len;
    else break;
  }
  return { p, o };
}

function rangeSel(box: HTMLElement, r: { startContainer: Node; startOffset: number; endContainer: Node; endOffset: number }): Sel | null {
  const a = boxPos(box, r.startContainer, r.startOffset), b = boxPos(box, r.endContainer, r.endOffset);
  return a && b ? { a, b } : null;
}

export function attachDom(rec: InputRecorder, opt: DomOptions): () => void {
  let shape: string | null = null;
  let down: { x: number; y: number } | null = null;
  /** Resolves once the DOCX editor has drawn what was typed (at most 3 s), so the layout read next is current. */
  const settled = async () => {
    for (let k = 0; k < 60 && opt.docxBusy?.(); k++) await new Promise((r) => setTimeout(r, 50));
    await new Promise((r) => setTimeout(r, 30));
  };
  /** A DOCX page point as a place, filled in when the layout is read (before any save can ask for the log). */
  const place = (ev: Record<string, unknown>, at: { page: number; x: number; y: number } | null) => {
    if (!at || !opt.docxLayout) return;
    void settled().then(async () => {
      const l = await opt.docxLayout!();
      const r = l ? docxPlace(l, at.page, at.x, at.y) : null;
      if (r) ev.at = r;
    });
  };
  let hit: Promise<string | null | undefined> | null = null;
  let lastBoxSel: Sel | null = null;
  let imeSel: Sel | null = null;
  const where = (e: Event): { tg: string; sl: number; sh?: string | null; s?: Sel | null } => {
    const box = opt.box(), dx = opt.docx(), t = e.target as Node | null;
    if (box && t && box.contains(t)) {
      const ds = document.getSelection();
      const s = ds && ds.rangeCount ? rangeSel(box, ds.getRangeAt(0)) : null;
      return { tg: "box", sl: opt.slide(), sh: shape, s };
    }
    if (dx && t && (t === dx || dx.contains(t))) return { tg: "docx", sl: 0 };
    const el = t instanceof HTMLElement ? t : null;
    if (el && (el.closest("input, textarea, select") || el.isContentEditable)) return { tg: "field", sl: opt.slide() };
    return { tg: "page", sl: opt.slide(), sh: shape };
  };
  const on = <K extends keyof WindowEventMap>(type: K, fn: (e: WindowEventMap[K]) => void) => {
    window.addEventListener(type, fn as EventListener, true);
    return () => window.removeEventListener(type, fn as EventListener, true);
  };
  const off = [
    // A click off the slide (the ribbon, the rail) leaves the selected shape as it is: shapeAt gives undefined.
    on("pointerdown", (e) => {
      const pages = opt.docxPages?.();
      if (pages && e.target instanceof Node && pages.contains(e.target)) {
        down = { x: e.clientX, y: e.clientY };
        const ev = rec.push({ t: "p", tg: "docpage", sl: 0, ...(e.shiftKey ? { shift: true } : {}) });
        place(ev, opt.docxPageAt?.(e) ?? null);
        return;
      }
      // A click inside the open text box stays in the shape being edited (its text may reach past the shape's box).
      const box = opt.box();
      if (box && e.target instanceof Node && box.contains(e.target)) return void rec.push({ t: "p", sl: opt.slide(), sh: shape, inBox: true });
      const r = opt.shapeAt(e);
      if (r instanceof Promise) {
        hit = r;
        void r.then((id) => {
          if (hit === r && id !== undefined) (shape = id), rec.push({ t: "p", sl: opt.slide(), sh: id });
        });
      } else if (r !== undefined) {
        shape = r;
        rec.push({ t: "p", sl: opt.slide(), sh: r });
      }
    }),
    // The end of a drag on a DOCX page: a selection from where the button went down.
    on("pointerup", (e) => {
      const pages = opt.docxPages?.(), d = down;
      down = null;
      if (!pages || !d || !(e.target instanceof Node) || Math.hypot(e.clientX - d.x, e.clientY - d.y) < 4) return;
      place(rec.push({ t: "pu", tg: "docpage", sl: 0 }), opt.docxPageAt?.(e) ?? null);
    }),
    // r18 (review 17, finding 6): a held key repeats, and each repeat is an input the editor runs (Enter, Ctrl+Z).
    on("keydown", (e) => {
      const m = (e.ctrlKey ? "c" : "") + (e.metaKey ? "m" : "") + (e.shiftKey ? "s" : "") + (e.altKey ? "a" : "");
      const ev = rec.push({ t: "k", k: e.key, m, ime: e.isComposing || e.keyCode === 229, ...(e.repeat ? { rep: true } : {}), ...where(e) });
      // r18: where Home, End, Up and Down go depends on the drawn lines: the body's layout goes with the key (the line
      // starts for Home and End; the pieces and character boxes for Up and Down, which keep the caret's x).
      if (ev.tg === "docx" && ["Home", "End", "ArrowUp", "ArrowDown"].includes(e.key) && !e.ctrlKey && !e.metaKey && opt.docxLayout)
        void settled().then(async () => {
          const l = await opt.docxLayout!();
          if (!l) return;
          ev.lines = docxLines(l);
          const body = l.filter((p) => p.story === "body");
          if ((e.key === "ArrowUp" || e.key === "ArrowDown") && body.reduce((n, p) => n + p.pieces.length, 0) <= 4000)
            ev.lay = body.map((p) => ({ txt: p.txt, pc: p.pieces.map((q) => [q.page, +q.x.toFixed(2), +q.y.toFixed(2), +q.w.toFixed(2), +q.h.toFixed(2), q.off, q.len, (q.clusters ?? []).map((c) => [c.start, c.end, +c.x.toFixed(2), +c.width.toFixed(2)])]) }));
        });
    }),
    on("beforeinput", (e) => {
      const w = where(e);
      let r: Sel | null = null;
      const box = opt.box();
      if (w.tg === "box" && box && e.inputType.startsWith("delete")) {
        const tr = e.getTargetRanges?.()[0];
        if (tr && !tr.collapsed) r = rangeSel(box, tr);
      }
      rec.push({ t: "i", it: e.inputType, d: e.data ?? e.dataTransfer?.getData("text/plain") ?? null, ...w, ...(r ? { r } : {}) });
    }),
    on("compositionstart", (e) => {
      const w = where(e);
      imeSel = w.s ?? null;
    }),
    on("compositionend", (e) => {
      const w = where(e);
      rec.push({ t: "ime", d: e.data ?? "", ...w, s: imeSel ?? w.s });
      imeSel = null;
    }),
    // A pasted file (a picture) is recorded by its SHA-256, filled in once read (before any save can ask for the log).
    on("paste", (e) => {
      const w = where(e);
      const files = [...(e.clipboardData?.files ?? [])];
      if (w.tg !== "docx" && !files.length) return;
      const ev = rec.push({ t: "paste", d: e.clipboardData?.getData("text/plain") ?? "", files: files.length, ...w });
      if (files.length) {
        const shas: string[] = [];
        ev.shas = shas;
        for (const f of files) void f.arrayBuffer().then((b) => sha256(new Uint8Array(b)).then((h) => void shas.push(h)));
      }
    }),
    on("cut", (e) => {
      const w = where(e);
      if (w.tg === "docx") rec.push({ t: "cut", ...w });
    }),
  ];
  // The selection in the box, as last seen (a toolbar click takes the focus out of the box, the selection stays the user's).
  const onSel = () => {
    const box = opt.box(), ds = document.getSelection();
    if (box && ds && ds.rangeCount && box.contains(ds.anchorNode)) lastBoxSel = rangeSel(box, ds.getRangeAt(0));
  };
  document.addEventListener("selectionchange", onSel);
  off.push(() => document.removeEventListener("selectionchange", onSel));
  // The notice line: a refusal (the oracle takes back the action just before it: the editor changed nothing).
  let mo: MutationObserver | null = null;
  const watch = () => {
    const n = opt.notice();
    if (!n || mo) return;
    // The shell writes the line again on every state change: each write that shows a text, or clears it, is an event
    // (the oracle tells a repeat after a caret move from a second refusal, input-ops.ts).
    let shown = n.textContent ?? "";
    mo = new MutationObserver(() => {
      const d = (n.textContent ?? "").slice(0, 200);
      if (!d && !shown) return;
      shown = d;
      rec.push({ t: "n", d });
    });
    mo.observe(n, { childList: true, characterData: true, subtree: true });
  };
  watch();
  const iv = setInterval(watch, 1000);
  off.push(() => (clearInterval(iv), mo?.disconnect()));
  rec.context = () => {
    const box = opt.box();
    return { sl: opt.slide(), sh: shape, ...(box ? { tg: "box", s: lastBoxSel } : { tg: "page" }) };
  };
  return () => off.forEach((f) => f());
}
