/**
 * Review 16, finding 1: the operations the user asked for, read from the input recorder's log (input-recorder, in the
 * app shell, outside the editors) instead of a log the editor writes. This module turns the raw input (keys, text
 * input, IME commits, pastes, the selection on screen, the commands with their arguments) into the oracle's ops
 * (oracle.ts), with its own text model of each body: which characters Backspace or Delete removes, where a join
 * happens, where a DOCX caret moves, which typing the undo history groups into one step, where a new slide goes.
 *
 * shortcut: positions it cannot derive (a DOCX click on the page, Home, End, Up, Down, a word move, Tab) leave the DOCX
 * caret unknown until the next setCaret, and the text typed meanwhile makes the body opaque. A notice on screen (an
 * editor refusal) undoes the input just before it in the model: the editor changed nothing for it.
 */
import path from "node:path/posix";
import { indexXml } from "@ooxml-editor/opc-patch";
import { docxBody, pptxBody, pptxTarget, pptxTxBody, textsOf, type Op, type Pos } from "./oracle.js";

export const INPUT_PART = "[input]";

export interface InputEvent {
  t: string;
  ts: number;
  [k: string]: unknown;
}
type Read = (name: string) => Promise<string | null>;
interface Sel {
  a: Pos;
  b: Pos;
}
interface IState {
  texts: Map<string, string[] | null>;
  slides: string[];
  created: Map<string, { src: string | null; layout?: string }>;
  caret: Sel | null;
  track: boolean;
  /** r18 (DOCX): the caret is in paragraph p at a place the model does not know, k characters after it. */
  lost: { p: number; k: number } | null;
  /** DOCX: the caret is in another story (a header, a footer, a note): typing there leaves the body as it is. */
  other: boolean;
  /** DOCX, per paragraph of the body: in a table cell, numbered (where Tab goes). */
  flags: { cell?: boolean; list?: boolean }[];
  /** DOCX: the x Up and Down keep (docx-editor goalX), from the first of a run of them. */
  goalX: number | null;
}
const cloneI = (s: IState): IState => ({ texts: new Map([...s.texts].map(([k, v]) => [k, v ? [...v] : null])), slides: [...s.slides], created: new Map(s.created), caret: s.caret ? { a: { ...s.caret.a }, b: { ...s.caret.b } } : null, track: s.track, lost: s.lost ? { ...s.lost } : null, other: s.other, flags: [...s.flags], goalX: s.goalX });
/** r18: a paragraph whose text the model does not know (an input it cannot place went into it). */
const UNK = "\u0000unknown\u0000";
/**
 * Whether the word rule may differ between ICU builds around [x, y): a letter, a ":", "." or apostrophe, a letter
 * (UAX #29 MidLetter / MidNum: Chrome and Node do not agree on "w:num" being one word).
 */
const icuUnsure = (text: string, x: number, y: number) => /[\p{L}\p{N}][:.'\u2019\u00b7][\p{L}\p{N}]/u.test(text.slice(Math.max(0, Math.min(x, y) - 1), Math.max(x, y) + 1));
/** Word bounds as the editor moves by word (docx-editor horizontal: Intl.Segmenter word-like segments). */
const wordBounds = (text: string): number[] => {
  const ws = new Intl.Segmenter(undefined, { granularity: "word" });
  const b = [...ws.segment(text)].filter((x) => x.isWordLike).flatMap((x) => [x.index, x.index + x.segment.length]);
  return [...new Set([...b, 0, text.length])].sort((x, y) => x - y);
};
const ord = (s: Sel): Sel => (s.a.p < s.b.p || (s.a.p === s.b.p && s.a.o <= s.b.o) ? s : { a: s.b, b: s.a });
const same = (x: Pos, y: Pos) => x.p === y.p && x.o === y.o;
const graphemes = new Intl.Segmenter(undefined, { granularity: "grapheme" });
const bounds = (t: string) => [...graphemes.segment(t)].map((g) => g.index).concat(t.length);
const MERGE_MS = 1000;
const DOC = "word/document.xml";
const ATOM = "\ufffc";

async function slideOrder(read: Read): Promise<string[]> {
  const p = await read("ppt/presentation.xml"), r = await read("ppt/_rels/presentation.xml.rels");
  if (!p || !r) return [];
  const target = new Map([...r.matchAll(/<(?:\w+:)?Relationship\b[^>]*>/g)].map((m) => {
    const at = (a: string) => new RegExp(`\\s${a}="([^"]*)"`).exec(m[0])?.[1] ?? "";
    const t = at("Target");
    return [at("Id"), t.startsWith("/") ? t.slice(1) : path.normalize(path.join("ppt", t))] as const;
  }));
  return [...p.matchAll(/<p:sldId\b[^>]*\sr:id="([^"]+)"/g)].map((m) => target.get(m[1]!) ?? "?");
}
async function layoutOf(read: Read, part: string): Promise<string | null> {
  const r = await read(part.replace(/([^/]+)$/, "_rels/$1.rels"));
  const m = r && /<(?:\w+:)?Relationship\b[^>]*Type="[^"]*\/slideLayout"[^>]*>/.exec(r);
  const t = m && /Target="([^"]+)"/.exec(m[0])?.[1];
  return t ? (t.startsWith("/") ? t.slice(1) : path.normalize(path.join(path.dirname(part), t))) : null;
}

/** The input log as ops, the created slides named as the saved file names them. */
export async function inputOps(events: readonly InputEvent[], fmt: "pptx" | "docx", readO: Read, readS: Read): Promise<{ ops: Op[]; problems: string[] }> {
  const word = fmt === "docx";
  const ops: Op[] = [];
  const problems: string[] = [];
  let st: IState = { texts: new Map(), slides: word ? [] : await slideOrder(readO), created: new Map(), caret: null, track: false, lost: null, other: false, flags: [], goalX: null };
  const groups: { before: IState; kind: string; target: string; ts: number; end: Pos | null; soft?: boolean }[] = [];
  /** r18: the undo history may not match the editor's (an unmodelled shortcut, an undo near the merge time): an undo or
   * redo after it leaves what it touches not followed. */
  let histUnsure = false;
  let undone: { before: IState; after: IState; g: (typeof groups)[number] }[] = [];
  let typing = false;
  let fresh = 0, clipN = 0;
  type Clip = { kind: "slide"; id: string; src: string | null; layout?: string; texts: [string, string[] | null][] } | { kind: "other" } | null;
  let clip = null as Clip;
  let author = "ooxml-editor";
  let footN = 0;
  const revised = word && /<w:(ins|del|moveFrom|moveTo)\b/.test((await readO(DOC)) ?? "");
  const footBase = word ? Math.max(0, ...[...((await readO("word/footnotes.xml")) ?? "").matchAll(/<w:footnote\b[^>]*\sw:id="(-?\d+)"/g)].map((m) => Number(m[1]))) : 0;
  const cache = new Map<string, ReturnType<typeof indexXml> | null>();
  const origIdx = async (part: string) => {
    if (!cache.has(part)) {
      const t = await readO(part);
      cache.set(part, t === null ? null : indexXml(t));
    }
    return cache.get(part)!;
  };
  const partOf = (t: string) => (word ? t : t.slice(0, t.lastIndexOf("#")));
  /** DOCX: the paragraph styles that number a paragraph (their own w:numPr or one they are based on, numId not 0). */
  const numberedStyles = async (): Promise<Set<string>> => {
    const x = (await readO("word/styles.xml")) ?? "";
    const own = new Map<string, { num: boolean | null; base: string | null }>();
    for (const m of x.matchAll(/<w:style\b[^>]*w:styleId="([^"]+)"[^>]*>([\s\S]*?)<\/w:style>/g)) {
      const n = /<w:numId\b[^>]*w:val="(\d+)"/.exec(m[2]!);
      own.set(m[1]!, { num: n ? n[1] !== "0" : null, base: /<w:basedOn\b[^>]*w:val="([^"]+)"/.exec(m[2]!)?.[1] ?? null });
    }
    const out = new Set<string>();
    for (const id of own.keys()) {
      let cur: string | null = id;
      for (let k = 0; cur && k < 20; k++) {
        const o = own.get(cur);
        if (!o) break;
        if (o.num !== null) {
          if (o.num) out.add(id);
          break;
        }
        cur = o.base;
      }
    }
    return out;
  };
  const texts = async (t: string): Promise<string[] | null> => {
    if (st.texts.has(t)) return st.texts.get(t)!;
    let v: string[] | null = null;
    if (word) {
      const i = await origIdx(DOC);
      const b = i ? docxBody(i) : null;
      v = b ? textsOf(b) : null;
      // Numbered also by its style (docx-editor listOf reads the rendered list, which counts style numbering).
      const numbered = b ? await numberedStyles() : new Set<string>();
      if (b) st.flags = b.map((x) => ({ ...(x.cell ? { cell: true } : {}), ...(x.list || (x.ps && numbered.has(x.ps)) ? { list: true } : {}) }));
    } else {
      const entry = partOf(t), id = t.slice(t.lastIndexOf("#") + 1), c = st.created.get(entry);
      const src = c ? c.src : entry;
      if (c && c.src === null) v = [""];
      else if (src) {
        const i = await origIdx(src);
        v = i && pptxTarget(i, id) ? textsOf(pptxBody(i, pptxTxBody(i, id))) : null;
      }
    }
    st.texts.set(t, v);
    return v;
  };
  const slidePart = (sl: unknown) => st.slides[Math.max(0, Math.min(st.slides.length - 1, Number(sl) || 0))] ?? "?";
  /** PPTX tables whose current cell is not known any more (after Tab). */
  const lostFrames = new Set<string>();
  const target = (e: InputEvent) => {
    if (word) return DOC;
    const sh = String(e.sh ?? "?"), frame = sh.replace(/@.*$/, "");
    return `${slidePart(e.sl)}#${sh.includes("@") && lostFrames.has(frame) ? `${frame}@?` : sh}`;
  };

  /** A history step: a new group (or the typing the editor merges into the last one), then the op. */
  const step = (op: Op, kind: string, t: string, ts: number, end: Pos | null, before: IState) => {
    const last = groups[groups.length - 1];
    // The editors merge typing by kind, place (PPTX history.ts: the shape; docx-editor edit(): the caret's paragraph),
    // time and an unchanged state between, across a caret move, an undo or a redo.
    const may = kind === "type" && !!last && last.kind === "type" && last.target === t && !!last.end && !!end && (!word || last.end.p === end.p); // pptx-editor history.ts: per shape; docx-editor: per paragraph
    const gap = last ? ts - last.ts : 0;
    // The editor merges by its own clock, when it commits; a pause near MERGE_MS (0.7-1.4 s) may fall either side, so
    // such a step is "soft": undoing it leaves what it touched not followed instead of guessing (shortcut: a page slow
    // by more than 0.4 s can still put a step on the wrong side; the editor's own boundaries would need its own log).
    const soft = may && gap >= MERGE_MS * 0.7 && gap < MERGE_MS * 1.4;
    if (may && gap < MERGE_MS) {
      last!.ts = ts;
      last!.end = end;
      if (soft) last!.soft = true;
    } else groups.push({ before, kind, target: t, ts, end, ...(soft ? { soft } : {}) });
    undone = [];
    typing = kind === "type";
    ops.push({ ...op, d: groups.length } as Op);
  };
  const apply = (v: string[], k: string, s: Sel, text = ""): { v: string[]; end: Pos } => {
    const { a, b } = ord(s);
    const out = [...v];
    const head = (out[a.p] ?? "").slice(0, a.o), tail = (out[b.p] ?? "").slice(b.o);
    if (k === "split") {
      out.splice(a.p, b.p - a.p + 1, head, tail);
      return { v: out, end: { p: a.p + 1, o: 0 } };
    }
    const ins = k === "br" ? ATOM : text.replace(/\r\n?/g, "\n");
    const lines = (head + ins + tail).split("\n");
    out.splice(a.p, b.p - a.p + 1, ...lines);
    const last = ins.split("\n");
    const end = last.length > 1 ? { p: a.p + last.length - 1, o: last[last.length - 1]!.length } : { p: a.p, o: a.o + ins.length };
    return { v: out, end };
  };
  /** A text op on target t at selection s: applied to the text model; no step when nothing changes. */
  const textOp = async (t: string, k: "replace" | "split" | "br", s: Sel, text: string, kind: string, ts: number) => {
    const v = await texts(t);
    if (!v) return void opaque(t, ts, undefined, undefined, kind);
    const { a, b } = ord(s);
    if (a.p >= v.length || b.p >= v.length) return void opaque(t, ts);
    const before = cloneI(st);
    const r = apply(v, k, s, text);
    if (k === "replace" && !text && same(a, b)) return;
    const op: Op = k === "replace" ? { k, t, a, b, text } : { k, t, a, b };
    const n = r.v.length - v.length + (b.p - a.p + 1);
    if (word) st.flags.splice(a.p, b.p - a.p + 1, ...Array.from({ length: n }, () => ({ ...(st.flags[a.p] ?? {}) })));
    // r18: an edit at a known place in a paragraph whose text is not known: the paragraphs it leaves stay not known.
    if (v.slice(a.p, b.p + 1).includes(UNK)) {
      if (a.p !== b.p && v[a.p] === UNK) return void opaque(t, ts); // where the first one ends is not known
      for (let q = a.p; q < a.p + n; q++) r.v[q] = UNK;
      st.texts.set(t, r.v);
      if (word) st.caret = { a: r.end, b: r.end };
      if (a.p === b.p && k !== "split") step({ k: "unk", t, p: a.p }, kind, t, ts, { p: a.p, o: -1 }, before);
      else if (a.p === b.p) step({ k: "unk", t, p: a.p, split: true }, kind, t, ts, r.end, before);
      else {
        step(op, kind, t, ts, r.end, before);
        for (let q = a.p; q < a.p + n; q++) ops.push({ k: "unk", t, p: q, d: groups.length } as Op);
      }
      return;
    }
    st.texts.set(t, r.v);
    if (word) st.caret = { a: r.end, b: r.end };
    step(op, kind, t, ts, r.end, before);
  };
  /** r18: paragraph p of t is not followed from here (an input the model cannot place went into it). */
  const markUnk = async (t: string, p: number, kind: string, ts: number, split = false) => {
    const v = await texts(t);
    if (!v || p < 0 || p >= v.length) return void opaque(t, ts);
    const before = cloneI(st);
    const nv = [...v];
    nv[p] = UNK;
    if (split) {
      nv.splice(p + 1, 0, UNK);
      if (word) st.flags.splice(p + 1, 0, { ...(st.flags[p] ?? {}) });
    }
    st.texts.set(t, nv);
    step({ k: "unk", t, p, ...(split ? { split } : {}) } as Op, kind, t, ts, { p, o: -1 }, before);
  };
  /** `kind` "type": typing into a text not followed is one step with the typing next to it, as the editor merges it. */
  const opaque = (t: string | null, ts: number, parts?: string[], shape?: string, kind = "other") => {
    const before = cloneI(st);
    if (t) st.texts.set(t, null);
    step({ k: "opaque", ...(t ? { t } : {}), ...(parts ? { parts } : {}), ...(shape ? { shape } : {}) } as Op, kind, t ?? "", ts, kind === "type" ? { p: -1, o: -1 } : null, before);
  };
  const del = async (t: string, s: Sel, back: boolean, ts: number) => {
    const v = await texts(t);
    if (!v) return opaque(t, ts);
    const { a, b } = ord(s);
    if (!same(a, b)) return textOp(t, "replace", { a, b }, "", "other", ts);
    const line = v[a.p] ?? "";
    if (back) {
      if (a.o > 0) return textOp(t, "replace", { a: { p: a.p, o: word ? (bounds(line).filter((x) => x < a.o).pop() ?? 0) : a.o - 1 }, b: a }, "", "other", ts);
      if (a.p > 0) return word && st.track ? opaque(t, ts) : textOp(t, "replace", { a: { p: a.p - 1, o: v[a.p - 1]!.length }, b: a }, "", "other", ts);
      return;
    }
    if (a.o < line.length) return textOp(t, "replace", { a, b: { p: a.p, o: word ? (bounds(line).find((x) => x > a.o) ?? line.length) : a.o + 1 } }, "", "other", ts);
    if (a.p < v.length - 1) return word && st.track ? opaque(t, ts) : textOp(t, "replace", { a, b: { p: a.p + 1, o: 0 } }, "", "other", ts);
  };
  const fmtOp = async (t: string, s: Sel, f: Record<string, unknown>, ts: number) => {
    const v = await texts(t);
    if (!v) return opaque(t, ts);
    const before = cloneI(st);
    const { a, b } = ord(s);
    const para = f.kind === "algn" || f.kind === "bullet" || f.kind === "lnSpc";
    step((para ? { k: "pfmt", t, a, b } : { k: "fmt", t, a, b, f }) as Op, "other", t, ts, null, before);
  };
  const undo = () => {
    const g = groups.pop();
    if (!g) return;
    undone.push({ before: g.before, after: cloneI(st), g });
    st = cloneI(g.before);
    typing = false;
    ops.push({ k: "undo", d: groups.length });
    // r18 (review 17, finding 3): an undo the model cannot place leaves what it touches not followed, said in L14;
    // the rest stays compared. A soft step (typing after a pause near MERGE_MS) may have been one step with the typing
    // before it: the paragraph (PPTX: the shape) it went into is not followed, and the history from here is unsure.
    if (histUnsure || g.soft) unsure(g);
    if (g.soft) histUnsure = true;
  };
  const unsure = (g: (typeof groups)[number]) => {
    const t = word ? DOC : g.target;
    if (!t) return;
    const v = st.texts.get(t);
    if (word && g.end && g.end.p >= 0 && v && g.end.p < v.length && !histUnsure) {
      const nv = [...v];
      nv[g.end.p] = UNK;
      st.texts.set(t, nv);
      ops.push({ k: "unk", t, p: g.end.p, d: groups.length } as Op);
    } else {
      st.texts.set(t, null);
      ops.push({ k: "opaque", t, d: groups.length } as Op);
    }
    if (word) st.caret = null;
  };
  const redo = () => {
    const u = undone.pop();
    if (!u) return;
    // The editors put the undone entry itself back: typing right after a redo may merge into it.
    groups.push({ ...u.g, before: cloneI(st) });
    st = cloneI(u.after);
    typing = false;
    ops.push({ k: "redo", d: groups.length });
    if (histUnsure) unsure(u.g);
  };
  const slideStep = (op: Op | null, ts: number, change: () => void) => {
    const before = cloneI(st);
    change();
    step(op ?? ({ k: "opaque", parts: [] } as Op), "other", "", ts, null, before);
  };

  // A notice on screen is an editor refusal (EditRefused): the action of the input just before it changed nothing,
  // so the state goes back to the snapshot taken before that input (a key and its text input are one action).
  type Snap = { st: IState; ops: number; groups: typeof groups; undone: typeof undone; typing: boolean; fresh: number; clipN: number; clip: Clip; author: string; footN: number };
  const snap = (): Snap => ({ st: cloneI(st), ops: ops.length, groups: groups.map((g) => ({ ...g })), undone: [...undone], typing, fresh, clipN, clip, author, footN });
  let last: Snap | null = null;
  // The notice shown, and whether the input since it was shown could change the document: the shell writes the line
  // again on every state change, so the same text after a caret move is the old refusal, after an edit a new one.
  let shown = "", edit = false;
  const moves = (e: InputEvent) =>
    e.t === "p" || (e.t === "c" && ["setCaret", "find", "findNext", "clearFind", "focus"].includes(String(e.m))) || (e.t === "k" && /^(Arrow|Home|End|Page|Shift|Control|Alt|Meta|Escape)/.test(String(e.k)) && !/[cm]/.test(String(e.m ?? "")));
  /** The shell answered key event `e` with a command: the next input after it (other than its key up) is one, at once. */
  const shellCommand = (e: InputEvent) => {
    const i = events.indexOf(e);
    for (let j = i + 1; j < events.length; j++) {
      const n = events[j]!;
      if (n.t === "n") continue;
      return n.t === "c" && (Number(n.ts) || 0) - (Number(e.ts) || 0) < 300;
    }
    return false;
  };
  for (const e of events) {
    const ts = Number(e.ts) || 0;
    if (e.t === "n") {
      const d = String(e.d ?? "").trim(), again = d === shown && !edit;
      shown = d;
      edit = false;
      if (d && !again && last) {
        ({ st, typing, fresh, clipN, clip, author, footN } = last);
        st = cloneI(st);
        ops.length = last.ops;
        groups.splice(0, groups.length, ...last.groups.map((g) => ({ ...g })));
        undone = [...last.undone];
      }
      continue;
    }
    if (e.t !== "i") last = snap();
    // A composition update is not an edit the editor can refuse (it answers at the commit, "ime"): the shell writing
    // a refusal still on screen again while composing is a repeat.
    if (!moves(e) && !(e.t === "i" && e.it === "insertCompositionText")) edit = true;
    if (word) {
      // ---------- DOCX ----------
      if (!(e.t === "k" && /^(ArrowUp|ArrowDown|Shift|Control|Alt|Meta)$/.test(String(e.k))) && e.t !== "n") st.goalX = null;
      const sel = st.caret;
      const v0 = await texts(DOC);
      /** A place in a paragraph whose text is not known: the paragraph is known, the place in it is not. */
      if (sel && v0 && same(sel.a, sel.b) && v0[sel.b.p] === UNK) {
        st.lost = { p: sel.b.p, k: 0 };
        st.caret = null;
      }
      const lost = st.lost;
      // r18 (review 17, finding 2): with the caret in a known paragraph at an unknown place, typing there leaves only
      // that paragraph not followed; the rest of the body is still compared.
      const need = async (fn: (s: Sel) => Promise<void> | void, lostFn?: (l: { p: number; k: number }) => Promise<void> | void) => {
        if (st.caret) return fn(st.caret);
        if (lost && lostFn) return lostFn(lost);
        if (st.other) {
          // Another story: the body stays as it is; the editor's undo steps there are not modelled.
          histUnsure = true;
          return slideStep(null, ts, () => {});
        }
        return opaque(DOC, ts);
      };
      const typeLost = (d: string, kind: string) => async (l: { p: number; k: number }) => {
        if (/[\r\n]/.test(d)) return void opaque(DOC, ts);
        await markUnk(DOC, l.p, kind, ts);
        st.lost = { p: l.p, k: l.k + bounds(d).length - 1 };
      };
      const known = (p: Pos | null) => {
        st.lost = null;
        st.other = false;
        st.caret = p ? { a: p, b: p } : null;
      };
      /** A click's place (the shell's layout, recorder dom.ts): the paragraph whose text the layout shows. */
      const atPos = (at: unknown): Pos | null | "other" => {
        const x = at as { story?: string; txt?: string; ord?: number; n?: number; o?: number } | null | undefined;
        if (!x || typeof x.txt !== "string" || !v0) return null;
        if (x.story !== "body") return "other";
        const idx = v0.flatMap((t, i) => (t === x.txt ? [i] : []));
        if (idx.length !== x.n || x.ord === undefined || x.o === undefined || x.o > x.txt.length) return null;
        const p = idx[x.ord];
        return p === undefined ? null : { p, o: x.o };
      };
      /** The line starts of paragraph p, from the layout the recorder took with the key (null: not known). */
      const lineStarts = (e: InputEvent, p: number): number[] | null => {
        const ls = e.lines as { txt: string; ls: number[] }[] | undefined;
        if (!ls || !v0 || v0[p] === UNK) return null;
        if (v0[p] === "") return [0];
        const mine = v0.slice(0, p).filter((t) => t === v0[p]).length, all = v0.filter((t) => t === v0[p]).length;
        const theirs = ls.filter((l) => l.txt === v0[p]);
        return theirs.length === all ? (theirs[mine]?.ls ?? null) : null;
      };
      /**
       * The layout can be read after later keys were typed. When every paragraph only grew since (same count, each
       * model text a subsequence of the drawn one), the drawn first line break of paragraph p, mapped back to the model
       * text with the latest alignment, is at most where it was at the key (text added to the first line only moves
       * its break earlier). Returns that offset (Infinity: drawn on one line), or null when the texts do not fit.
       * shortcut: a later indent decrease could move the break later; a session with one is rare, its Home stays lost.
       */
      const grownFirstBreak = (e: InputEvent, p: number): number | null => {
        const ls = e.lines as { txt: string; ls: number[] }[] | undefined;
        if (!ls || !v0 || ls.length !== v0.length || v0.includes(UNK)) return null;
        const align = (a: string, b: string): number[] | null => {
          const at: number[] = new Array(a.length);
          let i = a.length - 1;
          for (let j = b.length - 1; j >= 0 && i >= 0; j--) if (b[j] === a[i]) at[i--] = j;
          return i < 0 ? at : null;
        };
        if (!v0.every((t, j) => align(t, ls[j]!.txt))) return null;
        const brk = ls[p]!.ls[1];
        if (brk === undefined) return Infinity;
        return align(v0[p]!, ls[p]!.txt)!.filter((j) => j < brk).length;
      };
      /**
       * Up and Down from the layout that went with the key (docx-editor vertical): the caret's x (kept over a run of
       * them), the next drawn line above or below, and on it the character boundary nearest that x. An empty paragraph
       * in between is a line of its own (offset 0). Null when the layout does not match the model.
       */
      const verticalPos = (ev: InputEvent, c: Pos, dir: 1 | -1): { pos: Pos; x: number } | null => {
        type Pc = [number, number, number, number, number, number, number, [number, number, number, number][]];
        const lay = ev.lay as { txt: string; pc: Pc[] }[] | undefined;
        if (!lay || !v0 || v0.includes(UNK)) return null;
        const count = (arr: string[], t: string) => arr.filter((x) => x === t).length;
        const ltxt = lay.map((l) => l.txt);
        const viewOf = (p: number) => {
          const t = v0[p]!, mine = count(v0.slice(0, p), t), theirs = ltxt.flatMap((x, i) => (x === t ? [i] : []));
          return theirs.length === count(v0, t) ? (theirs[mine] ?? -1) : -1;
        };
        const modelOf = (li: number) => {
          const t = ltxt[li]!, mine = count(ltxt.slice(0, li), t), ours = v0.flatMap((x, i) => (x === t ? [i] : []));
          return ours.length === count(ltxt, t) ? (ours[mine] ?? -1) : -1;
        };
        const L = viewOf(c.p);
        if (L < 0 || !lay[L]!.pc.length) return null;
        const pcs = lay[L]!.pc;
        const q = pcs.find((x) => x[5] <= c.o && c.o < x[5] + x[6]) ?? (c.o === pcs[pcs.length - 1]![5] + pcs[pcs.length - 1]![6] ? pcs[pcs.length - 1] : undefined);
        if (!q) return null;
        const cl = q[7].find((x) => x[0] === c.o - q[5]) ?? (c.o - q[5] === q[6] ? q[7][q[7].length - 1] : undefined);
        const x0 = cl ? q[1] + (c.o - q[5] === q[6] && cl[1] === q[6] ? cl[2] + cl[3] : cl[2]) : c.o === q[5] ? q[1] : q[1] + q[3];
        const goal = st.goalX ?? x0;
        const lines = [...new Map(lay.flatMap((l) => l.pc.map((x) => [`${x[0]}|${x[2].toFixed(1)}`, { page: x[0], y: x[2] }] as const))).values()].sort((a, b) => a.page - b.page || a.y - b.y);
        const k0 = lines.findIndex((l) => l.page === q[0] && Math.abs(l.y - q[2]) <= 0.5);
        if (k0 < 0) return null;
        const t = lines[k0 + dir];
        if (!t) return dir < 0 ? { pos: { p: c.p, o: 0 }, x: x0 } : { pos: { p: v0.length - 1, o: v0[v0.length - 1]!.length }, x: x0 };
        let best: { li: number; o: number; d: number } | null = null;
        lay.forEach((l, li) =>
          l.pc.forEach((x) => {
            if (x[0] !== t.page || Math.abs(x[2] - t.y) > 0.5) return;
            const cand: [number, number][] = x[7].length ? x[7].flatMap((k) => [[x[5] + k[0], x[1] + k[2]], [x[5] + k[1], x[1] + k[2] + k[3]]] as [number, number][]) : [[x[5], x[1]], [x[5] + x[6], x[1] + x[3]]];
            for (const [o, cx] of cand) if (!best || Math.abs(cx - goal) < best.d) best = { li, o, d: Math.abs(cx - goal) };
          }),
        );
        if (!best) return null;
        const b = best as { li: number; o: number; d: number };
        const p = modelOf(b.li);
        if (p < 0) return null;
        // An empty paragraph between the two (no drawn piece, a line of its own): the caret stops there first.
        for (let j = c.p + dir; dir > 0 ? j < p : j > p; j += dir) if (v0[j] === "") return { pos: { p: j, o: 0 }, x: goal };
        return { pos: { p, o: b.o }, x: goal };
      };
      if (e.t === "p" && e.tg === "docpage") {
        typing = false;
        const pos = atPos(e.at);
        if (pos === "other") {
          known(null);
          st.other = true;
        } else if (pos && e.shift && st.caret) st.caret = { a: st.caret.a, b: pos };
        else known(pos);
      } else if (e.t === "pu" && e.tg === "docpage") {
        // The end of a drag: the selection runs from where the button went down to here.
        const pos = atPos(e.at);
        if (pos && pos !== "other" && st.caret) st.caret = { a: st.caret.a, b: pos };
        else if (pos !== "other") known(null);
      } else if (e.t === "c") {
        const a = (e.a as unknown[]) ?? [];
        const m = String(e.m);
        if (m === "setCaret") {
          const pos = a[0] as { i: number; o: number } | undefined, anc = (a[1] as { i: number; o: number } | undefined) ?? pos;
          const v = v0;
          const clamp = (x: { i: number; o: number }): Pos => {
            const p = Math.max(0, Math.min((v?.length ?? 1) - 1, Math.trunc(x.i)));
            return { p, o: Math.max(0, Math.min(v?.[p]?.length ?? 0, Math.trunc(x.o))) };
          };
          known(null);
          st.caret = pos && anc ? { a: clamp(anc), b: clamp(pos) } : null;
          typing = false;
        } else if (m === "format") await need((s) => (same(s.a, s.b) ? undefined : fmtOp(DOC, s, { kind: String(a[0]).slice(2), prop: a[0] }, ts)));
        else if (m === "setTrackChanges") {
          st.track = !!a[0];
          if (typeof a[1] === "string" && a[1].trim()) author = a[1].trim();
          ops.push({ k: "track", author, on: st.track });
        } else if (m === "insertFootnote") {
          const id = String(footBase + ++footN);
          slideStep({ k: "footnote", id, text: String(a[0] ?? "") }, ts, () => {});
        } else if (m === "editFootnote") slideStep({ k: "footnote", id: String(a[0]), text: String(a[1] ?? "") }, ts, () => {});
        else if (m === "replyComment") slideStep({ k: "reply", parent: String(a[0]), text: String(a[1] ?? "") }, ts, () => {});
        // Rejecting a revision takes its text back (an inserted paragraph mark too): not modelled, the body is not followed.
        else if (m === "resolveRevision" && a[1] === false) opaque(DOC, ts);
        else if (["addComment", "editComment", "deleteComment", "resolveComment", "resizePicture", "setPictureAlt", "resolveRevision", "setParagraph", "indentBy"].includes(m)) slideStep(null, ts, () => {}); // no text or run format changes
        else if (["setCharacter", "setLink"].includes(m)) {
          // A run format the model does not compute (font, size, colour, a link): the selection's paragraphs.
          const s = st.caret;
          if (!s) opaque(DOC, ts);
          else {
            const o = ord(s);
            for (let p = o.a.p; p <= o.b.p; p++) await markUnk(DOC, p, "other", ts);
            st.caret = s;
          }
        }
        else if (m === "undo") undo();
        else if (m === "redo") redo();
        else if (["find", "findNext", "clearFind"].includes(m)) {
          if (m !== "clearFind") known(null);
        } else if (m === "insertImage") {
          const sha = (a[0] as { sha?: string } | undefined)?.sha;
          if (sha) ops.push({ k: "insert-picture", sha });
          opaque(DOC, ts);
          known(null);
        } else {
          opaque(DOC, ts);
          known(null);
        }
      } else if (e.t === "k" && e.tg === "docx" && !e.ime) {
        const k = String(e.k), mods = String(e.m ?? ""), mod = /[cm]/.test(mods), shift = mods.includes("s"), alt = mods.includes("a");
        const v = v0;
        const caret = st.caret;
        const lowk = k.toLowerCase();
        if (mod && !alt && lowk === "z" && !shift) undo();
        else if (mod && !alt && ((lowk === "z" && shift) || lowk === "y")) redo();
        else if (mod && !alt && !shift && ["b", "i", "u"].includes(lowk)) await need((s) => (same(s.a, s.b) ? undefined : fmtOp(DOC, s, { kind: lowk, prop: `w:${lowk}` }, ts)));
        else if (k === "Enter") {
          if (mod && !shift && !alt) {
            // Ctrl+Enter: a page break at the caret, the rest on the next page: a split; the first half holds the break.
            await need(
              async (s) => {
                await textOp(DOC, "split", s, "", "other", ts);
                const c = st.caret as Sel | null;
                if (c && c.b.p > 0) {
                  const nv = [...(st.texts.get(DOC) ?? [])];
                  nv[c.b.p - 1] = UNK;
                  st.texts.set(DOC, nv);
                  ops.push({ k: "unk", t: DOC, p: c.b.p - 1, d: groups.length } as Op);
                }
              },
              async (l) => {
                await markUnk(DOC, l.p, "other", ts, true);
                st.lost = { p: l.p + 1, k: 0 };
              },
            );
          } else if (mod || alt) await need(async (s) => known(s.b), async () => known(null));
          else
            await need(
              async (s) => {
                // docx-editor enter(): Enter in a numbered paragraph left empty ends the list there (no new paragraph).
                const o = ord(s), v = v0 ?? [];
                const left = o.a.p === o.b.p && v[o.a.p] !== UNK ? (v[o.a.p] ?? "").slice(0, o.a.o) + (v[o.b.p] ?? "").slice(o.b.o) : null;
                if (left === "" && st.flags[o.a.p]?.list) {
                  if (!same(o.a, o.b)) await textOp(DOC, "replace", s, "", "other", ts);
                  else slideStep(null, ts, () => {});
                  st.flags[o.a.p] = { ...st.flags[o.a.p], list: false };
                  return;
                }
                return textOp(DOC, "split", s, "", "other", ts);
              },
              async (l) => {
                await markUnk(DOC, l.p, "other", ts, true);
                st.lost = { p: l.p + 1, k: 0 };
              },
            );
        } else if (k === "Backspace" || k === "Delete") {
          const back = k === "Backspace";
          if (mod && caret && v && !revised) {
            // Ctrl+Backspace / Ctrl+Delete: to the word bound (docx-editor deleteKey with horizontal(word)).
            const s = caret, c = s.b, line = v[c.p] ?? "";
            if (!same(s.a, s.b)) await textOp(DOC, "replace", s, "", "other", ts);
            else if (line === UNK) {
              st.lost = { p: c.p, k: 0 };
              st.caret = null;
              await markUnk(DOC, c.p, "other", ts);
            } else if ((back && c.o === 0) || (!back && c.o >= line.length)) await del(DOC, s, back, ts);
            else {
              const wb = wordBounds(line);
              const to = back ? ([...wb].reverse().find((x) => x < c.o) ?? 0) : (wb.find((x) => x > c.o) ?? line.length);
              // How far the word reaches is not known where the ICU rules differ: the paragraph is not followed.
              const far = back ? ([...wb].reverse().find((x) => x < to) ?? 0) : (wb.find((x) => x > to) ?? line.length);
              if (icuUnsure(line, to, c.o) || icuUnsure(line, to, far)) {
                await markUnk(DOC, c.p, "other", ts);
                st.caret = null;
                st.lost = { p: c.p, k: 0 };
              } else await textOp(DOC, "replace", { a: { p: c.p, o: Math.min(to, c.o) }, b: { p: c.p, o: Math.max(to, c.o) } }, "", "other", ts);
            }
          } else if (mod) {
            opaque(DOC, ts);
            known(null);
          } else
            await need(
              (s) => del(DOC, s, back, ts),
              async (l) => {
                if (!back || l.k <= 0) return void opaque(DOC, ts);
                await markUnk(DOC, l.p, "other", ts);
                st.lost = { p: l.p, k: l.k - 1 };
              },
            );
        } else if (k === "Tab") {
          // docx-editor: in a cell the next cell; in a numbered paragraph its level; else a tab character.
          const p = caret ? caret.b.p : lost ? lost.p : -1;
          const f = st.flags[p] ?? {};
          if (p < 0) known(null);
          else if (f.cell) known(null);
          else if (f.list) slideStep(null, ts, () => {});
          else if (!shift) await need((s) => textOp(DOC, "replace", s, "\t", "type", ts), typeLost("\t", "type"));
        } else if ((k === "ArrowLeft" || k === "ArrowRight") && !alt) {
          typing = false;
          const dir = k === "ArrowLeft" ? -1 : 1;
          // shortcut: in a document with tracked insertions or deletions the editor's caret steps over revision text
          // the model does not count the same way; the caret is then not known until the next click or setCaret.
          if (revised) known(null);
          else if (lost) {
            if (!shift && !mod && dir < 0 && lost.k > 0) st.lost = { p: lost.p, k: lost.k - 1 };
            else known(null);
          } else if (caret && v) {
            const s = caret;
            if (!shift && !same(s.a, s.b)) {
              const o = ord(s);
              st.caret = dir < 0 ? { a: o.a, b: o.a } : { a: o.b, b: o.b };
            } else {
              const c = s.b, line = v[c.p] ?? "";
              let n: Pos = c;
              const at0 = dir < 0 && c.o === 0, atEnd = dir > 0 && c.o >= line.length;
              if (at0) n = c.p > 0 ? { p: c.p - 1, o: v[c.p - 1] === UNK ? -1 : v[c.p - 1]!.length } : c;
              else if (atEnd && line !== UNK) n = c.p < v.length - 1 ? { p: c.p + 1, o: 0 } : c;
              else if (line === UNK) n = { p: c.p, o: -1 };
              else if (mod) {
                const wb = wordBounds(line);
                n = { p: c.p, o: dir > 0 ? (wb.find((x) => x > c.o) ?? line.length) : ([...wb].reverse().find((x) => x < c.o) ?? 0) };
                const far = dir > 0 ? (wb.find((x) => x > n.o) ?? line.length) : ([...wb].reverse().find((x) => x < n.o) ?? 0);
                if (icuUnsure(line, c.o, n.o) || icuUnsure(line, n.o, far)) n = { p: c.p, o: -1 };
              } else n = { p: c.p, o: dir < 0 ? (bounds(line).filter((x) => x < c.o).pop() ?? 0) : (bounds(line).find((x) => x > c.o) ?? line.length) };
              if (n.o < 0) {
                if (shift) known(null);
                else {
                  st.caret = null;
                  st.lost = { p: n.p, k: 0 };
                }
              } else st.caret = { a: shift ? s.a : n, b: n };
            }
          }
        } else if (k === "Home" || k === "End") {
          typing = false;
          if (mod && v) {
            const last = v.length - 1;
            const n: Pos = k === "Home" ? { p: 0, o: 0 } : { p: last, o: v[last] === UNK ? -1 : v[last]!.length };
            if (n.o < 0) shift ? known(null) : ((st.caret = null), (st.lost = { p: last, k: 0 }));
            else st.caret = { a: shift && caret ? caret.a : n, b: n };
          } else if (caret && v) {
            // The line the caret is on, from the layout: Home goes to its start, End to its end (docx-editor lineEdge).
            const c = caret.b, ls = lineStarts(e, c.p);
            const j = ls ? ls.filter((x) => x <= c.o).length - 1 : -1;
            const g = ls ? null : grownFirstBreak(e, c.p);
            const edge =
              ls && j >= 0 && !(c.o === ls[j] && j > 0)
                ? k === "Home"
                  ? ls[j]!
                  : (ls[j + 1] ?? v[c.p]!.length)
                : g === null || v[c.p] === UNK
                  ? null
                  : k === "Home" && c.o < g
                    ? 0
                    : k === "End" && g === Infinity
                      ? v[c.p]!.length
                      : null;
            if (edge !== null) st.caret = { a: shift ? caret.a : { p: c.p, o: edge }, b: { p: c.p, o: edge } };
            else if (shift) known(null);
            else {
              st.caret = null;
              st.lost = { p: c.p, k: 0 };
            }
          } else if (lost && !shift) st.lost = { p: lost.p, k: 0 };
          else known(null);
        } else if ((k === "ArrowUp" || k === "ArrowDown") && !mod && !alt && !shift && caret && same(caret.a, caret.b) && verticalPos(e, caret.b, k === "ArrowUp" ? -1 : 1)) {
          typing = false;
          const goal = st.goalX;
          const r = verticalPos(e, caret.b, k === "ArrowUp" ? -1 : 1)!;
          known(r.pos);
          st.goalX = goal ?? r.x;
        } else if ((k === "ArrowUp" || k === "ArrowDown") && !mod && !alt) {
          typing = false;
          // The line above or below: in this paragraph unless the caret is on its first (last) line, then the
          // neighbour's; where in that line is not known (it depends on x).
          const c = caret?.b, ls = c ? lineStarts(e, c.p) : null;
          if (!c || !ls || !v || shift) known(null);
          else {
            const j = ls.filter((x) => x <= c.o).length - 1;
            if (c.o === ls[j] && j > 0) known(null);
            else {
              const p = k === "ArrowUp" ? (j > 0 ? c.p : c.p - 1) : j < ls.length - 1 ? c.p : c.p + 1;
              if (p < 0) known({ p: 0, o: 0 });
              else if (p >= v.length) known({ p: v.length - 1, o: v[v.length - 1] === UNK ? 0 : v[v.length - 1]!.length });
              else {
                st.caret = null;
                st.lost = { p, k: 0 };
              }
            }
          }
        } else if (/^(Page)/.test(k)) known(null);
        else if (mod && !alt && lowk === "a") {
          const last = (v?.length ?? 1) - 1;
          if (v && v[last] !== UNK) st.caret = { a: { p: 0, o: 0 }, b: { p: last, o: v[last]!.length } };
          else known(null);
        } else if (mod && shift && (k === "*" || k === "8")) slideStep(null, ts, () => {}); // a list on and off: paragraph properties only
        else if (mod && ["=", "-", "0", "+"].includes(k)) {
          // the browser's zoom: the document does not change
        } else if (mod && !/^(Control|Shift|Alt|Meta)$/.test(k) && !["c", "x", "v", "f", "p", "s", "h"].includes(lowk) && shellCommand(e)) {
          // The shell runs this shortcut as a command (Ctrl+E: setParagraph), which the log holds next: that is modelled.
        } else if (mod && !/^(Control|Shift|Alt|Meta)$/.test(k) && !["c", "x", "v", "f", "p", "s", "h"].includes(lowk)) {
          // r18: a shortcut the model does not know (alignment, a style, a font size): the paragraphs it may have
          // changed are not followed, and whether it made an undo step is not known.
          const s = st.caret ?? (lost ? { a: { p: lost.p, o: 0 }, b: { p: lost.p, o: 0 } } : null);
          if (!s) opaque(DOC, ts);
          else {
            const o = ord(s);
            for (let p = o.a.p; p <= o.b.p; p++) await markUnk(DOC, p, "other", ts);
            if (st.caret && v) st.caret = s;
          }
          histUnsure = true;
        } else if (mod && ["f", "h"].includes(lowk)) known(null);
      } else if (e.t === "i" && e.tg === "docx") {
        const it = String(e.it), d = String(e.d ?? "");
        if ((it === "insertText" || it === "insertReplacementText") && d) await need((s) => textOp(DOC, "replace", s, d, it === "insertText" ? "type" : "other", ts), typeLost(d, it === "insertText" ? "type" : "other"));
      } else if (e.t === "ime" && e.tg === "docx") {
        const d = String(e.d ?? "");
        if (d) await need((s) => textOp(DOC, "replace", s, d, "other", ts), typeLost(d, "other"));
      } else if (e.t === "paste" && e.tg === "docx") {
        if (Number(e.files) > 0) {
          for (const sha of Array.isArray(e.shas) ? e.shas : []) ops.push({ k: "insert-picture", sha: String(sha) });
          opaque(DOC, ts);
          known(null);
        } else if (e.d) await need((s) => textOp(DOC, "replace", s, String(e.d), "other", ts), typeLost(String(e.d), "other"));
      } else if (e.t === "cut" && e.tg === "docx") await need((s) => (same(s.a, s.b) ? undefined : textOp(DOC, "replace", s, "", "other", ts)));
      continue;
    }
    // ---------- PPTX ----------
    if (e.t === "p") lostFrames.clear();
    const s = (e.s as Sel | null | undefined) ?? null;
    const tg = String(e.tg ?? "");
    if (e.t === "k") {
      const k = String(e.k), mods = String(e.m ?? ""), mod = /[cm]/.test(mods), shift = mods.includes("s");
      if (e.ime) continue;
      if (mod && !mods.includes("a") && k.toLowerCase() === "z" && !shift) undo();
      else if (mod && !mods.includes("a") && ((k.toLowerCase() === "z" && shift) || k.toLowerCase() === "y")) redo();
      else if (tg === "box" && k === "Tab" && /@\d+,\d+$/.test(String(e.sh ?? ""))) {
        // Tab in a table cell goes to the next cell (or adds a row): which one is not modelled. A move to another cell
        // is no undo step of the editor's, a new row is one: the frame's text is not followed, with no step of its own,
        // and the undo history from here is unsure (an undo after it leaves what it touches not followed).
        lostFrames.add(String(e.sh).replace(/@.*$/, ""));
        const t = target(e);
        st.texts.set(t, null);
        ops.push({ k: "opaque", t, d: groups.length } as Op);
        histUnsure = true;
        typing = false;
      } else if (tg === "box" && k === "Tab" && !mod && !shift && s) await textOp(target(e), "replace", s, "\t", "type", ts);
      else if (tg === "page" && e.sh && (/^Arrow/.test(k) || k === "Delete" || k === "Backspace" || (mod && k.toLowerCase() === "d"))) opaque(null, ts, [slidePart(e.sl)], String(e.sh));
      continue;
    }
    if (e.t === "i" && tg === "box") {
      const it = String(e.it), d = String(e.d ?? ""), t = target(e);
      if (!s) {
        if (it.startsWith("insert") || it.startsWith("delete")) opaque(t, ts);
        continue;
      }
      if (it === "insertText") {
        if (d) await textOp(t, "replace", s, d, "type", ts);
      } else if (it === "insertReplacementText" || it === "insertFromPaste" || it === "insertFromDrop") await textOp(t, "replace", s, d, "other", ts);
      else if (it === "insertParagraph") await textOp(t, "split", s, "", "other", ts);
      else if (it === "insertLineBreak") await textOp(t, "br", s, "", "other", ts);
      else if (it.startsWith("delete")) {
        const r = e.r as Sel | undefined;
        if (r) await textOp(t, "replace", r, "", "other", ts);
        else await del(t, s, it.includes("Backward"), ts);
      } else if (it === "historyUndo") undo();
      else if (it === "historyRedo") redo();
      else if (it === "formatBold" || it === "formatItalic" || it === "formatUnderline") await fmtOp(t, s, { kind: it === "formatBold" ? "b" : it === "formatItalic" ? "i" : "u" }, ts);
      else if (!/Composition/.test(it)) opaque(t, ts);
      continue;
    }
    if (e.t === "ime" && tg === "box") {
      const d = String(e.d ?? "");
      if (d && s) await textOp(target(e), "replace", s, d, "other", ts);
      continue;
    }
    if (e.t === "paste" && Array.isArray(e.shas) && e.shas.length) {
      for (const sha of e.shas) ops.push({ k: "insert-picture", sha: String(sha) });
      opaque(null, ts, [slidePart(e.sl)]);
      continue;
    }
    if (e.t !== "c") continue;
    const a = (e.a as unknown[]) ?? [];
    const m = String(e.m);
    const cur = Math.max(0, Math.min(st.slides.length - 1, Number(e.sl) || 0));
    if (m === "format") {
      const f = (a[0] ?? {}) as Record<string, unknown>;
      if (tg === "box" && s) await fmtOp(target(e), s, f, ts);
      else if (e.sh) {
        const t = target(e), v = await texts(t);
        if (!v) opaque(t, ts);
        else await fmtOp(t, { a: { p: 0, o: 0 }, b: { p: v.length - 1, o: v[v.length - 1]!.length } }, f, ts);
      }
    } else if (m === "undo") undo();
    else if (m === "redo") redo();
    else if (m === "duplicateSlide") {
      const i = a[0] === undefined || a[0] === null ? cur : Number(a[0]);
      const from = st.slides[i];
      if (!from) continue;
      const to = `@new${++fresh}`;
      slideStep({ k: "dup", from, to }, ts, () => {
        const c = st.created.get(from);
        st.created.set(to, { src: c ? c.src : from, ...(c?.layout ? { layout: c.layout } : {}) });
        for (const [k, v] of [...st.texts]) if (partOf(k) === from) st.texts.set(`${to}#${k.slice(k.lastIndexOf("#") + 1)}`, v ? [...v] : null);
        st.slides.splice(i + 1, 0, to);
      });
    } else if (m === "addSlide") {
      const from = st.slides[cur];
      const c = from ? st.created.get(from) : undefined;
      const layout = typeof a[0] === "string" && a[0] ? a[0] : (c?.layout ?? (c?.src ? await layoutOf(readO, c.src) : from ? await layoutOf(readO, from) : null));
      if (!layout) continue;
      const to = `@new${++fresh}`;
      slideStep({ k: "add-slide", to, layout }, ts, () => {
        st.created.set(to, { src: null, layout });
        st.slides.splice(cur + 1, 0, to);
      });
    } else if (m === "copy") {
      if (a[0] === "slide") {
        const i = a[1] === undefined || a[1] === null ? cur : Number(a[1]);
        const id = `clip${++clipN}`;
        const from = st.slides[i];
        if (from) {
          const c = st.created.get(from);
          clip = { kind: "slide", id, src: c ? c.src : from, ...(c?.layout ? { layout: c.layout } : {}), texts: [...st.texts].filter(([k]) => partOf(k) === from).map(([k, v]) => [k.slice(k.lastIndexOf("#") + 1), v ? [...v] : null]) };
          ops.push({ k: "copy-slide", part: from, clip: id });
        }
      } else clip = { kind: "other" };
    } else if (m === "paste") {
      if (clip?.kind === "slide") {
        const c = clip, to = `@new${++fresh}`;
        slideStep({ k: "paste-slide", to, clip: c.id }, ts, () => {
          st.created.set(to, { src: c.src, ...(c.layout ? { layout: c.layout } : {}) });
          for (const [sh, v] of c.texts) st.texts.set(`${to}#${sh}`, v ? [...v] : null);
          st.slides.splice(cur + 1, 0, to);
        });
      } else opaque(null, ts, [slidePart(cur)]);
    } else if (m === "deleteSlide") {
      const i = a[0] === undefined || a[0] === null ? cur : Number(a[0]);
      slideStep(null, ts, () => void st.slides.splice(i, 1));
    } else if (m === "moveSlide") {
      const [from, to] = [Number(a[0]), Number(a[1])];
      slideStep(null, ts, () => void st.slides.splice(to, 0, ...st.slides.splice(from, 1)));
    } else if (m === "insertImage") {
      const sha = (a[0] as { sha?: string } | undefined)?.sha;
      if (sha) ops.push({ k: "insert-picture", sha });
      opaque(null, ts, [slidePart(cur)]);
    } else if (["setAltText", "setColor", "addShape", "addTextBox", "zOrder", "duplicateSelected", "deleteSelected", "onClipboard", "editNotes"].includes(m)) {
      opaque(null, ts, [slidePart(cur)], m === "addShape" || m === "addTextBox" || m === "onClipboard" || m === "editNotes" ? undefined : e.sh ? String(e.sh) : undefined);
    }
  }

  // The created slides by the names the saved file gives them: by their place in the saved slide order.
  if (!word && fresh) {
    const saved = await slideOrder(readS);
    const names = new Map<string, string>();
    if (saved.length === st.slides.length) {
      st.slides.forEach((e, i) => {
        if (e.startsWith("@new")) names.set(e, saved[i]!);
        else if (e !== saved[i]) problems.push(`ppt/presentation.xml: slide ${i + 1} is ${saved[i]}, the operations put ${e} there`);
      });
    } else problems.push(`ppt/presentation.xml: ${saved.length} slides, the operations leave ${st.slides.length}`);
    const sub = (x: string) => x.replace(/@new\d+/g, (n) => names.get(n) ?? n);
    for (const op of ops) for (const k of ["t", "from", "to", "part"] as const) if (typeof (op as unknown as Record<string, unknown>)[k] === "string") (op as unknown as Record<string, unknown>)[k] = sub((op as unknown as Record<string, string>)[k]!);
    for (const op of ops) if (op.k === "opaque" && op.parts) op.parts = op.parts.map(sub);
    // A slide the save does not hold any more (deleted): its ops stay, its checks find no part.
  }
  return { ops, problems };
}
