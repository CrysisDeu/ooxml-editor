/**
 * The body story of word/document.xml as a flat list of paragraphs (body,
 * table cells, content controls), each a source range of the current text,
 * plus the block tree used to line paragraphs up with the viewer's model.
 *
 * Text boxes (w:txbxContent) are inside a run of their host paragraph and are
 * not listed: their paragraphs are copied verbatim with the host.
 */
import { indexXml, type XmlElementSpan, type XmlIndex } from "@ooxml-editor/opc-patch";
import { parsePara, type Para } from "./para.js";

export interface ParaRef {
  start: number;
  end: number;
  /** Index of the parent element in the index this list was built from; equal ids = siblings. */
  parent: number;
  /** Index of the enclosing w:tc, or of w:body: content controls and other wrappers are looked through. */
  container: number;
  /**
   * The original paragraph this one continues, as its L11 key: `p:<n>` (leaf
   * paragraph n of the original part) or `host:<n>` (text-box anchor n); null
   * for a paragraph an edit created.
   */
  origin?: string | null;
  /** Kinds of edit on this paragraph: "rpr" (B/I/U), "ppr" (lists), "pp:<prop>" / "rp:<prop>" (f3 formatting), "text" (anything else). */
  marks?: string[];
}

export type Block = { kind: "p"; i: number } | { kind: "tbl"; rows: Block[][][] };

const BLOCK_WRAPPERS = new Set(["w:sdt", "w:sdtContent", "w:customXml", "w:ins", "w:del", "w:moveTo", "w:moveFrom", "w:smartTag"]);

export interface Story {
  paras: ParaRef[];
  blocks: Block[];
}

/** Read the body's paragraphs and blocks (rules from the spike's xmlBlocks). */
/** `root`: w:body for document.xml, w:hdr / w:ftr for a header or footer part. */
export function readStory(idx: XmlIndex, root = "w:body"): Story {
  const body = idx.elements.find((e) => e.name === root);
  if (!body) {
    // Review 8, finding 14: WordprocessingML under another prefix (pandoc's ns0:) is read by
    // the viewer, but the editor names elements w:…; say so instead of "no w:body".
    const other = idx.elements.find((e) => e.name.endsWith(":" + root.slice(2)));
    throw new Error(other ? `this document writes WordprocessingML with the prefix ${other.name.split(":")[0]}: and editing supports w: only` : `no ${root} element`);
  }
  const paras: ParaRef[] = [];
  const visit = (el: XmlElementSpan, container: number): Block[] => {
    const out: Block[] = [];
    for (const c of idx.children(el)) {
      if (c.name === "w:p") {
        out.push({ kind: "p", i: paras.length });
        paras.push({ start: c.start, end: c.end, parent: el.index, container });
      } else if (c.name === "w:tbl") {
        const rows = idx
          .children(c)
          .filter((x) => x.name === "w:tr")
          .map((tr) =>
            idx
              .children(tr)
              .flatMap((tc) => {
                if (tc.name === "w:tc") return [tc];
                if (tc.name === "w:sdt") {
                  const sc = idx.children(tc).find((x) => x.name === "w:sdtContent");
                  return sc ? idx.children(sc).filter((x) => x.name === "w:tc") : [];
                }
                return [];
              })
              .map((tc) => visit(tc, tc.index)),
          );
        out.push({ kind: "tbl", rows });
      } else if (BLOCK_WRAPPERS.has(c.name)) out.push(...visit(c, container));
    }
    return out;
  };
  return { paras, blocks: visit(body, body.index) };
}

/**
 * Text + paragraph list, kept in step by every edit, plus what the edits did:
 * which original paragraphs they changed or removed (`touched`), which
 * paragraphs they created (origin null) and which tables got rows. The L11
 * declaration is built from this record, never from a diff of the texts.
 */
export interface DocOps {
  touched: string[];
  /** Original w:tbl position (document order) -> rows added at its end. */
  rows: Record<string, number>;
  /** f3 keys of what the edits added or resolved by id: rev:<w:id>, comment:<w:id>, link:<r:id>, drawing:<id>. */
  keys: string[];
  /** Table operation log by original w:tbl position (table.ts keys), tables added, and each current w:tbl's original position (null: new). */
  tbl: Record<string, string[]>;
  newTables: number;
  tables: (number | null)[] | null;
}

const copyOps = (o: DocOps): DocOps => ({ touched: [...o.touched], rows: { ...o.rows }, keys: [...(o.keys ?? [])], tbl: Object.fromEntries(Object.entries(o.tbl ?? {}).map(([k, v]) => [k, [...v]])), newTables: o.newTables ?? 0, tables: o.tables ? [...o.tables] : null });

export class DocText {
  text: string;
  paras: ParaRef[];
  ops: DocOps = { touched: [], rows: {}, keys: [], tbl: {}, newTables: 0, tables: null };
  private cache = new Map<number, Para>();

  constructor(text: string, paras: ParaRef[]) {
    this.text = text;
    this.paras = paras.map((p) => ({ ...p }));
  }

  static read(text: string): { doc: DocText; story: Story; idx: XmlIndex } {
    const idx = indexXml(text);
    const story = readStory(idx);
    return { doc: new DocText(text, story.paras), story, idx };
  }

  src(i: number): string {
    const r = this.paras[i]!;
    return this.text.slice(r.start, r.end);
  }

  para(i: number): Para {
    let p = this.cache.get(i);
    if (!p || p.src !== this.src(i)) {
      p = parsePara(this.src(i));
      this.cache.set(i, p);
    }
    return p;
  }

  /** Record an f3 key (rev:<id>, comment:<id>, …) once. */
  key(k: string): void {
    if (!this.ops.keys.includes(k)) this.ops.keys.push(k);
  }

  private touch(origin: string | null | undefined): void {
    if (origin && !this.ops.touched.includes(origin)) this.ops.touched.push(origin);
  }

  /**
   * Replace paragraphs [i, j] by new paragraph sources (same parent). The
   * first new paragraph continues paragraph i (keeps its origin, takes every
   * mark of i..j); the others are new. Every origin in i..j is recorded as
   * changed (or removed). `mark` records a property edit on the result.
   */
  /**
   * `edit`: the text edit inside one paragraph, when the caller knows it (characters [a, b) became `len` new ones);
   * without it the selections move by a diff of the texts, which cannot tell where text typed next to the same
   * characters went (review 15, finding 11).
   */
  replace(i: number, j: number, srcs: string[], mark?: string, edit?: { a: number; b: number; len: number }): void {
    const first = this.paras[i]!, last = this.paras[j]!;
    for (let k = i; k <= j; k++) this.touch(this.paras[k]!.origin);
    // Review 14, finding 3: a format's selection (`<kind>@<a>-<b>`) moves with a later edit of its paragraph's text;
    // when paragraphs split or join it becomes the whole paragraph (shortcut: the offsets would cross paragraphs).
    let kept = this.paras.slice(i, j + 1).flatMap((p) => p.marks ?? []);
    if (kept.some((m) => m.includes("@")))
      kept = i === j && srcs.length === 1 ? moveRanges(kept, parsePara(this.text.slice(first.start, first.end)).text, parsePara(srcs[0]!).text, edit) : kept.map((m) => m.replace(/@\d+-\d+$/, ""));
    const marks = [...new Set(kept.concat(mark ? [mark] : ["text"]))];
    const insert = srcs.join("");
    this.text = this.text.slice(0, first.start) + insert + this.text.slice(last.end);
    const delta = insert.length - (last.end - first.start);
    const fresh: ParaRef[] = [];
    let at = first.start;
    srcs.forEach((s, k) => {
      // A paragraph split off takes the formatting kinds of the one it comes from (its w:pPr / w:rPr are a copy, so
      // Enter after a list ended there carries "ppr"; the r18 property test, held Enter): not the selections (@).
      fresh.push({ start: at, end: at + s.length, parent: first.parent, container: first.container, origin: k === 0 ? (first.origin ?? null) : null, marks: k === 0 ? marks : marks.filter((m) => m !== "text" && !m.includes("@")) });
      at += s.length;
    });
    this.shift(j + 1, delta);
    this.paras.splice(i, j - i + 1, ...fresh);
    this.cache.clear();
  }

  /**
   * Insert raw XML at text offset `at` (between paragraphs, e.g. a new table
   * row) holding new paragraphs at the given offsets inside `insert`; they go
   * after paragraph `after` in the list. No original paragraph is touched.
   */
  insertRaw(at: number, insert: string, paraSpans: { start: number; end: number }[], after: number, ref: { parent: number; container: number }): void {
    this.text = this.text.slice(0, at) + insert + this.text.slice(at);
    this.shift(after + 1, insert.length);
    const fresh = paraSpans.map((p) => ({ start: at + p.start, end: at + p.end, parent: ref.parent, container: ref.container, origin: null, marks: [] }));
    this.paras.splice(after + 1, 0, ...fresh);
    this.cache.clear();
  }

  /**
   * Replace the text [start, end), which holds whole paragraphs only (a table), by
   * `insert`. Its paragraphs (`spans`, offsets inside `insert`, in order) continue the
   * old paragraphs `from[k]` (same origin and marks; null: a new paragraph). Old
   * paragraphs of the range that no new one continues are recorded as changed (gone).
   */
  rewrite(start: number, end: number, insert: string, spans: { start: number; end: number }[], from: (number | null)[]): void {
    const inRange = this.paras.map((p, i) => [p, i] as const).filter(([p]) => p.start >= start && p.end <= end).map(([, i]) => i);
    if (!inRange.length) throw new Error("rewrite: no paragraph in the range");
    const lo = inRange[0]!, hi = inRange[inRange.length - 1]!;
    const kept = new Set(from.filter((x): x is number => x !== null));
    for (const i of inRange) if (!kept.has(i)) this.touch(this.paras[i]!.origin);
    const fresh: ParaRef[] = spans.map((s, k) => {
      const old = from[k] != null ? this.paras[from[k]!]! : null;
      return { start: start + s.start, end: start + s.end, parent: old?.parent ?? -1, container: old?.container ?? -1, origin: old ? (old.origin ?? null) : null, marks: old ? [...(old.marks ?? [])] : [] };
    });
    this.text = this.text.slice(0, start) + insert + this.text.slice(end);
    this.shift(hi + 1, insert.length - (end - start));
    this.paras.splice(lo, hi - lo + 1, ...fresh);
    this.cache.clear();
  }

  private shift(from: number, delta: number): void {
    for (let k = from; k < this.paras.length; k++) {
      const r = this.paras[k]!;
      this.paras[k] = { ...r, start: r.start + delta, end: r.end + delta };
    }
  }

  /** After a full re-read of the same text: new offsets and ids, same origins and marks. */
  reindex(paras: ParaRef[]): void {
    if (paras.length !== this.paras.length) throw new Error(`paragraph list out of step: ${paras.length} read, ${this.paras.length} tracked`);
    this.paras = paras.map((p, k) => ({ ...p, origin: this.paras[k]!.origin ?? null, marks: this.paras[k]!.marks ?? [] }));
    this.cache.clear();
  }

  snapshot(): { text: string; paras: ParaRef[]; ops: DocOps } {
    return { text: this.text, paras: this.paras.map((p) => ({ ...p, marks: [...(p.marks ?? [])] })), ops: copyOps(this.ops) };
  }

  restore(s: { text: string; paras: ParaRef[]; ops?: DocOps }): void {
    this.text = s.text;
    this.paras = s.paras.map((p) => ({ ...p, marks: [...(p.marks ?? [])] }));
    if (s.ops) this.ops = copyOps(s.ops);
    this.cache.clear();
  }
}

/** Leaf paragraphs (no w:p inside) and text-box anchor paragraphs of a whole part, in document order. */
export function paragraphKinds(idx: XmlIndex): { leaves: XmlElementSpan[]; hosts: XmlElementSpan[] } {
  const ps = idx.elements.filter((e) => e.name === "w:p");
  const inner = (p: XmlElementSpan) => ps.some((q) => q !== p && q.start > p.start && q.end < p.end);
  const leaves: XmlElementSpan[] = [], hosts: XmlElementSpan[] = [];
  for (const p of ps) (inner(p) ? hosts : leaves).push(p);
  return { leaves, hosts };
}

/** Give every paragraph of a freshly opened part its origin key. */
export function assignOrigins(idx: XmlIndex, paras: ParaRef[]): Map<string, string> {
  const { leaves, hosts } = paragraphKinds(idx);
  const leafAt = new Map(leaves.map((p, n) => [p.start, n]));
  const hostAt = new Map(hosts.map((p, n) => [p.start, n]));
  const src = new Map<string, string>();
  for (const r of paras) {
    const n = leafAt.get(r.start), h = hostAt.get(r.start);
    r.origin = n != null ? `p:${n}` : h != null ? `host:${h}` : null;
    r.marks = [];
    if (r.origin) src.set(r.origin, idx.text.slice(r.start, r.end));
  }
  return src;
}

// ---------- lining up with the viewer's model (spike rule v2, alignStory) ----------

/** The minimum we read from the viewer's model body. */
export interface ModelBlock {
  type: string;
  runs?: ModelRun[];
  rows?: { cells: { content?: ModelBlock[] }[] }[];
  sameParagraphAsPrevious?: boolean;
}
export interface ModelRun {
  type?: string;
  text?: string;
  fallbackText?: string;
  fieldType?: string;
  noteRef?: unknown;
  revision?: { kind?: string };
}

/**
 * A legacy check box (FORMCHECKBOX): the renderer draws a box glyph the file does not hold
 * (its result is empty; the state is in w:ffData), so it is drawn but not in our text
 * (p-docx: 30 POI paragraphs were read-only for it).
 */
export const drawnOnly = (run: ModelRun | undefined) => run?.type === "field" && run.fieldType === "checkbox";

export function modelRunText(run: ModelRun): string {
  const k = run.revision?.kind;
  if (k === "deletion" || k === "moveFrom") return "";
  if (drawnOnly(run)) return "";
  if (run.noteRef) return "";
  if (run.type === "text") return run.text ?? "";
  if (run.type === "field") return run.fallbackText ?? "";
  return "";
}
export function modelParaText(p: ModelBlock): string {
  return (p.runs ?? []).map(modelRunText).join("");
}

export interface Placement {
  /** Our paragraph index. */
  i: number;
  /** Offset of this model paragraph inside our paragraph's text (page-split halves). */
  offset: number;
}

/** Model path ("3" or "5.0.1.2") -> our paragraph and offset. */
export function alignStory(blocks: Block[], model: ModelBlock[], doc: DocText, prefix: number[] = [], out = new Map<string, Placement>()): Map<string, Placement> {
  let x = -1;
  let cont = false;
  let carried = 0;
  const pAt = (k: number) => {
    const b = blocks[k];
    return b?.kind === "p" ? doc.para(b.i) : null;
  };
  model.forEach((e, k) => {
    const key = [...prefix, k].join(".");
    if (e.type === "paragraph") {
      if (!cont) {
        x += 1;
        carried = 0;
      }
      const b = blocks[x];
      if (b?.kind === "p") out.set(key, { i: b.i, offset: carried });
      carried += modelParaText(e).length;
      cont = false;
    } else if (e.type === "table") {
      x += 1;
      cont = false;
      carried = 0;
      const b = blocks[x];
      e.rows?.forEach((row, ri) =>
        row.cells.forEach((cell, ci) => {
          const cb = b?.kind === "tbl" ? b.rows[ri]?.[ci] : undefined;
          alignStory(cb ?? [], cell.content ?? [], doc, [...prefix, k, ri, ci], out);
        }),
      );
    } else if (e.type === "pageBreak" || e.type === "columnBreak") {
      const type = e.type === "pageBreak" ? "page" : "column";
      const cur = pAt(x);
      if (cur && (e.sameParagraphAsPrevious || e.type === "columnBreak") && textAfterBreak(cur, type)) cont = true;
      // The renderer also marks as "same paragraph" a break whose own paragraph holds nothing else it
      // draws (POI bug57031: `<w:br w:type="page"/>` and a VML horizontal line after an empty
      // paragraph): when the previous paragraph has no such break, the break is the next one's.
      // Page breaks only: column breaks keep the rule the upstream corpus pins (docx-059).
      else if (!e.sameParagraphAsPrevious || (type === "page" && !cur?.brs.some((b) => b.type === type))) {
        const next = pAt(x + 1);
        if (next && !next.text && next.brs.some((b) => b.type === type)) {
          x += 1;
          carried = 0;
          // The renderer may also give what follows the break in that paragraph as a paragraph of
          // its own (its mark, a drawing: POI stress010.docx). An empty model paragraph next is
          // that remainder unless our next block is an empty paragraph without such a break.
          const after = model[k + 1];
          const nb = blocks[x + 1];
          const plainEmpty = nb?.kind === "p" && !doc.para(nb.i).text && !doc.para(nb.i).brs.some((b) => b.type === type);
          if (type === "page" && after?.type === "paragraph" && !modelParaText(after) && !plainEmpty) cont = true;
        }
      }
    }
  });
  return out;
}

function textAfterBreak(p: Para, type: string): boolean {
  const last = [...p.brs].reverse().find((b) => b.type === type);
  return !!last && last.at < p.text.length;
}

/** Model element at a path ("5.0.1.2" = body[5].rows[0].cells[1].content[2]). */
export function modelAt(body: ModelBlock[], path: readonly number[]): ModelBlock | undefined {
  let list: ModelBlock[] | undefined = body;
  let e: ModelBlock | undefined;
  for (let i = 0; i < path.length; ) {
    e = list?.[path[i]!];
    if (i === path.length - 1) return e;
    list = e?.rows?.[path[i + 1]!]?.cells?.[path[i + 2]!]?.content;
    i += 3;
  }
  return e;
}

/**
 * Review 14, finding 3: selections `<kind>@<a>-<b>` after one edit of the paragraph's text `before` -> `after`. The
 * edit replaced [pre, end) by [pre, newEnd); a selection after it moves, a selection it touches (inside, or next to
 * it) grows to cover the new text, which takes the format of the run it is typed into or next to.
 */
export function moveRanges(marks: readonly string[], before: string, after: string, at?: { a: number; b: number; len: number }): string[] {
  if (before === after) return [...marks];
  let pre = 0;
  while (pre < before.length && pre < after.length && before[pre] === after[pre]) pre++;
  let suf = 0;
  while (suf < before.length - pre && suf < after.length - pre && before[before.length - 1 - suf] === after[after.length - 1 - suf]) suf++;
  let end = before.length - suf, newEnd = after.length - suf;
  if (at && after.length === before.length - (at.b - at.a) + at.len) [pre, end, newEnd] = [at.a, at.b, at.a + at.len];
  const delta = newEnd - end;
  return marks.map((m) => {
    const r = /^(.*)@(\d+)-(\d+)$/.exec(m);
    if (!r) return m;
    let [a, b] = [Number(r[2]), Number(r[3])];
    const touches = a <= end && b >= pre;
    a = a > end ? a + delta : touches && a >= pre ? pre : a;
    b = b >= end ? b + delta : touches ? newEnd : b;
    return `${r[1]}@${a}-${b}`;
  });
}
