/**
 * Caret positions on rendered pages, from the viewer's public
 * collectPageRuns (DocxTextRunInfo.clusterBoxes), after the spike's caret.js.
 *
 * A position is (paragraph i, offset o) in OUR paragraph list, with page
 * coordinates in CSS px. Empty paragraphs have no runs; they get a position
 * placed between their neighbours (see placeEmpty).
 */
import type { DocText, ModelBlock, Placement } from "./story.js";
import { drawnOnly, modelAt, modelRunText } from "./story.js";

export interface RunInfo {
  source?: { story: string; storyInstance: string; path: readonly number[] };
  sourceRunIndex?: number;
  text: string;
  x: number;
  y: number;
  w: number;
  h: number;
  font: string;
  direction?: "ltr" | "rtl";
  inlineContent?: "tab" | "object";
  clusterBoxes?: readonly { start: number; end: number; x: number; width: number; rtl: boolean }[];
}

export interface Stop {
  off: number;
  len: number;
  x: number;
  w: number;
  y: number;
  h: number;
  font: string;
}

export interface Line {
  page: number;
  i: number;
  y: number;
  h: number;
  stops: Stop[];
  left: number;
  right: number;
}

export interface CaretPos {
  page: number;
  i: number;
  o: number;
  x: number;
  y: number;
  h: number;
  line: Line;
  end: boolean;
  font: string;
  /** Placed between neighbours: an empty paragraph has no rendered run. */
  estimated?: boolean;
  /** Read from a hidden layout with a zero-width marker (empty paragraph). */
  measured?: boolean;
}

export interface PageLayout {
  page: number;
  lines: Line[];
  positions: CaretPos[];
}

const seg = new Intl.Segmenter(undefined, { granularity: "grapheme" });

/** Caret stops of one page, in paragraph then offset order. */
/** Where a rendered run belongs: a key unique per model paragraph, our placement, the model paragraph. */
export type Locate = (r: RunInfo) => { key: string; pl: Placement; mp: ModelBlock | undefined } | null;

/** The locator for the body story. */
export function bodyLocator(model: ModelBlock[], place: Map<string, Placement>): Locate {
  return (r) => {
    if (r.source?.story !== "body") return null;
    const key = r.source.path.join(".");
    const pl = place.get(key);
    return pl ? { key, pl, mp: modelAt(model, r.source.path) } : null;
  };
}

/** A run of deleted text (tracked deletion) drawn on the page: it has no caret stop of its own. */
export interface DeadZone {
  i: number;
  o: number;
  x: number;
  y: number;
  w: number;
  h: number;
}

export function pageLayout(page: number, runs: readonly RunInfo[], locate: Locate, doc: DocText, dead?: DeadZone[]): PageLayout {
  type P = { i: number; base: number; starts: number[]; stops: Stop[]; text: string };
  const paras = new Map<string, P>();
  const order: P[] = [];
  const consumed = new Map<string, number>();
  // Inline objects (pictures, charts): a paragraph with only an object still gets a caret after it.
  const objects = new Map<number, RunInfo>();
  for (const r of runs) {
    if (r.inlineContent === "object") {
      const pl = locate(r)?.pl;
      if (pl && !objects.has(pl.i)) objects.set(pl.i, r);
    }
    if (!r.text && r.inlineContent !== "tab") continue;
    if (r.sourceRunIndex == null) continue;
    const loc = locate(r);
    if (!loc) continue;
    const { key, pl, mp } = loc;
    // Deleted text (tracked deletion) and a check box glyph are drawn but are not in the paragraph's text.
    const runKind = mp?.runs?.[r.sourceRunIndex]?.revision?.kind;
    if (runKind === "deletion" || runKind === "moveFrom" || drawnOnly(mp?.runs?.[r.sourceRunIndex])) {
      if (dead) {
        let o = pl.offset;
        for (let k = 0; k < r.sourceRunIndex; k++) o += modelRunText(mp!.runs![k]!).length;
        dead.push({ i: pl.i, o, x: r.x, y: r.y, w: r.w, h: r.h });
      }
      continue;
    }
    let P = paras.get(key);
    if (!P) {
      const starts: number[] = [];
      let o = 0;
      for (const mr of mp?.runs ?? []) {
        starts.push(o);
        o += modelRunText(mr).length;
      }
      P = { i: pl.i, base: pl.offset, starts, stops: [], text: doc.para(pl.i).text };
      paras.set(key, P);
      order.push(P);
    }
    const ck = `${key}|${r.sourceRunIndex}`;
    const frag = consumed.get(ck) ?? 0;
    const base = P.base + (P.starts[r.sourceRunIndex] ?? 0) + frag;
    if (r.inlineContent === "tab") {
      consumed.set(ck, frag + 1);
      P.stops.push({ off: base, len: 1, x: r.x, w: r.w, y: r.y, h: r.h, font: r.font });
      continue;
    }
    consumed.set(ck, frag + r.text.length);
    for (const cb of r.clusterBoxes ?? []) P.stops.push({ off: base + cb.start, len: cb.end - cb.start, x: r.x + cb.x, w: cb.width, y: r.y, h: r.h, font: r.font });
  }
  // A page-split paragraph shows up as two model paragraphs; merge them per our index.
  const byI = new Map<number, P>();
  for (const P of order) {
    const q = byI.get(P.i);
    if (q) q.stops.push(...P.stops);
    else byI.set(P.i, P);
  }
  const lines: Line[] = [];
  const positions: CaretPos[] = [];
  for (const [i, r] of objects) {
    if ([...byI.values()].some((P) => P.i === i && P.stops.length)) continue;
    const L: Line = { page, i, y: r.y, h: r.h, stops: [], left: r.x, right: r.x + r.w };
    lines.push(L);
    positions.push({ page, i, o: 0, x: r.x + r.w, y: r.y, h: r.h, line: L, end: true, font: r.font });
  }
  for (const P of [...byI.values()].sort((a, b) => a.i - b.i)) {
    P.stops.sort((a, b) => a.off - b.off);
    // Font fallback can split one grapheme into two fragments: merge into the grapheme.
    const gb = new Set([...seg.segment(P.text)].map((s) => s.index));
    const merged: Stop[] = [];
    for (const s of P.stops) {
      const prev = merged[merged.length - 1];
      if (!gb.has(s.off) && prev && Math.abs(prev.y - s.y) <= 0.5) {
        prev.len = s.off + s.len - prev.off;
        prev.w = s.x + s.w - prev.x;
        continue;
      }
      merged.push({ ...s });
    }
    const mine: Line[] = [];
    for (const s of merged) {
      let L = mine[mine.length - 1];
      if (!L || Math.abs(s.y - L.y) > 0.5) {
        L = { page, i: P.i, y: s.y, h: s.h, stops: [], left: s.x, right: s.x + s.w };
        mine.push(L);
      }
      L.stops.push(s);
      L.left = Math.min(L.left, s.x);
      L.right = Math.max(L.right, s.x + s.w);
    }
    mine.forEach((L, k) => {
      for (const s of L.stops) positions.push({ page, i: P.i, o: s.off, x: s.x, y: L.y, h: L.h, line: L, end: false, font: s.font });
      const last = L.stops[L.stops.length - 1]!;
      // Every line ends with a position after its last character; on the last
      // line it is the paragraph end (or the page-split point).
      if (k === mine.length - 1 || L.stops.length) positions.push({ page, i: P.i, o: last.off + last.len, x: last.x + last.w, y: L.y, h: L.h, line: L, end: true, font: last.font });
    });
    lines.push(...mine);
  }
  positions.sort((a, b) => a.i - b.i || a.o - b.o || Number(a.end) - Number(b.end));
  return { page, lines, positions };
}

export interface EmptyHint {
  i: number;
  /** Indent of this paragraph minus the neighbour's, in px. */
  dx: number;
  align: string;
  /** Gap above the line in px: max(space after the paragraph before, own space before). */
  above: number;
  /** Container id (story.ts ParaRef.container): neighbours in the same cell are preferred. */
  parent: number;
}

/**
 * Give each empty paragraph a caret: it sits between the last line before it
 * and the first line after it on the same page, stacked with other empty
 * paragraphs there; x is the neighbour's line start plus the
 * indent difference, y follows the paragraph spacing. Height is the
 * neighbour's line height.
 * shortcut: geometry is estimated, not measured; upgrade when the viewer
 * reports empty paragraphs (spike HANDOVER API ask 2).
 */
export function placeEmpty(pages: PageLayout[], empties: EmptyHint[], pageBox: (page: number) => { left: number; right: number; top: number; bottom: number }, parentOf: (i: number) => number): void {
  if (!empties.length) return;
  const all = pages.flatMap((p) => p.lines);
  const firstLine = new Map<number, Line>();
  const lastLine = new Map<number, Line>();
  for (const L of all) {
    if (!firstLine.has(L.i)) firstLine.set(L.i, L);
    lastLine.set(L.i, L);
  }
  const shown = [...firstLine.keys()].sort((a, b) => a - b);
  // Group consecutive empty paragraphs between the same neighbours.
  const groups = new Map<string, EmptyHint[]>();
  for (const e of empties) {
    if (firstLine.has(e.i)) continue;
    const same = shown.filter((k) => parentOf(k) === e.parent);
    const prev = [...same].reverse().find((k) => k < e.i) ?? (same.length ? undefined : [...shown].reverse().find((k) => k < e.i));
    const next = same.find((k) => k > e.i) ?? (same.length ? undefined : shown.find((k) => k > e.i));
    const key = `${prev ?? -1}:${next ?? -1}`;
    groups.set(key, [...(groups.get(key) ?? []), e]);
  }
  for (const [key, list] of groups) {
    const [pk, nk] = key.split(":").map(Number) as [number, number];
    const before = pk >= 0 ? lastLine.get(pk) : undefined;
    const after = nk >= 0 ? firstLine.get(nk) : undefined;
    // A story with no drawn line at all (POI Headers.docx: a body of empty paragraphs and section
    // breaks): an estimate from the first page's top margin, which measureEmpty then makes exact.
    const none = !before && !after && !all.length;
    if (!before && !after && !none) continue;
    const ref: Line = before ?? after ?? { page: 0, i: -1, y: pageBox(0).top, h: 16, stops: [], left: pageBox(0).left, right: pageBox(0).left };
    const page = before && after && before.page !== after.page ? before.page : ref.page;
    const box = pageBox(page);
    const h = ref.h;
    let top: number, bottom: number;
    if (none) {
      top = box.top;
      bottom = Math.min(box.bottom, top + list.length * h * 1.6);
    } else if (before && after && before.page === after.page && after.y > before.y) {
      top = before.y + before.h;
      bottom = after.y;
    } else if (before) {
      top = before.y + before.h;
      bottom = Math.min(box.bottom, top + list.length * h * 1.6);
    } else {
      bottom = after!.y;
      top = Math.max(box.top, bottom - list.length * h * 1.6);
    }
    const lay = pages.find((p) => p.page === page);
    if (!lay) continue;
    // Stack from the top using the paragraph spacing; squeeze if the gap is smaller.
    const want = list.reduce((sum, e) => sum + e.above + h, 0);
    const fit = want > bottom - top && want > 0 ? (bottom - top) / want : 1;
    let y = top;
    list.forEach((e) => {
      y += e.above * fit;
      const at = y;
      y += h * fit;
      let x = ref.left + e.dx;
      if (e.align === "center") x = (box.left + box.right) / 2;
      else if (e.align === "right" || e.align === "end") x = box.right;
      x = Math.max(box.left, Math.min(box.right, x));
      const L: Line = { page, i: e.i, y: at, h, stops: [], left: x, right: x };
      lay.lines.push(L);
      lay.positions.push({ page, i: e.i, o: 0, x, y: at, h, line: L, end: true, font: ref.stops[0]?.font ?? "16px serif", estimated: true });
    });
    lay.positions.sort((a, b) => a.i - b.i || a.o - b.o || Number(a.end) - Number(b.end));
  }
}

/** Nearest position to a point on one page (spike hit test: nearest line by y, then x). */
export function hitTest(lay: PageLayout, x: number, y: number): CaretPos | null {
  let best: { L: Line; dy: number; dx: number } | null = null;
  for (const L of lay.lines) {
    const dy = y < L.y ? L.y - y : y > L.y + L.h ? y - L.y - L.h : 0;
    const dx = x < L.left ? L.left - x : x > L.right ? x - L.right : 0;
    if (!best || dy < best.dy || (dy === best.dy && dx < best.dx)) best = { L, dy, dx };
  }
  if (!best) return null;
  const L = best.L;
  const ps = lay.positions.filter((p) => p.line === L);
  if (!L.stops.length) return ps[0] ?? null;
  const at = (o: number) => ps.find((p) => p.o === o && !p.end) ?? ps.find((p) => p.o === o);
  const inside = L.stops.find((s) => x >= s.x && x < s.x + s.w);
  if (inside) return at(x < inside.x + inside.w / 2 ? inside.off : inside.off + inside.len) ?? ps[0] ?? null;
  for (const s of [...L.stops].sort((a, b) => a.x - b.x)) if (x < s.x) return at(s.off) ?? ps[0] ?? null;
  return ps[ps.length - 1] ?? null;
}
