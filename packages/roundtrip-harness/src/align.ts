/**
 * Align two sequences of items by byte text with Myers' diff (the `diff`
 * package), so a repeated item (an empty paragraph, a filler row) cannot
 * make the rest of the sequence look changed, as a greedy forward search can.
 */
import { diffArrays } from "diff";

/** Items that differ between two matched anchors: original indices `o`, saved indices `s`. */
export interface Hunk {
  o: number[];
  s: number[];
  /** Original index of the matched item before / after the hunk, -1 when none. */
  before: number;
  after: number;
}

export function align(a: readonly string[], b: readonly string[]): { hunks: Hunk[]; pairs: [number, number][] } {
  return alignWithin(a, b, Infinity)!;
}

/** `align`, or null when more than `maxEdits` items differ (Myers' diff costs time by the differences). */
export function alignWithin(a: readonly string[], b: readonly string[], maxEdits: number): { hunks: Hunk[]; pairs: [number, number][] } | null {
  const hunks: Hunk[] = [];
  const pairs: [number, number][] = [];
  let i = 0, j = 0;
  let cur: Hunk | null = null;
  const changes = maxEdits === Infinity ? diffArrays([...a], [...b]) : diffArrays([...a], [...b], { maxEditLength: maxEdits });
  if (!changes) return null;
  for (const c of changes) {
    const n = c.count ?? c.value.length;
    if (!c.added && !c.removed) {
      if (cur) (cur.after = i, hunks.push(cur), (cur = null));
      for (let k = 0; k < n; k++) pairs.push([i++, j++]);
      continue;
    }
    cur ??= { o: [], s: [], before: i - 1, after: -1 };
    for (let k = 0; k < n; k++) (c.removed ? cur.o.push(i++) : cur.s.push(j++));
  }
  if (cur) hunks.push(cur);
  return { hunks, pairs };
}

/**
 * Alignment that first matches as many items of `a` that must keep a partner
 * (`must(i)`) as it can, then as many others: a weighted longest common
 * subsequence (O(n m), so only for short sequences: `null` beyond `limit` cells).
 * Used when byte-identical items (empty paragraphs) make Myers' pairing arbitrary
 * (review 6, finding 11).
 */
export function alignWeighted(a: readonly string[], b: readonly string[], must: (i: number) => boolean, limit = 4_000_000): { hunks: Hunk[]; pairs: [number, number][] } | null {
  const n = a.length, m = b.length;
  if ((n + 1) * (m + 1) > limit) return null;
  const big = m + 1;
  const W = new Float64Array((n + 1) * (m + 1));
  const at = (i: number, j: number) => i * (m + 1) + j;
  for (let i = n - 1; i >= 0; i--)
    for (let j = m - 1; j >= 0; j--) {
      let v = Math.max(W[at(i + 1, j)]!, W[at(i, j + 1)]!);
      if (a[i] === b[j]) v = Math.max(v, W[at(i + 1, j + 1)]! + (must(i) ? big : 1));
      W[at(i, j)] = v;
    }
  const pairs: [number, number][] = [];
  let i = 0, j = 0;
  while (i < n && j < m) {
    if (a[i] === b[j] && W[at(i, j)] === W[at(i + 1, j + 1)]! + (must(i) ? big : 1)) pairs.push([i++, j++]);
    else if (W[at(i + 1, j)] === W[at(i, j)]) i++;
    else j++;
  }
  const hunks: Hunk[] = [];
  let pi = 0, pj = 0, before = -1;
  for (const [x, y] of [...pairs, [n, m] as [number, number]]) {
    if (x > pi || y > pj) hunks.push({ o: range(pi, x), s: range(pj, y), before, after: x < n ? x : -1 });
    before = x;
    pi = x + 1;
    pj = y + 1;
  }
  return { hunks, pairs };
}
const range = (a: number, b: number) => Array.from({ length: Math.max(0, b - a) }, (_, k) => a + k);
