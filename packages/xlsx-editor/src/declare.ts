/**
 * Narrow edit declarations for the round-trip harness (docs/lossless.md, L6 and L11).
 *
 * The element is the innermost element of the ORIGINAL part that contains every
 * changed character (what L6 looks for). The keys are what the editor MEANT to
 * change (cells, rows, merges, names, sheets, relationships, content types),
 * collected while the edits were planned; they are never read back from the diff,
 * so L11 still catches a change the editor did not intend. A part the editor only
 * appends to (shared strings, a new relationship or content type, one style list)
 * is declared append-only (`+`) when the saved content really starts with the
 * original content.
 */
import { indexXml, type TextEdit, type XmlElementSpan, type XmlIndex } from "@ooxml-editor/opc-patch";
import { keyOf } from "@ooxml-editor/keys";

export interface DeclaredEdit {
  part: string;
  element: string;
  /** Keyed children the edit changes (L11), e.g. "cell:C7", "rowTag:8", "sheet:rId4". */
  changed?: string[];
  /** Append-only: the original content stays as a prefix. */
  append?: boolean;
}

/** What one planning step intends for a part. */
export interface PartIntent {
  keys: Set<string>;
  append: boolean;
}

export class Intents {
  private readonly map = new Map<string, PartIntent>();
  private get(part: string): PartIntent {
    let p = this.map.get(part);
    if (!p) {
      p = { keys: new Set(), append: false };
      this.map.set(part, p);
    }
    return p;
  }
  key(part: string, ...keys: string[]): void {
    this.keys(part, keys);
  }
  /** As key(), for a list too long to spread into arguments (POI bug62181: 100 000 cells move). */
  keys(part: string, keys: Iterable<string>): void {
    const p = this.get(part);
    for (const k of keys) p.keys.add(k);
  }
  append(part: string): void {
    this.get(part).append = true;
  }
  for(part: string): PartIntent | undefined {
    return this.map.get(part);
  }
}

function innermost(idx: XmlIndex, from: number, to: number): XmlElementSpan | undefined {
  let best: XmlElementSpan | undefined;
  for (const el of idx.elements) if (el.start <= from && to <= el.end && (!best || el.depth > best.depth)) best = el;
  return best;
}

/** The declaration for one edited part, from its original and saved text and the intent. */
export function declare(part: string, original: string, saved: string, intent: PartIntent | undefined): DeclaredEdit {
  let p = 0;
  while (p < original.length && p < saved.length && original[p] === saved[p]) p++;
  let s = 0;
  while (s < original.length - p && s < saved.length - p && original[original.length - 1 - s] === saved[saved.length - 1 - s]) s++;
  const oi = indexXml(original);
  const si0 = indexXml(saved);
  let el = innermost(oi, p, original.length - s) ?? oi.elements[0]!;
  // An insertion right after an element's end tag ends exactly at el.end, so the
  // innermost element can be the one BEFORE the insertion. Widen until the rest of
  // the part is unchanged outside the element (the L7 view).
  const outside = (idx: XmlIndex, e: XmlElementSpan) => idx.text.slice(0, e.start) + "\u0000" + idx.text.slice(e.end);
  for (;;) {
    const se = si0.elements.find((x) => x.start === el.start && x.name === el.name);
    if ((se && outside(oi, el) === outside(si0, se)) || el.parent < 0) break;
    el = oi.elements[el.parent]!;
  }
  // An element with child elements but no key, and no keyed child, cannot be
  // checked inside (L11): widen to the nearest one that is keyed or has keyed children.
  while (el.parent >= 0 && keyOf(oi, el) === null && oi.children(el).length && !oi.children(el).some((c) => keyOf(oi, c) !== null)) el = oi.elements[el.parent]!;
  // Anchors of a drawing after a row or column op (anchors.ts) are declared on the drawing root, where the harness replays the op.
  if (intent && [...intent.keys].some((k) => /^(anchors|chartrefs|tables|xmlcells):/.test(k))) el = oi.elements[0]!;
  const out: DeclaredEdit = { part, element: el.name };
  // An empty <sst/> that gains its first entries is an append too (review 5, finding 11).
  if (intent?.append) {
    const si = indexXml(saved);
    const se = si.elements.find((e) => e.start === el.start && e.name === el.name);
    const before = el.selfClosing ? "" : original.slice(el.contentStart, el.contentEnd);
    if (se && !se.selfClosing && si.text.slice(se.contentStart, se.contentEnd).startsWith(before)) {
      out.append = true;
      return out;
    }
  }
  if (intent?.keys.size) out.changed = [...intent.keys].sort();
  return out;
}

/**
 * Planned edits with the keys the plan means to change (L11). Each edit is
 * pushed with the keys of the elements the plan decided to change, so a
 * wrong edit is not declared by reading it back (review 3, finding 10).
 */
export class KeyedEdits {
  readonly edits: TextEdit[] = [];
  readonly keys = new Set<string>();
  push(e: TextEdit, ...keys: (string | null | undefined)[]): void {
    this.edits.push(e);
    this.key(...keys);
  }
  key(...keys: (string | null | undefined)[]): void {
    for (const k of keys) if (k) this.keys.add(k);
  }
}

/**
 * The key `el` has once its start tag reads `tag` (a planned change of the
 * attribute it is keyed by: a cell or col moved, a range shifted). With
 * `planned` (element index -> its planned start tag, null = removed) a repeated
 * key gets keyOf's `#k` suffix, counted over the earlier siblings as planned
 * (review 4, finding 3).
 * shortcut: attribute values are read as written (no entity decoding); fine for
 * refs, ids and sqrefs, upgrade if a key attribute can hold `&`.
 */
export function keyAs(idx: XmlIndex, el: XmlElementSpan, tag: string, planned?: ReadonlyMap<number, string | null>): string | null {
  const attrs = (t: string) => {
    const out: Record<string, string> = {};
    for (const m of t.matchAll(/([\w:.-]+)="([^"]*)"/g)) out[m[1]!] = m[2]!;
    return out;
  };
  const base = keyOf(idx, { ...el, attributes: attrs(tag) });
  const parent = idx.elements[el.parent];
  if (!base || !planned || !parent) return base;
  const keyAt = (c: XmlElementSpan) => {
    const t = planned.has(c.index) ? planned.get(c.index)! : idx.text.slice(c.start, c.selfClosing ? c.end : c.contentStart);
    return t === null ? null : keyOf(idx, { ...c, attributes: attrs(t) });
  };
  // a24 (POI 57893-many-merges.xlsx, 10 000 merged areas): callers go through a parent's children in
  // document order, setting each planned tag before the next call, so the keys of the siblings before
  // `el` are counted once per parent and carried on, not again for every child (that was quadratic).
  // A call out of order counts from the start, as before.
  let byParent = scans.get(planned);
  if (!byParent) scans.set(planned, (byParent = new Map()));
  let s = byParent.get(parent.index);
  if (!s) byParent.set(parent.index, (s = { kids: idx.children(parent), pos: 0, counts: new Map() }));
  const at = s.kids.indexOf(el, s.pos);
  if (at < 0) {
    let k = 0;
    for (const c of s.kids) {
      if (c === el) break;
      if (c.name === el.name && keyAt(c) === base) k++;
    }
    return k ? `${base}#${k}` : base;
  }
  for (; s.pos < at; s.pos++) {
    const c = s.kids[s.pos]!, key = keyAt(c);
    if (key !== null) s.counts.set(`${c.name}\u0000${key}`, (s.counts.get(`${c.name}\u0000${key}`) ?? 0) + 1);
  }
  const k = s.counts.get(`${el.name}\u0000${base}`) ?? 0;
  return k ? `${base}#${k}` : base;
}
/** keyAs's running sibling counts, per planned-tags map and parent element. */
const scans = new WeakMap<ReadonlyMap<number, string | null>, Map<number, { kids: XmlElementSpan[]; pos: number; counts: Map<string, number> }>>();

/** The key of `el` or of the nearest keyed element around it. */
export function keyAround(idx: XmlIndex, el: XmlElementSpan): string | null {
  for (let e: XmlElementSpan | undefined = el; e; e = e.parent >= 0 ? idx.elements[e.parent] : undefined) {
    const k = keyOf(idx, e);
    if (k) return k;
  }
  return null;
}
