/**
 * Paragraph accounting shared by the DOCX and PPTX L11 rules: align the
 * original and saved paragraphs (Myers' diff, declared paragraphs take no
 * partner), then check each hunk on its own, and tell which original
 * paragraphs a saved paragraph comes from.
 */
import { diffChars } from "diff";
import { align, alignWeighted, type Hunk } from "./align.js";

export interface ParagraphAlignment {
  hunks: Hunk[];
  /** Saved index -> original index for byte-identical partners. */
  partner: Map<number, number>;
  problems: string[];
  /** Saved index -> the original indices it replaces (only new ones: its neighbours). */
  from: (j: number) => number[];
  /** Saved indices that are beyond the declared originals of their hunk (new paragraphs). */
  surplus: Set<number>;
}

/**
 * `declared(i)`: original paragraph i is declared changed; `added`: p:+<k>.
 * Undeclared originals without a partner FAIL. In each hunk, saved paragraphs
 * beyond its declared originals are new and draw on the one p:+<k> budget, so a
 * declared paragraph cannot lend its place to a change elsewhere (review 3, N15).
 */
export function alignParagraphs(o: readonly string[], s: readonly string[], declared: (i: number) => boolean, added: number, name: (i: number) => string, plain?: Plain): ParagraphAlignment {
  const masked = alignWith(o, s, declared, added, name, true, plain);
  if (!masked.problems.length) return masked;
  // Review 6, finding 11: with several byte-identical paragraphs (empty ones, say), the
  // diff may pair a saved copy with an undeclared one and leave a declared one with none.
  // Identical paragraphs are interchangeable: an alignment that also lets declared
  // paragraphs keep a byte-identical partner is as true, so it is taken when it is clean.
  const bytes = alignWith(o, s, declared, added, name, false, plain);
  if (!bytes.problems.length) return bytes;
  // Still ambiguous (four empty paragraphs, two deleted): pair every undeclared paragraph first.
  const weighted = alignWith(o, s, declared, added, name, "weighted", plain);
  return weighted.problems.length ? masked : weighted;
}

/** The paragraphs' text (no markup), original and saved, for pairing inside a hunk. */
export interface Plain {
  o: readonly string[];
  s: readonly string[];
}

/**
 * a23 (s1 findings S1-1, S1-2, S1-5, S1-6): inside a hunk, which saved paragraph comes from which
 * original, by their text, not by place. The hunk's texts are compared character by character
 * (diffChars, in order); a saved paragraph comes from every original whose kept characters it
 * holds, and the first saved paragraph holding an original's text continues it. An original whose
 * text all went continues a saved paragraph without kept text that fits between the others in
 * order (emptied, or retyped whole), and is also a source of the next saved paragraph that holds
 * text (a join from its start). Every other saved paragraph is new (an Enter): it comes from the
 * paragraphs around it (the original whose text starts the saved paragraph before or after it,
 * else the hunk's neighbours), as a hunk of only new paragraphs does. null when the texts say
 * nothing (no kept character) or are too long to compare: then the old pairing by place holds.
 * shortcut: TEXT_MAX characters a hunk; upgrade if a real edit needs more.
 */
function pairByText(h: Hunk, plain: Plain, oLen: number): { src: Map<number, number[]>; surplus: Set<number> } | null {
  const ot = h.o.map((i) => plain.o[i] ?? ""), st = h.s.map((j) => plain.s[j] ?? "");
  if (ot.join("").length + st.join("").length > TEXT_MAX) return null;
  const owner = (texts: string[]) => texts.flatMap((t, k) => Array.from({ length: t.length }, () => k));
  const oOwn = owner(ot), sOwn = owner(st);
  const shares = st.map(() => new Map<number, number>());
  const first = st.map((): number | null => null);
  let a = 0, b = 0, kept = 0;
  for (const c of diffChars(ot.join(""), st.join(""))) {
    const n = c.value.length;
    if (c.added) b += n;
    else if (c.removed) a += n;
    else {
      for (let k = 0; k < n; k++) {
        const oi = oOwn[a + k]!, sj = sOwn[b + k]!;
        shares[sj]!.set(oi, (shares[sj]!.get(oi) ?? 0) + 1);
        if (first[sj] === null) first[sj] = oi;
      }
      (a += n), (b += n), (kept += n);
    }
  }
  if (!kept) return null;
  const cont = new Map<number, number>(); // saved k -> original k it continues
  const done = new Set<number>();
  st.forEach((_, k) => {
    for (const oi of [...shares[k]!.keys()].sort((x, y) => x - y)) if (!done.has(oi)) (done.add(oi), cont.has(k) || cont.set(k, oi));
  });
  const leftO = ot.map((_, k) => k).filter((k) => !done.has(k));
  // An original whose text all went may still be there as a paragraph with none of the hunk's
  // kept text (emptied, or retyped whole), when it fits in order: after the originals of the
  // saved paragraphs before it, before those after it. Each such original pairs with one.
  const firstBefore = (k: number) => Math.max(-1, ...st.slice(0, k).map((_, y) => (shares[y]!.size ? first[y]! : -1)));
  const firstAfter = (k: number) => Math.min(Infinity, ...st.map((_, y) => (y > k && shares[y]!.size ? first[y]! : Infinity)));
  const fits = new Map<number, number>(); // saved k -> the original it may continue
  const used = new Set<number>();
  st.forEach((_, k) => {
    if (shares[k]!.size) return;
    const x = leftO.find((x) => !used.has(x) && x > firstBefore(k) && x < firstAfter(k));
    if (x !== undefined) (used.add(x), fits.set(k, x));
  });
  // ... or it was joined into the next paragraph that holds text (a selection from its start into
  // the next paragraph: PowerPoint and Word keep the first paragraph's properties), else the last
  // one before it. Both readings stay open: an emptied paragraph and Enter look alike.
  const joined = new Map<number, number[]>();
  for (const x of leftO) {
    let k = st.findIndex((_, y) => shares[y]!.size > 0 && first[y]! > x);
    if (k < 0) for (let y = st.length - 1; y >= 0 && k < 0; y--) if (shares[y]!.size) k = y;
    if (k >= 0) joined.set(k, [...(joined.get(k) ?? []), x]);
  }
  const src = new Map<number, number[]>(), surplus = new Set<number>();
  const at = (k: number): number[] => (shares[k]!.size ? [first[k]!] : []);
  // A saved paragraph's own sources: the originals it holds text of, and those joined into it.
  const own = (k: number) => [...shares[k]!.keys(), ...(joined.get(k) ?? [])];
  const contOf = new Map<number, number>(); // original -> the saved paragraph continuing it
  st.forEach((_, k) => [...shares[k]!.keys()].forEach((x) => contOf.has(x) || contOf.set(x, k)));
  st.forEach((_, k) => {
    const j = h.s[k]!;
    if (shares[k]!.size) {
      // A piece split off (Enter) takes what the paragraph it was split from could take.
      const from = new Set(own(k));
      for (const x of shares[k]!.keys()) if (contOf.get(x) !== k) own(contOf.get(x)!).forEach((y) => from.add(y));
      src.set(j, [...from].sort((x, y) => x - y).map((x) => h.o[x]!));
      if (!cont.has(k)) surplus.add(j);
      return;
    }
    // No kept text: the original it may continue, and the paragraphs around it (a new paragraph).
    if (!fits.has(k)) surplus.add(j);
    let p = k - 1;
    while (p >= 0 && !at(p).length) p--;
    let q = k + 1;
    while (q < st.length && !at(q).length) q++;
    const near = [p >= 0 ? h.o[at(p)[0]!]! : h.before, q < st.length ? h.o[at(q)[0]!]! : h.after].filter((i) => i >= 0 && i < oLen);
    src.set(j, [...new Set([...(fits.has(k) ? [h.o[fits.get(k)!]!] : []), ...near])]);
  });
  return { src, surplus };
}
const TEXT_MAX = 200_000;

function alignWith(o: readonly string[], s: readonly string[], declared: (i: number) => boolean, added: number, name: (i: number) => string, mask: boolean | "weighted", plain?: Plain): ParagraphAlignment {
  const { hunks, pairs } = (mask === "weighted" ? alignWeighted(o, s, (i) => !declared(i)) : null) ?? align(o.map((x, i) => (mask === true && declared(i) ? `\u0002${i}` : x)), s);
  const partner = new Map(pairs.map(([i, j]) => [j, i] as const));
  const problems: string[] = [];
  const missing = hunks.flatMap((h) => h.o.filter((i) => !declared(i)).map(name));
  if (missing.length) problems.push(`${missing.length} undeclared paragraphs changed or gone: ${missing.slice(0, 6).join(" ")}`);
  const owner = new Map<number, Hunk>();
  const surplus = new Set<number>();
  let fresh = 0;
  const byText = new Map<number, number[]>();
  for (const h of hunks) {
    for (const j of h.s) owner.set(j, h);
    const room = h.o.filter(declared).length;
    const t = plain && h.o.length && h.s.length ? pairByText(h, plain, o.length) : null;
    if (t) {
      t.surplus.forEach((j) => surplus.add(j));
      t.src.forEach((v, j) => byText.set(j, v));
    } else h.s.slice(room).forEach((j) => surplus.add(j));
    fresh += Math.max(0, h.s.length - room);
  }
  if (fresh > added) problems.push(`${fresh} new paragraphs where they replace no declared one, declared p:+${added}`);
  const from = (j: number): number[] => {
    const p = partner.get(j);
    if (p !== undefined) return [p];
    const h = owner.get(j);
    if (!h) return [];
    const t = byText.get(j);
    if (t) return t;
    if (!h.o.length) return [h.before, h.after].filter((i) => i >= 0 && i < o.length);
    if (h.o.length === h.s.length) return [h.o[h.s.indexOf(j)]!];
    if (h.o.length === 1) return h.o;
    return h.o;
  };
  return { hunks, partner, problems, from, surplus };
}
