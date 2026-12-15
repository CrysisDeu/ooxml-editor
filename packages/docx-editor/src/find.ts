/**
 * Find and replace over the visible text of the story's paragraphs (f3). A match lies
 * inside one paragraph (Word's plain search does not cross a paragraph mark either).
 */
export interface Match {
  i: number;
  o: number;
  len: number;
}

export interface FindOptions {
  matchCase?: boolean;
}

/** Every match of `query` in the paragraphs' texts, in order, not overlapping. */
export function findAll(texts: readonly string[], query: string, opt: FindOptions = {}): Match[] {
  if (!query) return [];
  const q = opt.matchCase ? query : query.toLocaleLowerCase();
  const out: Match[] = [];
  texts.forEach((t, i) => {
    // shortcut: toLocaleLowerCase keeps the UTF-16 length for the scripts we meet; a
    // case fold that changes length (German ß is not one; Turkish İ is) falls back to exact case.
    const hay = opt.matchCase ? t : t.toLocaleLowerCase();
    const same = hay.length === t.length;
    const h = same ? hay : t, n = same ? q : query;
    for (let k = h.indexOf(n); k >= 0; k = h.indexOf(n, k + n.length)) out.push({ i, o: k, len: n.length });
  });
  return out;
}

/** The first match at or after position (i, o), wrapping to the first. */
export function nextMatch(ms: readonly Match[], at: { i: number; o: number }): Match | null {
  return ms.find((m) => m.i > at.i || (m.i === at.i && m.o >= at.o)) ?? ms[0] ?? null;
}
