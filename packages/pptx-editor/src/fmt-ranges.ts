import type { Pos } from "./txbody.js";

/**
 * Review 14, finding 3: the selections a run format went to (`p.o-p.o`, positions as the editor counts them: a run's
 * characters, an atom one), moved with the text edited after the format, so they stay the formatted characters'
 * places in the saved body. Declared as `fmt@<ranges>` (harness inside.ts runScope).
 *
 * `before` / `after` are the body's paragraph texts around one edit. In a changed paragraph the edit replaced
 * [pre, end) by [pre, newEnd) (common prefix and suffix). A selection after the edit moves with it; a selection the
 * edit touches (inside, or right next to it) grows to cover the new text, which takes the format of the run it is
 * typed into or next to. A paragraph count change (Enter, a join) returns null: the format is then declared for the
 * whole body.
 */
export function remapRanges(ranges: readonly string[], before: readonly string[], after: readonly string[], at?: Pos): string[] | null {
  if (before.length !== after.length) return null;
  const BIG = Number.MAX_SAFE_INTEGER;
  let out = [...ranges];
  before.forEach((a, p) => {
    const b = after[p]!;
    if (a === b) return;
    let pre = 0;
    while (pre < a.length && pre < b.length && a[pre] === b[pre]) pre++;
    // The edit starts at or before the place the editor gave (`at`, the selection's start): typed text that repeats
    // the characters before it must not move the edit to the right (the r18 input-path property test).
    if (at && at.p === p && at.o < pre) pre = at.o;
    let suf = 0;
    while (suf < a.length - pre && suf < b.length - pre && a[a.length - 1 - suf] === b[b.length - 1 - suf]) suf++;
    const end = a.length - suf, newEnd = b.length - suf, delta = newEnd - end;
    out = out.map((r) => {
      const m = /^(\d+)\.(\d+)-(\d+)\.(\d+)$/.exec(r);
      if (!m) return r;
      let [sp, so, ep, eo] = [Number(m[1]), Number(m[2]), Number(m[3]), Number(m[4])];
      // shortcut: a selection over several paragraphs moves its ends in their own paragraphs only.
      const touches = sp === p && ep === p ? so <= end && eo >= pre : (sp === p && so <= end) || (ep === p && eo >= pre);
      if (sp === p) so = so > end ? so + delta : touches && so >= pre ? pre : so;
      if (ep === p && eo !== BIG) eo = eo >= end ? eo + delta : touches ? newEnd : eo;
      return `${sp}.${so}-${ep}.${eo}`;
    });
  });
  return out;
}
