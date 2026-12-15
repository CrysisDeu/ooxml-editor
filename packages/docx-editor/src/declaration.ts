/**
 * The DOCX editor's L11 declaration for one story (DocxEditor.declaredFor), from the operation
 * record, not from comparing texts. Its own module so the property tests check the editor's
 * declaration itself (review 13, finding 9), not a copy of it.
 */
import type { DocText } from "./story.js";

export interface DeclaredStory {
  part: string;
  root: string;
  dt: DocText;
  origText: string;
  /** Original source of each original paragraph, by origin key. */
  origSrc: Map<string, string>;
}

export function declarationOf(st: DeclaredStory): string[] {
    if (st.dt.text === st.origText) return [];
    const dt = st.dt;
    const cur = new Map<string, number>();
    dt.paras.forEach((p, i) => p.origin && cur.set(p.origin, i));
    const keys: string[] = [];
    for (const o of dt.ops.touched) {
      const i = cur.get(o);
      if (i != null && dt.src(i) === st.origSrc.get(o) && !(dt.paras[i]!.marks ?? []).filter((x) => x !== "text").length) continue;
      // A paragraph only formatted (B/I/U, list) is declared by its rpr:/ppr: key alone, so
      // the check holds its text unchanged (review 6, finding 12).
      const m = i != null ? (dt.paras[i]!.marks ?? []) : ["text"];
      // shortcut: a text-box anchor (host:<n>) keeps its host key; the harness has no format-only host rule.
      if (o.startsWith("p:") && m.length && !m.includes("text") && dt.src(i!) !== st.origSrc.get(o)) continue;
      keys.push(o);
    }
    const created = dt.paras.filter((p) => !p.origin);
    if (created.length) keys.push(`p:+${created.length}`);
    const kinds = [...new Set(dt.paras.flatMap((p) => p.marks ?? []).filter((m) => m !== "text"))].sort();
    for (const m of kinds) {
      const on = dt.paras.filter((p, i) => (p.marks ?? []).includes(m) && !(p.origin && dt.src(i) === st.origSrc.get(p.origin)));
      // Review 13, finding 1: a character format names its selection (`@<a>-<b>`, characters of the saved paragraph).
      const [base, range] = m.split("@") as [string, string | undefined];
      // The selection moved with later edits of the paragraph (story.ts moveRanges), so it holds after typing too.
      for (const p of on) if (p.origin) keys.push(`${base}:${p.origin}${range ? `@${range}` : ""}`);
      const fresh = on.filter((p) => !p.origin).length;
      if (fresh) keys.push(`${base}:+${fresh}`);
    }
    for (const [t, k] of Object.entries(dt.ops.rows)) if (k) keys.push(`tbl:${t}/tr:+${k}`);
    for (const [t, log] of Object.entries(dt.ops.tbl)) log.forEach((op, k) => keys.push(`tbl:${t}/${k + 1}:${op}`));
    const added = (dt.ops.tables ?? []).filter((x) => x === null).length;
    if (added) keys.push(`tbl:+${added}`);
    // f3 keys by id: only those whose id is in the original or the current text (one typed and deleted again is gone).
    for (const k of dt.ops.keys) {
      const id = k.slice(k.indexOf(":") + 1);
      const at = k.startsWith("link:") ? `:id="${id}"` : k.startsWith("drawing:") ? ` id="${id}"` : `w:id="${id}"`;
      if (dt.text.includes(at) || st.origText.includes(at)) keys.push(k);
    }
    const uniq = [...new Set(keys)];
    return [`${st.part}#${st.root}${uniq.length ? `{${uniq.join(",")}}` : ""}`];
  }
