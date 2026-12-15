/**
 * L11 for a SpreadsheetML drawing part after a declared row or column insert or delete (p-xlsx).
 *
 * Key `anchors:<row|col>:<at>:<n>` on the drawing's root (`xdr:wsDr`): the only change allowed is the
 * op replayed on the original's anchor markers (ECMA-376 Part 1, 20.5.2.15 from, 20.5.2.32 to: 0-based
 * col and row). Replayed here, apart from the editor (xlsx-editor/src/anchors.ts):
 * - absoluteAnchor, and twoCellAnchor editAs="absolute" ("don't move or size with cells"), do not change;
 * - insert n at `at` (1-based): a marker at or after it moves by n;
 * - delete -n from `at`: a marker after the deleted band moves back by -n; a marker inside it goes to the
 *   band's start with offset 0 (Excel squashes the object);
 * - editAs="oneCell" ("move but don't size"): `to` moves as `from` does, so the size stays.
 * Everything else in the part must stay byte for byte.
 */
import type { XmlElementSpan, XmlIndex } from "@ooxml-editor/opc-patch";

const local = (n: string) => n.slice(n.indexOf(":") + 1);

export function parseAnchorsKey(k: string): { axis: "row" | "col"; at: number; n: number } | null {
  const m = /^anchors:(row|col):(\d+):(-?\d+)$/.exec(k);
  return m && Number(m[3]) !== 0 ? { axis: m[1] as "row" | "col", at: Number(m[2]), n: Number(m[3]) } : null;
}

/** The original's text with the op applied to its anchors, or a reason it cannot be. */
export function replayAnchors(idx: XmlIndex, root: XmlElementSpan, op: { axis: "row" | "col"; at: number; n: number }): { text: string } | { problem: string } {
  const first = op.at - 1; // 0-based
  const last = op.n < 0 ? first - op.n - 1 : -1;
  const edits: { start: number; end: number; insert: string }[] = [];
  const kid = (e: XmlElementSpan, name: string) => idx.children(e).find((c) => local(c.name) === name);
  for (const a of idx.elements) {
    if (a.start < root.start || a.end > root.end) continue;
    const kind = local(a.name);
    if (kind !== "twoCellAnchor" && kind !== "oneCellAnchor") continue;
    const editAs = kind === "oneCellAnchor" ? "oneCell" : (a.attributes.editAs ?? "twoCell");
    if (editAs === "absolute") continue;
    const markers = [kid(a, "from"), kind === "twoCellAnchor" ? kid(a, "to") : undefined];
    const offs = markers.map((m) => (m ? kid(m, op.axis === "row" ? "rowOff" : "colOff") : undefined));
    const cells = markers.map((m) => (m ? kid(m, op.axis) : undefined));
    const vals = cells.map((c) => (c && !c.selfClosing ? Number(idx.text.slice(c.contentStart, c.contentEnd).trim()) : NaN));
    let delta = 0;
    for (let i = 0; i < 2; i++) {
      const c = cells[i], v = vals[i]!;
      if (!c || !Number.isInteger(v)) continue;
      let to = v;
      if (i === 1 && editAs === "oneCell") to = v + delta; // "move but don't size": `to` follows `from`
      else if (op.n > 0) to = v >= first ? v + op.n : v;
      else if (v > last) to = v + op.n;
      else if (v >= first) {
        to = first;
        const off = offs[i];
        if (off && !off.selfClosing && idx.text.slice(off.contentStart, off.contentEnd).trim() !== "0") edits.push({ start: off.contentStart, end: off.contentEnd, insert: "0" });
      }
      if (i === 0) delta = to - v;
      if (to !== v) edits.push({ start: c.contentStart, end: c.contentEnd, insert: String(to) });
    }
  }
  let text = idx.text.slice(root.start, root.end);
  for (const e of edits.sort((x, y) => y.start - x.start)) text = text.slice(0, e.start - root.start) + e.insert + text.slice(e.end - root.start);
  return { text };
}

/** L11 problems of a drawing root declared with `anchors:` keys. */
export function checkAnchors(oi: XmlIndex, oe: XmlElementSpan, si: XmlIndex, se: XmlElementSpan, keys: readonly string[]): string[] {
  const ops = keys.map(parseAnchorsKey);
  if (ops.length !== 1 || !ops[0]) return [`<${oe.name}>: declare one anchors:<row|col>:<at>:<n> key, and no other`];
  const r = replayAnchors(oi, oe, ops[0]);
  if ("problem" in r) return [r.problem];
  return r.text === si.text.slice(se.start, se.end) ? [] : [`<${oe.name}> changed beyond the anchors the ${ops[0].axis} op moves`];
}
