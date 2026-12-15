/**
 * Notes follow a row or column insert or delete (p-xlsx).
 *
 * A note is two things (ECMA-376 Part 1, 18.7; and the VML of Part 4, 2.4 / MS-OI29500): a `<comment
 * ref="B2">` in the comments part, and a VML shape whose `x:ClientData` names its cell (`x:Row`,
 * `x:Column`, 0-based) and places its box (`x:Anchor`: left column, offset, top row, offset, right
 * column, offset, bottom row, offset). As Excel does, the ref and the cell move with the cell; the box's
 * columns and rows move as anchor markers do (anchors.ts). Declared with the keys the harness already
 * has: `comment:<ref>` (old and new) and `vshape:<id>` (f2, N1 and N4).
 *
 * A note on a deleted cell goes, comment and shape, as Excel deletes it.
 * Refused: form controls in the same VML (their cell links would need to move too), and VML shapes
 * without an id (no key to declare).
 */
import type { OpcPackage, TextEdit, XmlElementSpan, XmlIndex } from "@ooxml-editor/opc-patch";
import { keyOf } from "@ooxml-editor/keys";
import { local, parseA1, toA1 } from "./a1.js";
import { keyAs } from "./declare.js";
import { CannotMove, shiftIndex, type StructOp } from "./refs.js";
import { readRels, type SheetXml } from "./workbook.js";

const startTag = (idx: XmlIndex, el: XmlElementSpan) => idx.text.slice(el.start, el.selfClosing ? el.end : el.contentStart);
const setRef = (tag: string, ref: string) => tag.replace(/(\sref\s*=\s*)("[^"]*"|'[^']*')/, `$1"${ref}"`);

export interface NotesMove {
  part: string;
  edits: TextEdit[];
  declared: string;
  keys: string[];
}

export async function planNotesMove(pkg: OpcPackage, sheet: SheetXml, op: StructOp): Promise<NotesMove[]> {
  const root = sheet.index.elements[0]!;
  const ld = sheet.index.children(root).find((k) => local(k.name) === "legacyDrawing");
  const rels = await readRels(pkg, sheet.part);
  const c = rels.find((r) => r.type.endsWith("/comments") && !r.external);
  if (!ld && !c) return [];
  const what = op.axis === "row" ? "rows" : "columns";
  if (rels.some((r) => /\/threadedComment$/i.test(r.type))) throw new CannotMove(`This sheet has threaded comments (Excel 365); inserting or deleting ${what} is not supported for it yet.`);
  const ldId = ld && Object.entries(ld.attributes).find(([k]) => k.endsWith(":id"))?.[1];
  const v = ldId ? rels.find((r) => r.id === ldId && r.type.endsWith("/vmlDrawing") && !r.external) : undefined;
  if (!v || !pkg.entries.some((e) => e.name === v.target) || (c && !pkg.entries.some((e) => e.name === c.target)))
    throw new CannotMove(`This sheet's notes have no drawing part (VML); inserting or deleting ${what} is not supported for it.`);
  let vml: XmlIndex;
  try {
    vml = await pkg.indexXml(v.target);
  } catch {
    throw new CannotMove(`This sheet's note drawing (VML) is not well-formed XML; inserting or deleting ${what} is not supported for it.`);
  }
  const move = (i1: number): number | null => shiftIndex(i1, op); // 1-based in and out, null = deleted
  const out: NotesMove[] = [];

  // The comments part: each moved comment's ref.
  if (c) {
    const idx = await pkg.indexXml(c.target);
    const edits: TextEdit[] = [];
    const keys = new Set<string>();
    const planned = new Map<number, string | null>();
    const list = idx.elements.filter((e) => local(e.name) === "comment" && local(idx.elements[e.parent]?.name ?? "") === "commentList");
    for (const e of list) {
      const a = parseA1(e.attributes.ref ?? "");
      if (!a) throw new CannotMove(`A note has the cell reference "${e.attributes.ref}"; inserting or deleting ${what} is not supported then.`);
      const to = move(op.axis === "row" ? a.row : a.col);
      if (to === null) {
        planned.set(e.index, null);
        continue;
      }
      const ref = toA1(op.axis === "row" ? { row: to, col: a.col } : { row: a.row, col: to });
      if (ref !== e.attributes.ref) planned.set(e.index, setRef(startTag(idx, e), ref));
    }
    for (const e of list) {
      const tag = planned.get(e.index);
      if (tag === undefined) continue;
      if (tag === null) {
        edits.push({ start: e.start, end: e.end, insert: "" });
        const k = keyOf(idx, e);
        if (k) keys.add(k);
        continue;
      }
      edits.push({ start: e.start, end: e.selfClosing ? e.end : e.contentStart, insert: tag });
      for (const k of [keyOf(idx, e), keyAs(idx, e, tag, planned)]) if (k) keys.add(k);
    }
    if (edits.length) out.push({ part: c.target, edits, declared: idx.elements[0]!.name, keys: [...keys] });
  }

  // The VML part: each shape's cell and box.
  const first = op.at - 1, n = op.delete ? -op.count : op.count, last = op.delete ? first + op.count - 1 : -1;
  const marker = (x: number) => (n > 0 ? (x >= first ? x + n : x) : x > last ? x + n : x >= first ? first : x);
  const edits: TextEdit[] = [];
  const keys = new Set<string>();
  for (const cd of vml.elements.filter((e) => local(e.name) === "ClientData")) {
    if ((cd.attributes.ObjectType ?? "") !== "Note") throw new CannotMove(`This sheet has form controls (${cd.attributes.ObjectType}); inserting or deleting ${what} is not supported for it yet.`);
    let shape: XmlElementSpan | undefined = cd;
    while (shape && local(shape.name) !== "shape") shape = shape.parent >= 0 ? vml.elements[shape.parent] : undefined;
    const key = shape ? keyOf(vml, shape) : null;
    if (!key) throw new CannotMove(`A note's VML shape has no id; inserting or deleting ${what} is not supported then.`);
    const kid = (name: string) => vml.children(cd).find((k) => local(k.name) === name && !k.selfClosing);
    const text = (e: XmlElementSpan) => vml.text.slice(e.contentStart, e.contentEnd);
    const cell = kid(op.axis === "row" ? "Row" : "Column");
    if (cell) {
      const v0 = Number(text(cell).trim());
      if (!Number.isInteger(v0)) throw new CannotMove(`A note's VML shape names no cell; inserting or deleting ${what} is not supported then.`);
      const to = move(v0 + 1);
      if (to === null) {
        edits.push({ start: shape!.start, end: shape!.end, insert: "" }), keys.add(key);
        continue;
      }
      if (to - 1 !== v0) edits.push({ start: cell.contentStart, end: cell.contentEnd, insert: String(to - 1) }), keys.add(key);
    }
    const anc = kid("Anchor");
    if (anc) {
      const nums = text(anc).split(",").map((x) => x.trim());
      if (nums.length === 8 && nums.every((x) => /^-?\d+$/.test(x))) {
        const idxs = op.axis === "row" ? [2, 6] : [0, 4];
        let i = 0;
        const next = text(anc).replace(/-?\d+/g, (x) => (idxs.includes(i++) ? String(marker(Number(x))) : x));
        if (next !== text(anc)) edits.push({ start: anc.contentStart, end: anc.contentEnd, insert: next }), keys.add(key);
      }
    }
  }
  if (edits.length) out.push({ part: v.target, edits, declared: vml.elements[0]!.name, keys: [...keys] });
  return out;
}
