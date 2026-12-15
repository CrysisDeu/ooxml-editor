/**
 * Pictures, shapes and charts of a sheet follow a row or column insert or delete (p-xlsx).
 *
 * A drawing part (`xdr:wsDr`, ECMA-376 Part 1, 20.5) places each object by anchor markers: `xdr:from`
 * and `xdr:to` hold a 0-based `xdr:col` and `xdr:row` (and offsets inside that cell). As Excel does:
 * - absoluteAnchor, and editAs="absolute" ("don't move or size with cells"), stay;
 * - a marker at or after an inserted band moves by its size; after a deleted band, back by its size;
 * - editAs="oneCell" ("move but don't size"): `to` moves as `from` does, so the object keeps its size;
 * - a marker inside a deleted band goes to the band's start with no offset, as Excel squashes an object
 *   whose rows or columns go (the object stays, smaller or with no height).
 * Declared as `anchors:<row|col>:<at>:<n>` on the drawing root; the harness replays the op
 * (roundtrip-harness/src/xlsx-anchors.ts) and allows nothing else.
 */
import type { OpcPackage, TextEdit, XmlElementSpan } from "@ooxml-editor/opc-patch";
import { local } from "./a1.js";
import { CannotMove, type StructOp } from "./refs.js";
import { readRels, type SheetXml } from "./workbook.js";

export async function planAnchors(pkg: OpcPackage, sheet: SheetXml, op: StructOp): Promise<{ part: string; edits: TextEdit[]; declared: string; keys: string[] } | null> {
  const el = sheet.index.elements.find((e) => local(e.name) === "drawing" && e.depth === 1);
  if (!el) return null;
  const rid = Object.entries(el.attributes).find(([k]) => k.endsWith(":id"))?.[1];
  const rel = (await readRels(pkg, sheet.part)).find((r) => r.id === rid && !r.external);
  if (!rel || !pkg.entries.some((e) => e.name === rel.target)) return null;
  const idx = await pkg.indexXml(rel.target);
  const root = idx.elements[0]!;
  if (local(root.name) !== "wsDr") throw new CannotMove("This sheet's drawing is not a SpreadsheetML drawing; inserting or deleting rows or columns is not supported for it.");
  // A shape whose text comes from a cell (textlink="$A$1") names a cell that would move.
  if (idx.elements.some((e) => e.attributes.textlink)) throw new CannotMove("A shape on this sheet shows a cell's text (a text link); inserting or deleting rows or columns is not supported for it yet.");
  const n = op.delete ? -op.count : op.count;
  const first = op.at - 1;
  const last = op.delete ? first + op.count - 1 : -1;
  const axis = op.axis === "row" ? "row" : "col";
  const kid = (e: XmlElementSpan, name: string) => idx.children(e).find((c) => local(c.name) === name);
  const edits: TextEdit[] = [];
  for (const a of idx.elements) {
    const kind = local(a.name);
    if (kind !== "twoCellAnchor" && kind !== "oneCellAnchor") continue;
    const editAs = kind === "oneCellAnchor" ? "oneCell" : (a.attributes.editAs ?? "twoCell");
    if (editAs === "absolute") continue;
    let delta = 0;
    const markers = kind === "twoCellAnchor" ? ["from", "to"] : ["from"];
    for (const [i, m] of markers.entries()) {
      const mk = kid(a, m);
      const c = mk ? kid(mk, axis) : undefined;
      if (!c || c.selfClosing) continue;
      const v = Number(idx.text.slice(c.contentStart, c.contentEnd).trim());
      if (!Number.isInteger(v)) continue;
      let to = v;
      if (i === 1 && editAs === "oneCell") to = v + delta;
      else if (n > 0) to = v >= first ? v + n : v;
      else if (v > last) to = v + n;
      else if (v >= first) {
        to = first;
        const off = kid(mk!, axis === "row" ? "rowOff" : "colOff");
        if (off && !off.selfClosing && idx.text.slice(off.contentStart, off.contentEnd).trim() !== "0") edits.push({ start: off.contentStart, end: off.contentEnd, insert: "0" });
      }
      if (to > (axis === "row" ? 1048575 : 16383)) throw new CannotMove("A picture or shape would be pushed off the sheet.");
      if (i === 0) delta = to - v;
      if (to !== v) edits.push({ start: c.contentStart, end: c.contentEnd, insert: String(to) });
    }
  }
  if (!edits.length) return null;
  return { part: rel.target, edits, declared: root.name, keys: [`anchors:${axis}:${op.at}:${n}`] };
}
