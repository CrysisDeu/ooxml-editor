/**
 * Removing the calculation chain when its last entry goes (p-xlsx).
 *
 * CT_CalcChain needs at least one <c> (ECMA-376 Part 1, 18.6.2), so a workbook
 * whose last formula is deleted cannot keep an empty chain. The chain is
 * optional (Part 1, 12.3.1: "A package shall contain at most one Calculation
 * Chain part"; Excel rebuilds it), so the part goes with its relationship from
 * the workbook and its Override, as Excel does when the last formula goes.
 */
import type { OpcPackage, TextEdit } from "@ooxml-editor/opc-patch";
import { keyOf } from "@ooxml-editor/keys";
import { partNameIn, readRels, relsPartName, type WorkbookXml } from "./workbook.js";

const local = (n: string) => n.slice(n.indexOf(":") + 1);

export interface DropPart {
  edits: TextEdit[];
  declared: string;
  keys: string[];
}

/** The edits that take the calcChain part out: its relationship, its Override; and the part to remove. */
export async function dropCalcChain(pkg: OpcPackage, wb: WorkbookXml): Promise<{ parts: Map<string, DropPart>; remove: string[] }> {
  const parts = new Map<string, DropPart>();
  const cc = wb.calcChainPart!;
  const rel = (await readRels(pkg, wb.workbookPart)).find((r) => !r.external && r.target === cc && r.type.endsWith("/calcChain"));
  const relsPart = relsPartName(pkg, wb.workbookPart);
  if (rel) {
    const idx = await pkg.indexXml(relsPart);
    const el = idx.elements.find((e) => local(e.name) === "Relationship" && e.attributes.Id === rel.id);
    if (el) parts.set(relsPart, { edits: [{ start: el.start, end: el.end, insert: "" }], declared: idx.elements[0]!.name, keys: [keyOf(idx, el)!] });
  }
  const ct = partNameIn(pkg, "[Content_Types].xml");
  if (ct) {
    const idx = await pkg.indexXml(ct);
    const want = "/" + cc.replace(/\\/g, "/").toLowerCase();
    const els = idx.elements.filter((e) => local(e.name) === "Override" && (e.attributes.PartName ?? "").toLowerCase() === want);
    if (els.length) parts.set(ct, { edits: els.map((e) => ({ start: e.start, end: e.end, insert: "" })), declared: idx.elements[0]!.name, keys: els.map((e) => keyOf(idx, e)!) });
  }
  return { parts, remove: [cc] };
}

/** `b`'s edits and keys added to `a`'s, part by part (two plans touching one part). */
export function mergeParts<T extends { edits: TextEdit[]; declared: string; keys?: string[] }>(a: Map<string, T>, b: ReadonlyMap<string, DropPart>): void {
  for (const [part, p] of b) {
    const had = a.get(part);
    if (!had) a.set(part, { ...p } as unknown as T);
    else a.set(part, { ...had, edits: [...had.edits, ...p.edits], keys: [...(had.keys ?? []), ...p.keys] });
  }
}
