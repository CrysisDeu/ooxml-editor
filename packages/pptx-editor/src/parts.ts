import type { OpcPackage } from "@ooxml-editor/opc-patch";

/** Resolve a relationship target against the part that owns the rels. */
export function resolveTarget(fromPart: string, target: string): string {
  if (target.startsWith("/")) return target.slice(1);
  return new URL(target, `http://x/${fromPart}`).pathname.slice(1);
}

/** Slide part names in p:sldIdLst order (hidden slides included). */
export async function slideParts(pkg: Pick<OpcPackage, "indexXml">): Promise<string[]> {
  const rels = new Map<string, string>();
  for (const el of (await pkg.indexXml("ppt/_rels/presentation.xml.rels")).elements) {
    if (el.name === "Relationship" && el.attributes.TargetMode !== "External") rels.set(el.attributes.Id ?? "", resolveTarget("ppt/presentation.xml", el.attributes.Target ?? ""));
  }
  const out: string[] = [];
  for (const el of (await pkg.indexXml("ppt/presentation.xml")).elements) {
    const t = el.name === "p:sldId" ? rels.get(el.attributes["r:id"] ?? "") : undefined;
    if (t) out.push(t);
  }
  return out;
}
