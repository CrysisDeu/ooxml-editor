import path from "node:path/posix";
import type { OpcPackage, XmlIndex, XmlElementSpan } from "@ooxml-editor/opc-patch";

/** Relationship targets of a part, keyed by r:id, resolved to part names. */
export async function readRels(pkg: OpcPackage, partName: string): Promise<Map<string, { type: string; target: string }>> {
  // p-xlsx: parts found as OPC names them (case-insensitive, a ZIP name's "\\" read as "/": POI 49609), named as the ZIP has them.
  const key = (n: string) => n.replace(/\\/g, "/").toLowerCase();
  const real = (n: string) => pkg.entries.find((e) => e.name === n)?.name ?? pkg.entries.find((e) => key(e.name) === key(n))?.name;
  const base = partName.replace(/\\/g, "/");
  const relsName = real(path.join(path.dirname(base), "_rels", path.basename(base) + ".rels"));
  const out = new Map<string, { type: string; target: string }>();
  if (!relsName) return out;
  const idx = await pkg.indexXml(relsName);
  for (const el of idx.elements) {
    // Any prefix (Python's ElementTree writes ns0:Relationship: review 6, finding 1).
    if (el.name.replace(/^[\w.-]+:/, "") !== "Relationship" || el.attributes.TargetMode === "External") continue;
    const t = el.attributes.Target ?? "";
    const target = t.startsWith("/") ? t.slice(1) : path.normalize(path.join(path.dirname(base), t));
    out.set(el.attributes.Id ?? "", { type: el.attributes.Type ?? "", target: real(target) ?? target });
  }
  return out;
}

export function relOfType(rels: Map<string, { type: string; target: string }>, suffix: string): string | undefined {
  for (const r of rels.values()) if (r.type.endsWith("/" + suffix)) return r.target;
  return undefined;
}

/** Slide part names in presentation order (p:sldIdLst), hidden slides included. */
export async function slideParts(pkg: OpcPackage): Promise<string[]> {
  const pres = "ppt/presentation.xml";
  const rels = await readRels(pkg, pres);
  const idx = await pkg.indexXml(pres);
  const out: string[] = [];
  for (const el of idx.elements) {
    if (el.name !== "p:sldId") continue;
    const rid = el.attributes["r:id"];
    const r = rid ? rels.get(rid) : undefined;
    if (r) out.push(r.target);
  }
  return out;
}

const SHAPE_TAGS = new Set(["p:sp", "p:pic", "p:graphicFrame", "p:grpSp", "p:cxnSp", "p:contentPart"]);

export interface ShapeXml {
  id: string;
  element: XmlElementSpan; // the p:sp / p:pic / ... that owns the cNvPr
  insideGroup: boolean;
  placeholder: boolean;
  hasText: boolean; // at least one a:t with content
  hasTxBody: boolean;
  table: boolean;
}

/** Every shape-like element of a slide/layout/master part, keyed by cNvPr@id. */
export function shapesById(idx: XmlIndex): Map<string, ShapeXml[]> {
  const out = new Map<string, ShapeXml[]>();
  const els = idx.elements;
  for (const el of els) {
    if (el.name !== "p:cNvPr") continue;
    // cNvPr -> p:nvSpPr (etc.) -> shape element
    const nv = els[el.parent];
    const shape = nv ? els[nv.parent] : undefined;
    if (!shape || !SHAPE_TAGS.has(shape.name)) continue;
    let insideGroup = false;
    for (let p = shape.parent; p >= 0; p = els[p]!.parent) if (els[p]!.name === "p:grpSp") insideGroup = true;
    let placeholder = false, hasText = false, hasTxBody = false, table = false;
    for (let j = shape.index + 1; j < els.length && els[j]!.start < shape.end; j++) {
      const d = els[j]!;
      if (shape.name === "p:grpSp" && d.name === "p:cNvPr" && d !== el) break; // stop at first child shape
      if (d.name === "p:ph") placeholder = true;
      if (d.name === "p:txBody") hasTxBody = true;
      if (d.name === "a:tbl") table = true;
      if (d.name === "a:t" && d.contentEnd > d.contentStart) hasText = true;
    }
    const id = el.attributes.id ?? "";
    const list = out.get(id) ?? [];
    list.push({ id, element: shape, insideGroup, placeholder, hasText, hasTxBody, table });
    out.set(id, list);
  }
  return out;
}
