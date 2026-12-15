/**
 * Speaker notes: the notes page of a slide (its notesSlide relationship) and
 * the shape on it that holds the notes text (the body placeholder).
 */
import type { XmlElementSpan, XmlIndex } from "@ooxml-editor/opc-patch";
import { readRels, relsOf } from "./package-xml.js";

export async function notesPartOf(deck: { has(n: string): boolean; readText(n: string): Promise<string> }, slidePart: string): Promise<string | null> {
  if (!deck.has(relsOf(slidePart))) return null;
  const r = readRels(await deck.readText(relsOf(slidePart)), slidePart).find((x) => x.type.endsWith("/notesSlide") && x.part);
  return r && deck.has(r.part!) ? r.part! : null;
}

/** The notes text shape: the p:sp whose placeholder is type="body", with its id. */
export function notesBody(idx: XmlIndex): { sp: XmlElementSpan; id: string } | null {
  for (const ph of idx.elements.filter((e) => e.name === "p:ph" && e.attributes.type === "body")) {
    let sp: XmlElementSpan | undefined = idx.elements[ph.parent];
    while (sp && sp.name !== "p:sp") sp = idx.elements[sp.parent];
    if (!sp) continue;
    const c = idx.elements.find((e) => e.name === "p:cNvPr" && e.start > sp!.start && e.end < sp!.end);
    if (c?.attributes.id) return { sp, id: c.attributes.id };
  }
  return null;
}
