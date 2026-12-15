/**
 * PPTX `fmt` key (f1): a declared text-format action. Next to a declared text
 * body (`p:txBody{fmt,…}`, `p:sp{txBody,fmt,…}`, `p:spTree{shape:<id>/txBody,shape:<id>/fmt,…}`,
 * `a:tbl{tc:<r>:<c>/txBody,tc:<r>:<c>/fmt,…}`) it lets exactly what the editor's
 * format buttons write differ (pptx-editor/src/format.ts), and nothing else:
 *
 * - on a run's properties (a:rPr, a:endParaRPr, a line break's a:rPr): the
 *   attributes `b`, `i`, `u`, `sz` and the fill child (a:noFill, a:solidFill,
 *   a:gradFill, a:blipFill, a:pattFill, a:grpFill);
 * - on a paragraph's a:pPr: the attributes `algn`, `marL`, `indent` and the
 *   children a:lnSpc, a:buFont, a:buNone, a:buChar, a:buAutoNum.
 *
 * Both bodies are read with those cut out (and a property element left empty
 * by that, dropped); the text-body rules then run on what is left, unchanged.
 * So a paragraph whose only change is its format pairs byte-identically, a run
 * the format split still needs its paragraph's `p:<n>`, and a change to any
 * other property (a font, a language, a hyperlink, bodyPr) still FAILs.
 */
import { indexXml, type XmlElementSpan, type XmlIndex } from "@ooxml-editor/opc-patch";

const RPR = new Set(["a:rPr", "a:endParaRPr"]);
const R_ATTRS = /\s(b|i|u|sz)="[^"]*"/g;
const R_KIDS = /^a:(noFill|solidFill|gradFill|blipFill|pattFill|grpFill)$/;
const P_ATTRS = /\s(algn|marL|indent)="[^"]*"/g;
const P_KIDS = /^a:(lnSpc|buFont|buNone|buChar|buAutoNum)$/;

/** The text body's source with the format-button properties cut out. */
export function withoutFormat(text: string): string {
  const idx = indexXml(text);
  const edits: { start: number; end: number; insert: string }[] = [];
  for (const e of idx.elements) {
    const isR = RPR.has(e.name), isP = e.name === "a:pPr" && idx.elements[e.parent]?.name === "a:p";
    if (!isR && !isP) continue;
    const tagEnd = e.selfClosing ? e.end : e.contentStart;
    edits.push({ start: e.start, end: tagEnd, insert: text.slice(e.start, tagEnd).replace(isR ? R_ATTRS : P_ATTRS, "") });
    for (const c of idx.children(e)) if ((isR ? R_KIDS : P_KIDS).test(c.name)) edits.push({ start: c.start, end: c.end, insert: "" });
  }
  let out = "";
  let at = 0;
  for (const ed of edits.sort((a, b) => a.start - b.start)) {
    out += text.slice(at, ed.start) + ed.insert;
    at = ed.end;
  }
  out += text.slice(at);
  // <x a=""></x> is <x a=""/> (a cut fill leaves the first), and a property element the cut left empty is the same as none.
  return out.replace(/<a:(rPr|pPr|endParaRPr)(\s[^<>]*?)?\s*><\/a:\1>/g, "<a:$1$2/>").replace(/<a:(rPr|pPr|endParaRPr)\s*\/>|<a:(rPr|pPr|endParaRPr)\s*><\/a:\2>/g, "");
}

/** Both bodies re-read without the format properties (the `fmt` key's view). */
export function formatFree(oi: XmlIndex, oe: XmlElementSpan, si: XmlIndex, se: XmlElementSpan): { oi: XmlIndex; oe: XmlElementSpan; si: XmlIndex; se: XmlElementSpan } {
  const a = indexXml(withoutFormat(oi.text.slice(oe.start, oe.end)));
  const b = indexXml(withoutFormat(si.text.slice(se.start, se.end)));
  return { oi: a, oe: a.elements[0]!, si: b, se: b.elements[0]!};
}
