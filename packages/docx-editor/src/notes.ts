/**
 * Footnotes (f3): the reference run in the story and the w:footnote in word/footnotes.xml.
 * A file without a footnotes part gets one with Word's two separator notes (ids -1 and 0).
 */
import { indexXml, type XmlElementSpan } from "@ooxml-editor/opc-patch";
import { EditRefused } from "./para.js";
import { W } from "./comments.js";
import { escapeXmlText } from "./xml-text.js";

export const NEW_FOOTNOTES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<w:footnotes xmlns:w="${W}"><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote></w:footnotes>`;

const refRPr = (styled: boolean) => (styled ? '<w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr>' : '<w:rPr><w:vertAlign w:val="superscript"/></w:rPr>');
export const refRun = (id: string, styled: boolean) => `<w:r>${refRPr(styled)}<w:footnoteReference w:id="${id}"/></w:r>`;

export function footnoteXml(id: string, text: string, st: { text: boolean; ref: boolean }): string {
  const lines = text.replace(/\r\n?/g, "\n").split("\n");
  return `<w:footnote w:id="${id}">${lines.map((l, k) => `<w:p>${st.text ? '<w:pPr><w:pStyle w:val="FootnoteText"/></w:pPr>' : ""}${k === 0 ? `<w:r>${refRPr(st.ref)}<w:footnoteRef/></w:r>` : ""}${l ? `<w:r><w:t xml:space="preserve">${k === 0 ? " " : ""}${escapeXmlText(l)}</w:t></w:r>` : ""}</w:p>`).join("")}</w:footnote>`;
}

export interface NoteInfo {
  id: string;
  text: string;
}
/** The ordinary footnotes (separators left out). */
export function listFootnotes(part: string | null): NoteInfo[] {
  if (!part) return [];
  const idx = indexXml(part);
  return idx.elements.filter((e) => e.name === "w:footnote" && !e.attributes["w:type"]).map((f) => ({ id: f.attributes["w:id"] ?? "", text: idx.elements.filter((t) => t.name === "w:t" && t.start > f.start && t.end < f.end).map((t) => part.slice(t.contentStart, t.contentEnd)).join("").trim() }));
}

export function nextFootnoteId(part: string | null): string {
  const ids = [...(part ?? "").matchAll(/<w:footnote\b[^>]*\sw:id="(-?\d+)"/g)].map((m) => Number(m[1]));
  return String(Math.max(0, ...ids) + 1);
}

/** A footnote's text replaced; its first paragraph keeps its start tag, properties and w:footnoteRef run. */
export function footnoteWithText(part: string, id: string, text: string): string {
  const idx = indexXml(part);
  const f = idx.elements.find((e) => e.name === "w:footnote" && e.attributes["w:id"] === id && !e.attributes["w:type"]);
  if (!f) throw new EditRefused(`no footnote ${id}`);
  const ps = idx.children(f).filter((k) => k.name === "w:p");
  const p0 = ps[0];
  const kids = (p: XmlElementSpan | undefined) => (p && !p.selfClosing ? idx.children(p) : []);
  const pPr = kids(p0).find((k) => k.name === "w:pPr");
  const ref = kids(p0).find((k) => k.name === "w:r" && idx.children(k).some((x) => x.name === "w:footnoteRef"));
  const open = p0 ? part.slice(p0.start, p0.selfClosing ? p0.end : p0.contentStart).replace(/\s*\/>$/, ">") : "<w:p>";
  const pp = pPr ? part.slice(pPr.start, pPr.end) : "";
  const lines = text.replace(/\r\n?/g, "\n").split("\n");
  const body = lines.map((l, k) => `${k === 0 ? open + pp + (ref ? part.slice(ref.start, ref.end) : "") : "<w:p>" + pp}${l ? `<w:r><w:t xml:space="preserve">${k === 0 ? " " : ""}${escapeXmlText(l)}</w:t></w:r>` : ""}</w:p>`);
  return part.slice(0, f.contentStart) + body.join("") + part.slice(f.contentEnd);
}
