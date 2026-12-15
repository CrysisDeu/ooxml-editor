/**
 * Small edits to the package-level XML a slide or picture operation touches:
 * relationships, content types. Each returns new text that differs from the
 * input only in the one entry it names; everything else stays byte for byte.
 */
import { indexXml, type XmlElementSpan, type XmlIndex } from "@ooxml-editor/opc-patch";
import { escapeXmlText } from "./xml-text.js";

const local = (n: string) => n.slice(n.indexOf(":") + 1);
const prefixOf = (n: string) => (n.includes(":") ? n.slice(0, n.indexOf(":") + 1) : "");
const attr = (v: string) => escapeXmlText(v).replace(/"/g, "&quot;");

/** The .rels part of a part: ppt/slides/slide1.xml -> ppt/slides/_rels/slide1.xml.rels. */
export function relsOf(part: string): string {
  const i = part.lastIndexOf("/");
  return `${part.slice(0, i + 1)}_rels/${part.slice(i + 1)}.rels`;
}

export interface Rel {
  id: string;
  type: string;
  target: string;
  /** Resolved part name for an internal target. */
  part: string | null;
  external: boolean;
  el: XmlElementSpan;
}

/** Resolve a relationship target against the part that owns the rels. */
export function resolve(fromPart: string, target: string): string {
  if (target.startsWith("/")) return target.slice(1);
  return new URL(target, `http://x/${fromPart}`).pathname.slice(1);
}

/** A target relative to `fromPart` ("../media/image3.png"). */
export function relative(fromPart: string, part: string): string {
  const a = fromPart.split("/").slice(0, -1), b = part.split("/");
  let k = 0;
  while (k < a.length && k < b.length - 1 && a[k] === b[k]) k++;
  return [...a.slice(k).map(() => ".."), ...b.slice(k)].join("/");
}

export function readRels(text: string, owner: string): Rel[] {
  const idx = indexXml(text);
  return idx.elements
    .filter((e) => local(e.name) === "Relationship")
    .map((el) => {
      const external = el.attributes.TargetMode === "External";
      const target = el.attributes.Target ?? "";
      return { id: el.attributes.Id ?? "", type: el.attributes.Type ?? "", target, external, part: external ? null : resolve(owner, target), el };
    });
}

/** The relationship type URI base the package uses (Transitional or Strict), from one of its types. */
export function relBase(rels: Rel[]): string {
  const t = rels.find((r) => /\/relationships\/\w+$/.test(r.type))?.type;
  return t ? t.slice(0, t.lastIndexOf("/") + 1) : "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
}

/** A new rId no relationship of this part uses. */
export function freeRelId(rels: Rel[]): string {
  const ids = new Set(rels.map((r) => r.id));
  for (let n = rels.length + 1; ; n++) if (!ids.has(`rId${n}`)) return `rId${n}`;
}

/** Append a relationship; a rels part that does not exist yet is created. */
export function addRel(text: string | null, owner: string, type: string, target: string, opts: { id?: string; external?: boolean } = {}): { text: string; id: string } {
  const base = text ?? `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`;
  const idx = indexXml(base);
  const root = idx.elements[0]!;
  const id = opts.id ?? freeRelId(readRels(base, owner));
  const el = `<${prefixOf(root.name)}Relationship Id="${attr(id)}" Type="${attr(type)}" Target="${attr(target)}"${opts.external ? ' TargetMode="External"' : ""}/>`;
  return { text: insertAtEnd(base, idx, root, el), id };
}

export function removeRel(text: string, id: string): string {
  const idx = indexXml(text);
  const el = idx.elements.find((e) => local(e.name) === "Relationship" && e.attributes.Id === id);
  return el ? text.slice(0, el.start) + text.slice(el.end) : text;
}

/** Append `xml` as the last child of `el` (a self-closing element is opened). */
export function insertAtEnd(text: string, _idx: XmlIndex, el: XmlElementSpan, xml: string): string {
  if (el.selfClosing) {
    const tag = text.slice(el.start, el.end).replace(/\s*\/>$/, ">");
    return text.slice(0, el.start) + tag + xml + `</${el.name}>` + text.slice(el.end);
  }
  return text.slice(0, el.contentEnd) + xml + text.slice(el.contentEnd);
}

export const CT = {
  slide: "application/vnd.openxmlformats-officedocument.presentationml.slide+xml",
  notesSlide: "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml",
};

/** Content type of a part name in [Content_Types].xml (Override, else Default by extension). */
export function contentTypeOf(ctText: string, part: string): string | null {
  const idx = indexXml(ctText);
  const ov = idx.elements.find((e) => local(e.name) === "Override" && (e.attributes.PartName ?? "").toLowerCase() === `/${part}`.toLowerCase());
  if (ov) return ov.attributes.ContentType ?? null;
  const ext = part.slice(part.lastIndexOf(".") + 1).toLowerCase();
  const d = idx.elements.find((e) => local(e.name) === "Default" && (e.attributes.Extension ?? "").toLowerCase() === ext);
  return d?.attributes.ContentType ?? null;
}

export function addOverride(ctText: string, part: string, type: string): string {
  const idx = indexXml(ctText);
  const root = idx.elements[0]!;
  return insertAtEnd(ctText, idx, root, `<${prefixOf(root.name)}Override PartName="/${attr(part)}" ContentType="${attr(type)}"/>`);
}

export function removeOverride(ctText: string, part: string): string {
  const idx = indexXml(ctText);
  const el = idx.elements.find((e) => local(e.name) === "Override" && (e.attributes.PartName ?? "").toLowerCase() === `/${part}`.toLowerCase());
  return el ? ctText.slice(0, el.start) + ctText.slice(el.end) : ctText;
}

/** A Default for an extension, placed before the first Override (as Office writes them). Null when one exists. */
export function addDefault(ctText: string, ext: string, type: string): string | null {
  const idx = indexXml(ctText);
  if (idx.elements.some((e) => local(e.name) === "Default" && (e.attributes.Extension ?? "").toLowerCase() === ext.toLowerCase())) return null;
  const root = idx.elements[0]!;
  const xml = `<${prefixOf(root.name)}Default Extension="${attr(ext)}" ContentType="${attr(type)}"/>`;
  const first = idx.children(root).find((c) => local(c.name) === "Override");
  return first ? ctText.slice(0, first.start) + xml + ctText.slice(first.start) : insertAtEnd(ctText, idx, root, xml);
}
