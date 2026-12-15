/**
 * Relationships and content types for parts the f3 features add (comments, media,
 * hyperlink targets). Each function appends one entry at the end of the root and
 * returns its L11 key (rel:<Id>, override:<PartName>, default:<Extension>).
 */
import { indexXml } from "@ooxml-editor/opc-patch";
import { escapeXmlAttr } from "./xml-text.js";

export const REL = {
  comments: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments",
  commentsExtended: "http://schemas.microsoft.com/office/2011/relationships/commentsExtended",
  image: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
  hyperlink: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
  footnotes: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes",
  numbering: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering",
};
export const CT = {
  comments: "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml",
  commentsExtended: "application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml",
  footnotes: "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml",
  numbering: "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml",
};

const prefixOf = (name: string) => (name.includes(":") ? name.slice(0, name.indexOf(":") + 1) : "");

export interface RelInfo {
  id: string;
  type: string;
  target: string;
  external: boolean;
}
export function relsOf(text: string): RelInfo[] {
  const idx = indexXml(text);
  return idx.elements.filter((e) => e.name.endsWith("Relationship") && !e.name.endsWith("Relationships")).map((e) => ({ id: e.attributes.Id ?? "", type: e.attributes.Type ?? "", target: e.attributes.Target ?? "", external: e.attributes.TargetMode === "External" }));
}

/** Append a relationship with a fresh rIdN. */
export function addRel(text: string, type: string, target: string, external = false): { text: string; id: string; key: string } {
  const idx = indexXml(text);
  const root = idx.elements[0]!;
  const used = new Set(relsOf(text).map((r) => r.id));
  let n = used.size + 1;
  while (used.has(`rId${n}`)) n++;
  const id = `rId${n}`;
  const el = `<${prefixOf(root.name)}Relationship Id="${id}" Type="${type}" Target="${escapeXmlAttr(target)}"${external ? ' TargetMode="External"' : ""}/>`;
  const out = root.selfClosing ? text.slice(0, root.end).replace(/\s*\/>$/, ">") + el + `</${root.name}>` + text.slice(root.end) : text.slice(0, root.contentEnd) + el + text.slice(root.contentEnd);
  return { text: out, id, key: `rel:${id}` };
}

/** Change a relationship's Target (a hyperlink edited). */
export function setRelTarget(text: string, id: string, target: string): string {
  const idx = indexXml(text);
  const e = idx.elements.find((x) => x.name.endsWith("Relationship") && x.attributes.Id === id);
  if (!e) throw new Error(`no relationship ${id}`);
  const tag = text.slice(e.start, e.selfClosing ? e.end : e.contentStart).replace(/\sTarget\s*=\s*("[^"]*"|'[^']*')/, ` Target="${escapeXmlAttr(target)}"`);
  return text.slice(0, e.start) + tag + text.slice(e.selfClosing ? e.end : e.contentStart);
}

/** Remove a relationship. */
export function removeRel(text: string, id: string): string {
  const idx = indexXml(text);
  const e = idx.elements.find((x) => x.name.endsWith("Relationship") && x.attributes.Id === id);
  return e ? text.slice(0, e.start) + text.slice(e.end) : text;
}

export function contentTypes(text: string): { defaults: Map<string, string>; overrides: Map<string, string> } {
  const idx = indexXml(text);
  const defaults = new Map<string, string>(), overrides = new Map<string, string>();
  for (const e of idx.elements) {
    if (e.name.endsWith("Default")) defaults.set((e.attributes.Extension ?? "").toLowerCase(), e.attributes.ContentType ?? "");
    if (e.name.endsWith("Override")) overrides.set(e.attributes.PartName ?? "", e.attributes.ContentType ?? "");
  }
  return { defaults, overrides };
}

function appendToRoot(text: string, el: (prefix: string) => string): string {
  const idx = indexXml(text);
  const root = idx.elements[0]!;
  return text.slice(0, root.contentEnd) + el(prefixOf(root.name)) + text.slice(root.contentEnd);
}
export function addOverride(text: string, partName: string, contentType: string): { text: string; key: string } {
  return { text: appendToRoot(text, (p) => `<${p}Override PartName="${partName}" ContentType="${contentType}"/>`), key: `override:${partName}` };
}
export function addDefault(text: string, ext: string, contentType: string): { text: string; key: string } {
  return { text: appendToRoot(text, (p) => `<${p}Default Extension="${ext}" ContentType="${contentType}"/>`), key: `default:${ext}` };
}
