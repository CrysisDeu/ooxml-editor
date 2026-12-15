/**
 * XML namespaces of an indexed part (review 6, findings 1 and 2).
 *
 * Office writers differ in prefixes: Excel writes SpreadsheetML in the default
 * namespace (`<worksheet>`), the Open XML SDK writes `<x:worksheet>`, Python's
 * ElementTree writes `<ns0:Relationship>`. Keys and rules match an element by
 * its namespace and local name, so `canonicalName` maps every element to one
 * spelling: unprefixed for SpreadsheetML, package relationships, content types
 * and extended properties; the usual Office prefix (`a:`, `p:`, `w:`, `c:` …)
 * for the others. An element in a namespace not listed here keeps its own name,
 * unless its prefix is one of those spellings (then `{uri}local`), and an
 * element in no namespace is `{}local`, never the SpreadsheetML name (review 7,
 * finding 1). Strict and Transitional share a spelling so rules read both; that
 * they are not mixed in one part is L5's `unknownNames` (names.ts).
 */
import type { XmlElementSpan, XmlIndex } from "@ooxml-editor/opc-patch";

/** Namespace URI -> the spelling used by keys and rules ("" = no prefix). */
const CANON: Record<string, string> = {
  "http://schemas.openxmlformats.org/spreadsheetml/2006/main": "",
  "http://purl.oclc.org/ooxml/spreadsheetml/main": "",
  "http://schemas.openxmlformats.org/package/2006/relationships": "",
  "http://schemas.openxmlformats.org/package/2006/content-types": "",
  "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties": "",
  "http://schemas.openxmlformats.org/drawingml/2006/main": "a",
  "http://purl.oclc.org/ooxml/drawingml/main": "a",
  "http://schemas.openxmlformats.org/presentationml/2006/main": "p",
  "http://purl.oclc.org/ooxml/presentationml/main": "p",
  "http://schemas.openxmlformats.org/wordprocessingml/2006/main": "w",
  "http://purl.oclc.org/ooxml/wordprocessingml/main": "w",
  "http://schemas.openxmlformats.org/drawingml/2006/chart": "c",
  "http://purl.oclc.org/ooxml/drawingml/chart": "c",
  "http://schemas.microsoft.com/office/drawing/2014/chartex": "cx",
  "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes": "vt",
  "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main": "x14",
  "http://schemas.microsoft.com/office/excel/2006/main": "xm",
};

const XML_NS = "http://www.w3.org/XML/1998/namespace";
const SPELLINGS = new Set(Object.values(CANON).filter(Boolean));

/** ISO 29500 Strict URIs and their Transitional twins (the ones this repo reads). */
const STRICT: Record<string, string> = {
  "http://purl.oclc.org/ooxml/spreadsheetml/main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
  "http://purl.oclc.org/ooxml/drawingml/main": "http://schemas.openxmlformats.org/drawingml/2006/main",
  "http://purl.oclc.org/ooxml/presentationml/main": "http://schemas.openxmlformats.org/presentationml/2006/main",
  "http://purl.oclc.org/ooxml/wordprocessingml/main": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
  "http://purl.oclc.org/ooxml/drawingml/chart": "http://schemas.openxmlformats.org/drawingml/2006/chart",
  "http://purl.oclc.org/ooxml/officeDocument/relationships": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
};
/** The relationship namespaces (`r:id` and the like), Transitional and Strict. */
export const REL_NAMESPACES = new Set(["http://schemas.openxmlformats.org/officeDocument/2006/relationships", "http://purl.oclc.org/ooxml/officeDocument/relationships"]);
const cache = new WeakMap<XmlIndex, { uri: (string | null)[]; canon: string[] }>();

const prefixOf = (name: string) => (name.includes(":") ? name.slice(0, name.indexOf(":")) : "");
const localOf = (name: string) => name.slice(name.indexOf(":") + 1);

/** Prefix -> URI in scope at `el` (its own declarations included). */
export function scopeAt(idx: XmlIndex, el: XmlElementSpan): Map<string, string> {
  const chain: XmlElementSpan[] = [];
  for (let e: XmlElementSpan | undefined = el; e; e = e.parent >= 0 ? idx.elements[e.parent] : undefined) chain.unshift(e);
  const m = new Map<string, string>([["xml", XML_NS]]);
  for (const e of chain) for (const [k, v] of Object.entries(e.attributes)) if (k === "xmlns") m.set("", v); else if (k.startsWith("xmlns:")) m.set(k.slice(6), v);
  return m;
}

function build(idx: XmlIndex) {
  let c = cache.get(idx);
  if (c) return c;
  const scopes: Map<string, string>[] = [];
  const uri: (string | null)[] = [];
  const canon: string[] = [];
  idx.elements.forEach((e, i) => {
    const parent = e.parent >= 0 ? scopes[e.parent] : undefined;
    let s = parent ?? new Map<string, string>([["xml", XML_NS]]);
    const own = Object.entries(e.attributes).filter(([k]) => k === "xmlns" || k.startsWith("xmlns:"));
    if (own.length) {
      s = new Map(s);
      for (const [k, v] of own) s.set(k === "xmlns" ? "" : k.slice(6), v);
    }
    scopes[i] = s;
    const u = s.get(prefixOf(e.name)) || null; // xmlns="" undeclares: no namespace
    uri[i] = u;
    const p = u === null ? undefined : CANON[u];
    const pre = prefixOf(e.name);
    canon[i] = p !== undefined ? (p ? `${p}:${localOf(e.name)}` : localOf(e.name))
      : u === null && !pre ? `{}${e.name}`
      : u !== null && SPELLINGS.has(pre) ? `{${u}}${localOf(e.name)}`
      : e.name;
  });
  c = { uri, canon };
  cache.set(idx, c);
  return c;
}

/** The element's name as keys and rules spell it (see the module comment). */
export function canonicalName(idx: XmlIndex, el: XmlElementSpan): string {
  return build(idx).canon[el.index] ?? el.name;
}

/** The namespace URI of the element's name, or null when its prefix is not declared. */
export function namespaceOf(idx: XmlIndex, el: XmlElementSpan): string | null {
  return build(idx).uri[el.index] ?? null;
}

/**
 * Prefixes used on element or attribute names that no xmlns in scope declares
 * (`xml` is predeclared, `xmlns` is not a prefix). Each as "prefix on <element>".
 */
export function undeclaredPrefixes(idx: XmlIndex): string[] {
  const out = new Set<string>();
  const { uri } = build(idx);
  for (const e of idx.elements) {
    const p = prefixOf(e.name);
    if (p && uri[e.index] === null) out.add(`${p} on <${e.name}>`);
    const attrPrefixes = Object.keys(e.attributes).map(prefixOf).filter((x) => x && x !== "xmlns" && x !== "xml");
    if (attrPrefixes.length) {
      const s = scopeAt(idx, e);
      for (const a of attrPrefixes) if (!s.has(a)) out.add(`${a} on <${e.name}>`);
    }
  }
  return [...out];
}

/** True when the part uses an ISO 29500 Strict namespace. */
export const isStrictPart = (idx: XmlIndex): boolean => build(idx).uri.some((u) => !!u && u in STRICT);

/** Each element's namespace URI (null: none, or an undeclared prefix) and canonical name. */
export const uriTable = (idx: XmlIndex): { uri: (string | null)[]; canon: string[] } => build(idx);
