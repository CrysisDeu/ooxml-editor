import type { XmlIndex } from "@ooxml-editor/opc-patch";
import { canonicalName } from "@ooxml-editor/keys";

/**
 * Whitespace-only text between elements (indented or line-broken XML: POI test
 * files, python-docx, files passed through Python) carries no content in these
 * schemas, and an edit that joins two elements drops the line break between
 * them (review 6, finding 4). Rules that compare XML text outside the keyed or
 * declared children compare it through `insignificant`, which drops such text.
 * Text inside a text-holding element (`t`, `w:t`, `a:t`, `w:instrText`,
 * `w:delText`, `v`, `f`, `vt:lpstr` …) is kept, so `<w:t> </w:t>` still counts.
 */
const KEEP = /^<(?:[\w.-]+:)?(?:t|instrText|delText|delInstrText|v|f|lpstr|text|si)\b/;

export function insignificant(x: string): string {
  return x
    .replace(/(<[^>]+>)\s+(?=<|\u0001)/g, (m, tag: string) => (!tag.startsWith("</") && !tag.endsWith("/>") && KEEP.test(tag) ? m : tag))
    .replace(/\u0001\s+(?=<|\u0001|$)/g, "\u0001")
    .replace(/(\u0001+)/g, "\u0001");
}

const SPACED = new Set(["w:t", "w:instrText", "w:delText", "w:delInstrText", "t"]);

/**
 * Text elements whose text starts or ends with whitespace and no
 * xml:space="preserve" of their own (an ancestor's does not count; the schemas allow it
 * only on the text element, review 10 finding 6): Word and Excel
 * drop that whitespace (review 7, finding 3). Each as "<name> \"text\"".
 */
export function unpreservedSpace(idx: XmlIndex): string[] {
  const out: string[] = [];
  for (const e of idx.elements) {
    if (!SPACED.has(canonicalName(idx, e)) || e.selfClosing) continue;
    // Character references are the characters they stand for: `&#x20;X` starts with a space (review 8, finding 6).
    // ... and a CDATA section is its text (review 9, finding 6).
    const t = idx.text.slice(e.contentStart, e.contentEnd).replace(/<!\[CDATA\[([\s\S]*?)\]\]>/g, "$1").replace(/&#(x[0-9a-f]+|\d+);/gi, (m, n: string) => {
      const c = n[0] === "x" || n[0] === "X" ? parseInt(n.slice(1), 16) : Number(n);
      return c <= 0x10ffff ? String.fromCodePoint(c) : m;
    });
    if (!t || !/^\s|\s$/.test(t)) continue;
    // Review 10, finding 6: on the text element itself, where the schemas put it (not w:r or w:p).
    if (e.attributes["xml:space"] !== "preserve") out.push(`<${e.name}> "${t.slice(0, 20)}"`);
  }
  return out;
}
