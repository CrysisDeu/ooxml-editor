/**
 * Hyperlinks (f3): wrap the runs of a range in a w:hyperlink to an external
 * relationship, find the link at an offset, unwrap one. The runs take the
 * Hyperlink character style when the file has it, else Word's blue underline.
 */
import type { XmlElementSpan } from "@ooxml-editor/opc-patch";
import { EditRefused, parsePara, RPR_ORDER, setChild, type Para } from "./para.js";
import { cutAt } from "./track.js";

export interface LinkAt {
  rid: string;
  /** The w:hyperlink element in the paragraph source. */
  el: XmlElementSpan;
  /** Visible text range it covers. */
  from: number;
  to: number;
}

/** The w:hyperlink with an r:id that holds offset o (between its first and last character). */
export function linkAt(para: Para, o: number): LinkAt | null {
  for (const s of para.segs) {
    const ridOf = (w: XmlElementSpan) => Object.entries(w.attributes).find(([k]) => /^[\w.-]+:id$/.test(k) && k !== "w:id" && !k.startsWith("xmlns"))?.[1];
    const h = s.wrappers.find((w) => w.name === "w:hyperlink" && ridOf(w));
    if (!h || !(s.off <= o && o <= s.off + s.len)) continue;
    const segs = para.segs.filter((x) => x.wrappers.includes(h));
    return { rid: ridOf(h)!, el: h, from: segs[0]!.off, to: segs[segs.length - 1]!.off + segs[segs.length - 1]!.len };
  }
  return null;
}

const linkRPr = (styled: boolean) => (rPr: string) => {
  if (styled) return setChild(rPr || "<w:rPr/>", "w:rStyle", '<w:rStyle w:val="Hyperlink"/>', RPR_ORDER);
  let r = setChild(rPr || "<w:rPr/>", "w:color", '<w:color w:val="0563C1"/>', RPR_ORDER);
  r = setChild(r, "w:u", '<w:u w:val="single"/>', RPR_ORDER);
  return r;
};

/** Wrap the visible text [a, b) in a hyperlink to relationship `rid`. */
export const R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

/** The relationships prefix the part declares on its root, or null (then the new element declares r: itself). */
export function relPrefix(partText: string): string | null {
  const root = /<[\w.:-]+\s[^>]*>/.exec(partText.replace(/^<\?xml[^>]*\?>/, ""))?.[0] ?? "";
  const m = new RegExp(`\\sxmlns:([\\w.-]+)="${R_NS.replace(/[./]/g, "\\$&")}"`).exec(root);
  return m ? m[1]! : null;
}

/** `prefix:id="rid"`, declaring the prefix on the element when the part's root does not. */
export const relAttr = (partText: string, local: string, rid: string) => {
  const p = relPrefix(partText);
  return p ? `${p}:${local}="${rid}"` : `xmlns:r="${R_NS}" r:${local}="${rid}"`;
};

export function wrapLink(para: Para, a: number, b: number, rid: string, styled: boolean, partText = `<w:document xmlns:r="${R_NS}">`): string {
  if (a >= b) throw new EditRefused("select the text for the link first");
  for (const s of para.segs) if (s.off < b && s.off + s.len > a && (s.noType || s.wrappers.length)) throw new EditRefused(s.noType ? `cannot link inside a ${s.noType}` : `the selection is inside a ${s.wrappers[0]!.name}; links go on plain text`);
  const p = cutAt(cutAt(para, b), a);
  const runs = [...new Set(p.segs.filter((s) => s.off >= a && s.off + s.len <= b).map((s) => s.run))];
  if (!runs.length) throw new EditRefused("nothing to link");
  if (runs.some((r) => r.parent !== p.p.index)) throw new EditRefused("links go on plain text");
  // What sits between the runs goes into the link with them; a field or a drawing there is refused.
  const first = runs[0]!, last = runs[runs.length - 1]!;
  const inner = p.src.slice(first.start, last.end);
  if (/<w:(fldChar|drawing|pict|object|hyperlink|sdt|ins|del)\b/.test(inner)) throw new EditRefused("the selection holds a field, drawing, link or tracked change");
  const style = linkRPr(styled);
  let body = "";
  let at = first.start;
  for (const r of runs) {
    body += p.src.slice(at, r.start);
    const rPr = p.idx.children(r).find((k) => k.name === "w:rPr");
    const rSrc = rPr ? p.src.slice(rPr.start, rPr.end) : "";
    const open = p.src.slice(r.start, r.contentStart);
    const rest = rPr ? p.src.slice(r.contentStart, rPr.start) + p.src.slice(rPr.end, r.contentEnd) : p.src.slice(r.contentStart, r.contentEnd);
    body += open + style(rSrc) + rest + "</w:r>";
    at = r.end;
  }
  return p.src.slice(0, first.start) + `<w:hyperlink ${relAttr(partText, "id", rid)} w:history="1">${body}</w:hyperlink>` + p.src.slice(last.end);
}

/** Unwrap a hyperlink; its runs lose the Hyperlink character style (Word's Remove Hyperlink). */
export function unwrapLink(para: Para, l: LinkAt): string {
  const { src } = para;
  // The look a link takes (wrapLink): the Hyperlink style, or Word's blue and single underline together.
  const inner = src
    .slice(l.el.contentStart, l.el.contentEnd)
    .replace(/<w:rStyle w:val="Hyperlink"\/>/g, "")
    .replace(/<w:rPr>((?:(?!<\/w:rPr>)[\s\S])*)<\/w:rPr>/g, (m, k: string) => (k.includes('<w:color w:val="0563C1"/>') && k.includes('<w:u w:val="single"/>') ? `<w:rPr>${k.replace('<w:color w:val="0563C1"/>', "").replace('<w:u w:val="single"/>', "")}</w:rPr>` : m))
    .replace(/<w:rPr><\/w:rPr>/g, "");
  return src.slice(0, l.el.start) + inner + src.slice(l.el.end);
}

/** Point a hyperlink at another relationship. */
export function relinkTo(para: Para, l: LinkAt, rid: string): string {
  const { src } = para;
  const tag = src.slice(l.el.start, l.el.contentStart).replace(/(\s[\w.-]+:id=")[^"]*"/, `$1${rid}"`);
  return src.slice(0, l.el.start) + tag + src.slice(l.el.contentStart);
}

/** An absolute http(s) or mailto URL, else refused. */
export function checkUrl(url: string): string {
  const u = url.trim();
  if (!/^(https?:\/\/[^\s<>"]+|mailto:[^\s<>"]+)$/i.test(u)) throw new EditRefused("a link is an http, https or mailto address");
  return u;
}

export { parsePara };
