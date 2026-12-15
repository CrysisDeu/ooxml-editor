/**
 * Pictures (f3): an inline w:drawing for a new media part, its size and its alt text.
 * The image's pixel size is read from the file's own header (PNG IHDR, JPEG SOF,
 * GIF logical screen); no decoder is loaded.
 */
import { indexXml, type XmlElementSpan } from "@ooxml-editor/opc-patch";
import { EditRefused, type Para } from "./para.js";
import { escapeXmlAttr } from "./xml-text.js";
import { R_NS, relPrefix } from "./links.js";

export const WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
const A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main";
const PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture";
export const EMU_PER_PX = 9525;

export interface ImageKind {
  ext: "png" | "jpeg" | "gif";
  mime: string;
  w: number;
  h: number;
}

/** Format and pixel size from the first bytes; null when it is none of PNG, JPEG, GIF. */
export function sniffImage(b: Uint8Array): ImageKind | null {
  const u16 = (i: number) => (b[i]! << 8) | b[i + 1]!;
  const u32 = (i: number) => ((b[i]! << 24) >>> 0) + (b[i + 1]! << 16) + (b[i + 2]! << 8) + b[i + 3]!;
  if (b.length > 24 && b[0] === 0x89 && b[1] === 0x50 && b[2] === 0x4e && b[3] === 0x47) return { ext: "png", mime: "image/png", w: u32(16), h: u32(20) };
  if (b.length > 10 && b[0] === 0x47 && b[1] === 0x49 && b[2] === 0x46) return { ext: "gif", mime: "image/gif", w: b[6]! | (b[7]! << 8), h: b[8]! | (b[9]! << 8) };
  if (b.length > 4 && b[0] === 0xff && b[1] === 0xd8) {
    for (let i = 2; i + 9 < b.length; ) {
      if (b[i] !== 0xff) return null;
      const m = b[i + 1]!;
      if (m === 0xd8 || (m >= 0xd0 && m <= 0xd7) || m === 0x01) {
        i += 2;
        continue;
      }
      const len = u16(i + 2);
      // SOF0..SOF15 except DHT (C4), JPG (C8), DAC (CC)
      if (m >= 0xc0 && m <= 0xcf && m !== 0xc4 && m !== 0xc8 && m !== 0xcc) return { ext: "jpeg", mime: "image/jpeg", h: u16(i + 5), w: u16(i + 7) };
      i += 2 + len;
    }
  }
  return null;
}

/** Fit (w, h) pixels into maxW pixels, keeping the ratio. EMU. */
export function fitEmu(w: number, h: number, maxWpx: number): { cx: number; cy: number } {
  if (!(w > 0 && h > 0)) throw new EditRefused("the image has no size");
  const k = w > maxWpx ? maxWpx / w : 1;
  return { cx: Math.round(w * k * EMU_PER_PX), cy: Math.round(h * k * EMU_PER_PX) };
}

/** The w:drawing of an inline picture; namespaces the part does not declare on its root are declared here. */
export function drawingXml(o: { partText: string; rid: string; docPrId: number; name: string; descr: string; cx: number; cy: number }): string {
  const rootTag = /<[\w.:-]+\s[^>]*>/.exec(o.partText.replace(/^<\?xml[^>]*\?>/, ""))?.[0] ?? "";
  const has = (p: string, ns: string) => rootTag.includes(`xmlns:${p}="${ns}"`);
  const wpNs = has("wp", WP_NS) ? "" : ` xmlns:wp="${WP_NS}"`;
  const aNs = has("a", A_NS) ? "" : ` xmlns:a="${A_NS}"`;
  const picNs = has("pic", PIC_NS) ? "" : ` xmlns:pic="${PIC_NS}"`;
  const rp = relPrefix(o.partText);
  const embed = rp ? `${rp}:embed="${o.rid}"` : `xmlns:r="${R_NS}" r:embed="${o.rid}"`;
  const nm = escapeXmlAttr(o.name);
  return `<w:drawing><wp:inline${wpNs} distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${o.cx}" cy="${o.cy}"/><wp:docPr id="${o.docPrId}" name="Picture ${o.docPrId}" descr="${escapeXmlAttr(o.descr)}"/><a:graphic${aNs}><a:graphicData uri="${PIC_NS}"><pic:pic${picNs}><pic:nvPicPr><pic:cNvPr id="0" name="${nm}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip ${embed}/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${o.cx}" cy="${o.cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>`;
}

export interface PictureAt {
  drawing: XmlElementSpan;
  /** wp:docPr id. */
  id: string;
  /** Visible offset the picture sits at. */
  at: number;
  cx: number;
  cy: number;
  descr: string;
}

/** The DrawingML pictures (wp:inline or wp:anchor with a wp:docPr) of a paragraph, with the offset each sits at. */
export function picturesIn(para: Para): PictureAt[] {
  const idx = para.idx;
  const out: PictureAt[] = [];
  for (const d of idx.elements.filter((e) => e.name === "w:drawing")) {
    const inner = idx.elements.filter((e) => e.start > d.start && e.end < d.end);
    const pr = inner.find((e) => /(^|:)docPr$/.test(e.name));
    const ext = inner.find((e) => /(^|:)extent$/.test(e.name) && idx.elements[e.parent] && /(^|:)(inline|anchor)$/.test(idx.elements[e.parent]!.name));
    if (!pr || !ext) continue;
    // A picture inside a text box is the text box's, not this paragraph's.
    if (idx.elements.some((e) => e.name === "w:txbxContent" && e.start < d.start && d.end < e.end)) continue;
    const at = para.segs.filter((s) => s.el.start < d.start).reduce((n, s) => Math.max(n, s.off + s.len), 0);
    out.push({ drawing: d, id: pr.attributes.id ?? "", at, cx: Number(ext.attributes.cx), cy: Number(ext.attributes.cy), descr: pr.attributes.descr ?? "" });
  }
  return out;
}

/** Scale a picture to cx x cy EMU: wp:extent and the picture's own a:ext change, nothing else. */
export function resizePicture(para: Para, p: PictureAt, cx: number, cy: number): string {
  if (!(cx >= 9525 && cy >= 9525 && cx <= 20116800 && cy <= 20116800)) throw new EditRefused("picture size: 1 px to 22 inches");
  const { src } = para;
  const d = src.slice(p.drawing.start, p.drawing.end);
  const di = indexXml(d);
  const edits: { start: number; end: number; insert: string }[] = [];
  const set = (e: XmlElementSpan) => {
    const tag = d.slice(e.start, e.selfClosing ? e.end : e.contentStart).replace(/\scx="\d+"/, ` cx="${cx}"`).replace(/\scy="\d+"/, ` cy="${cy}"`);
    edits.push({ start: e.start, end: e.selfClosing ? e.end : e.contentStart, insert: tag });
  };
  const ext = di.elements.find((e) => /(^|:)extent$/.test(e.name));
  if (!ext) throw new EditRefused("this picture has no size to change");
  set(ext);
  // The picture's own transform (pic:spPr/a:xfrm/a:ext), when the drawing is a single picture.
  const pics = di.elements.filter((e) => /(^|:)pic$/.test(e.name));
  if (pics.length === 1) {
    const sp = di.elements.find((e) => /(^|:)spPr$/.test(e.name) && e.start > pics[0]!.start && e.end < pics[0]!.end);
    const x = sp && di.elements.find((e) => /(^|:)ext$/.test(e.name) && e.start > sp.start && e.end < sp.end && /(^|:)xfrm$/.test(di.elements[e.parent]?.name ?? ""));
    if (x) set(x);
  }
  let out = d;
  for (const e of edits.sort((a, b) => b.start - a.start)) out = out.slice(0, e.start) + e.insert + out.slice(e.end);
  return src.slice(0, p.drawing.start) + out + src.slice(p.drawing.end);
}

/** Set a picture's alt text (wp:docPr descr). */
export function setPictureAlt(para: Para, p: PictureAt, text: string): string {
  const { src } = para;
  const d = src.slice(p.drawing.start, p.drawing.end);
  const m = /<([\w.-]+:)?docPr\b[^>]*?(\/?>)/.exec(d);
  if (!m) throw new EditRefused("this picture has no description field");
  let tag = m[0];
  const v = escapeXmlAttr(text);
  tag = /\sdescr="/.test(tag) ? tag.replace(/\sdescr="[^"]*"/, ` descr="${v}"`) : tag.replace(/\s*(\/?>)$/, ` descr="${v}"$1`);
  return src.slice(0, p.drawing.start) + d.slice(0, m.index) + tag + d.slice(m.index + m[0].length) + src.slice(p.drawing.end);
}
