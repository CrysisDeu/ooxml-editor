/**
 * What the pages are drawn from when @silurus/ooxml 0.91.2 throws on a file Word opens
 * (Apache POI test data, p-docx). Only the copy handed to the renderer changes; the editor
 * edits and saves the file's own bytes. Loaded by a dynamic import only after such a
 * failure, so view-only mode and ordinary files never request it.
 *
 * - "framed-drawings": a VML drawing (`w:pict`) in a framed paragraph (`w:framePr`) makes
 *   `DocxDocument.load` throw "Complete text-box content requires the shared story
 *   acquisition adapter" (POI integration/stress010.docx: a `v:line` in a frame). The
 *   drawing is left out of the pages.
 * - "undecodable-images": a picture whose bytes no browser decodes (a PDF image part, POI
 *   Bug51170.docx) makes `renderPage` throw "The source image could not be decoded". Its
 *   relationship points nowhere in the copy, so the renderer draws the page without it.
 * - "bidi-wrappers": the text inside `w:dir` / `w:bdo` (bidirectional embedding and override,
 *   ECMA-376 Part 1 §17.3.2.8 and §17.3.2.3) is not drawn at all (POI integration/stress011.docx,
 *   stress006.docx), so it cannot be edited either. The copy has the wrappers' tags taken out
 *   and their runs kept: the text is drawn, in the paragraph's own direction. Edit mode only
 *   (`needed`, run before the first draw); view-only mode loads none of this.
 *
 * shortcut: both are upstream renderer gaps; drop this module once @silurus/ooxml draws
 * these files (report them upstream with the two POI files).
 */
import { openPackage, type OpcPackage, type TextEdit } from "@ooxml-editor/opc-patch";

export type ViewFix = "framed-drawings" | "undecodable-images" | "bidi-wrappers";

/** The workaround for a renderer error, or null when there is none. */
export function fixFor(e: unknown): ViewFix | null {
  const m = String((e as Error)?.message ?? e);
  if (/shared story acquisition adapter/.test(m)) return "framed-drawings";
  if (/could not be decoded/i.test(m)) return "undecodable-images";
  return null;
}

const STORY = /^word\/(document|header\d*|footer\d*|footnotes|endnotes|comments)\.xml$/;
const RASTER: [number, number[]][] = [
  [0, [0x89, 0x50, 0x4e, 0x47]], // PNG
  [0, [0xff, 0xd8, 0xff]], // JPEG
  [0, [0x47, 0x49, 0x46, 0x38]], // GIF
  [0, [0x42, 0x4d]], // BMP
  [8, [0x57, 0x45, 0x42, 0x50]], // WebP (RIFF....WEBP)
];
/** Formats the renderer decodes itself (EMF, WMF, TIFF) or reads as XML (SVG). */
const OWN: [number, number[]][] = [
  [40, [0x20, 0x45, 0x4d, 0x46]], // EMF " EMF"
  [0, [0xd7, 0xcd, 0xc6, 0x9a]], // placeable WMF
  [0, [0x01, 0x00, 0x09, 0x00]], // WMF
  [0, [0x02, 0x00, 0x09, 0x00]], // WMF
  [0, [0x49, 0x49, 0x2a, 0x00]], // TIFF
  [0, [0x4d, 0x4d, 0x00, 0x2a]], // TIFF
  [0, [0x3c]], // "<": SVG
  [0, [0xef, 0xbb, 0xbf, 0x3c]], // BOM + "<"
];
const has = (b: Uint8Array, sigs: [number, number[]][]) => sigs.some(([at, s]) => s.every((x, i) => b[at + i] === x));

async function decodes(b: Uint8Array): Promise<boolean> {
  if (has(b, OWN)) return true;
  if (!has(b, RASTER)) return false;
  try {
    (await createImageBitmap(new Blob([b.slice().buffer]))).close();
    return true;
  } catch {
    return false;
  }
}

/** Leave out `w:pict` inside framed paragraphs. Returns how many went. */
async function dropFramedDrawings(pkg: OpcPackage): Promise<number> {
  let n = 0;
  for (const e of pkg.entries) {
    if (!STORY.test(e.name)) continue;
    const ix = await pkg.indexXml(e.name);
    const els = ix.elements;
    const framed = new Set<number>();
    for (const el of els) if (el.name.endsWith(":framePr")) framed.add(els[els[el.parent]!.parent]!.index);
    if (!framed.size) continue;
    const edits: TextEdit[] = [];
    for (const el of els) {
      if (!el.name.endsWith(":pict")) continue;
      let p = el.parent;
      while (p >= 0 && !framed.has(p)) p = els[p]!.parent;
      if (p >= 0) edits.push({ start: el.start, end: el.end, insert: "" });
    }
    if (edits.length) await pkg.editPart(e.name, edits);
    n += edits.length;
  }
  return n;
}

/** Point every image relationship whose target no browser decodes at a part that does not exist. */
async function dropUndecodableImages(pkg: OpcPackage): Promise<number> {
  let n = 0;
  const names = new Set(pkg.entries.map((e) => e.name));
  for (const e of pkg.entries) {
    const m = /^(.*\/)?_rels\/([^/]+)\.rels$/.exec(e.name);
    if (!m) continue;
    const dir = m[1] ?? "";
    const ix = await pkg.indexXml(e.name);
    const edits: TextEdit[] = [];
    for (const el of ix.elements) {
      const a = el.attributes;
      if (!el.name.endsWith("Relationship") || !/\/image$/.test(a.Type ?? "") || a.TargetMode === "External" || !a.Target) continue;
      const target = new URL(a.Target, `http://x/${dir}`).pathname.slice(1);
      if (!names.has(target) || (await decodes(await pkg.readPart(target)))) continue;
      const tag = ix.text.slice(el.start, el.contentStart);
      const at = /\bTarget\s*=\s*(["'])/.exec(tag);
      if (!at) continue;
      const close = tag.indexOf(at[1]!, at.index + at[0].length);
      edits.push({ start: el.start + close, end: el.start + close, insert: ".not-drawn" });
    }
    if (edits.length) await pkg.editPart(e.name, edits);
    n += edits.length;
  }
  return n;
}

const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
/** `w:dir` / `w:bdo` elements of a story part (by namespace, whatever the prefix). */
function bidiWrappers(text: string, ix: Awaited<ReturnType<OpcPackage["indexXml"]>>) {
  const pre = [...text.slice(0, ix.elements[0]?.contentStart ?? 0).matchAll(/xmlns:(\w+)\s*=\s*["']([^"']*)["']/g)].filter((m) => m[2] === W_NS).map((m) => m[1]);
  return ix.elements.filter((e) => pre.some((p) => e.name === `${p}:dir` || e.name === `${p}:bdo`));
}

/** Leave the `w:dir` / `w:bdo` tags out, keeping what they hold. */
async function unwrapBidi(pkg: OpcPackage): Promise<number> {
  let n = 0;
  for (const e of pkg.entries) {
    if (!STORY.test(e.name)) continue;
    const text = await pkg.readText(e.name);
    if (!/:(dir|bdo)[\s>/]/.test(text)) continue;
    const ix = await pkg.indexXml(e.name);
    const els = bidiWrappers(text, ix);
    if (!els.length) continue;
    const edits: TextEdit[] = els.flatMap((el) => (el.selfClosing ? [{ start: el.start, end: el.end, insert: "" }] : [{ start: el.start, end: el.contentStart, insert: "" }, { start: el.contentEnd, end: el.end, insert: "" }]));
    edits.sort((a, b) => a.start - b.start);
    await pkg.editPart(e.name, edits);
    n += els.length;
  }
  return n;
}

/** The workarounds a file needs before it is drawn at all (the ones no error announces). */
export async function needed(bytes: Uint8Array): Promise<ViewFix[]> {
  const pkg = await openPackage(bytes);
  for (const e of pkg.entries) {
    if (!STORY.test(e.name)) continue;
    const text = await pkg.readText(e.name);
    if (/:(dir|bdo)[\s>/]/.test(text) && bidiWrappers(text, await pkg.indexXml(e.name)).length) return ["bidi-wrappers"];
  }
  return [];
}

/** The bytes to draw `bytes` from with `fixes` applied, and how many objects were left out. */
export async function viewCopy(bytes: Uint8Array, fixes: ReadonlySet<ViewFix>): Promise<{ bytes: Uint8Array; left: number }> {
  const pkg = await openPackage(bytes);
  let left = 0;
  if (fixes.has("framed-drawings")) left += await dropFramedDrawings(pkg);
  if (fixes.has("undecodable-images")) left += await dropUndecodableImages(pkg);
  // Unwrapped bidi text is still drawn, so it is not counted as left out.
  const unwrapped = fixes.has("bidi-wrappers") ? await unwrapBidi(pkg) : 0;
  return { bytes: left || unwrapped ? await pkg.save() : bytes, left };
}
