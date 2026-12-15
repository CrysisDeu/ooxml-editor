/**
 * f1: PPTX slide add, delete and move for L8-L10. A slide is its part: the saved
 * slides pair with the original ones by part name, so a moved slide is
 * compared with itself wherever it went. Only slide parts declared added
 * (`--add ppt/slides/slideN.xml`) or removed change the expected counts and
 * go unpaired; any other difference in the slide list stays a failure (an
 * undeclared new or lost slide is "missing", as before).
 */
import { openPackage } from "@ooxml-editor/opc-patch";
import { slideParts } from "./pptx-parts.js";

export interface SlidePlan {
  /** Saved slides minus original ones, from the declared parts only. */
  delta: number;
  /** The same for slides LibreOffice prints (hidden ones, show="0", are not exported). */
  pageDelta: number;
  /** [original index, saved index] of the slides both have; null when the list is unchanged (compare slide i with slide i). */
  pairs: [number, number][] | null;
  /** Saved indexes of declared added slides (not compared: L5 and L13 check their XML). */
  added: number[];
  /** Original indexes of slides the save lost without declaring it, and saved ones it gained. */
  missing: { a: number[]; b: number[] };
}

export async function slidePlan(original: Uint8Array, saved: Uint8Array, added: ReadonlySet<string>, removed: ReadonlySet<string>): Promise<SlidePlan> {
  const pa = await openPackage(original);
  const a = await slideParts(pa);
  let b: string[];
  let pb = pa;
  try {
    pb = await openPackage(saved);
    b = await slideParts(pb);
  } catch {
    b = a;
  }
  const hidden = async (pkg: typeof pa, part: string) => /^<p:sld\b[^>]*\sshow="(0|false)"/.test((await pkg.readText(part).catch(() => "")).replace(/^<\?xml[^>]*\?>\s*/, ""));
  const plus = b.filter((p) => added.has(p) && !a.includes(p)), minus = a.filter((p) => removed.has(p) && !b.includes(p));
  const delta = plus.length - minus.length;
  let pageDelta = delta;
  for (const p of plus) if (await hidden(pb, p)) pageDelta--;
  for (const p of minus) if (await hidden(pa, p)) pageDelta++;
  if (a.length === b.length && a.every((p, i) => p === b[i])) return { delta: 0, pageDelta: 0, pairs: null, added: [], missing: { a: [], b: [] } };
  const pairs: [number, number][] = [];
  const addedIdx: number[] = [], missB: number[] = [];
  b.forEach((p, j) => {
    const i = a.indexOf(p);
    if (i >= 0) pairs.push([i, j]);
    else if (added.has(p)) addedIdx.push(j);
    else missB.push(j);
  });
  const missA = a.map((p, i) => (b.includes(p) || removed.has(p) ? -1 : i)).filter((i) => i >= 0);
  return { delta, pageDelta, pairs, added: addedIdx, missing: { a: missA, b: missB } };
}

/**
 * f1: the viewer gives a picture (p:pic) no shape id, so L10 cannot mask a touched picture by
 * its id. For each touched id that is one of the slide's own p:pic, its frame from a:off/a:ext
 * in the original and in the saved slide (a moved or resized picture covers both), as
 * "box:x,y,cx,cy" (EMU), which the viewer masks like a shape frame.
 */
export async function pictureBoxes(original: Uint8Array, saved: Uint8Array, part: string, ids: readonly string[]): Promise<string[]> {
  const out: string[] = [];
  // Review 13, finding 5: a picture whose image changed is not masked (its pixels must still match).
  const [ia, ib] = [await pictureImages(original, part), await pictureImages(saved, part)];
  ids = ids.filter((id) => !ia.has(id) || !ib.has(id) || ia.get(id) === ib.get(id));
  for (const bytes of [original, saved]) {
    let text: string;
    try {
      text = await (await openPackage(bytes)).readText(part);
    } catch {
      continue;
    }
    const { indexXml } = await import("@ooxml-editor/opc-patch");
    const idx = indexXml(text);
    for (const pic of idx.elements.filter((e) => e.name === "p:pic" && idx.elements[e.parent]?.name === "p:spTree")) {
      const c = idx.elements.find((e) => e.name === "p:cNvPr" && e.start > pic.start && e.end < pic.end);
      if (!c || !ids.includes(c.attributes.id ?? "")) continue;
      const off = idx.elements.find((e) => e.name === "a:off" && e.start > pic.start && e.end < pic.end);
      const ext = idx.elements.find((e) => e.name === "a:ext" && e.start > pic.start && e.end < pic.end && idx.elements[e.parent]?.name === "a:xfrm");
      if (off && ext) out.push(`box:${off.attributes.x},${off.attributes.y},${ext.attributes.cx},${ext.attributes.cy}`);
    }
  }
  return out;
}

/**
 * f1: a slide the save moved shows another slide number. Its slide-number boxes are the
 * frames ("box:…", EMU) of every shape of the slide, its layout and its master that holds a
 * slide-number field (a:fld type="slidenum") or is the slide-number placeholder (p:ph
 * type="sldNum"), where that shape has its own a:xfrm. Only pairs whose index changed get them.
 */
export async function slideNumberBoxes(bytes: Uint8Array, part: string): Promise<string[]> {
  const { readRels, relOfType } = await import("./pptx-parts.js");
  const { indexXml } = await import("@ooxml-editor/opc-patch");
  const pkg = await openPackage(bytes);
  const parts = [part];
  try {
    const layout = relOfType(await readRels(pkg, part), "slideLayout");
    if (layout) {
      parts.push(layout);
      const master = relOfType(await readRels(pkg, layout), "slideMaster");
      if (master) parts.push(master);
    }
  } catch {
    // no layout or master: the slide's own shapes only
  }
  const out: string[] = [];
  for (const p of parts) {
    let idx;
    try {
      idx = indexXml(await pkg.readText(p));
    } catch {
      continue;
    }
    for (const sp of idx.elements.filter((e) => e.name === "p:sp")) {
      const inside = (n: string, t: string, v: string) => idx.elements.some((e) => e.name === n && e.attributes[t] === v && e.start > sp.start && e.end < sp.end);
      if (!inside("a:fld", "type", "slidenum") && !inside("p:ph", "type", "sldNum")) continue;
      const off = idx.elements.find((e) => e.name === "a:off" && e.start > sp.start && e.end < sp.end);
      const ext = idx.elements.find((e) => e.name === "a:ext" && e.start > sp.start && e.end < sp.end && idx.elements[e.parent]?.name === "a:xfrm");
      if (off && ext) out.push(`box:${off.attributes.x},${off.attributes.y},${ext.attributes.cx},${ext.attributes.cy}`);
    }
  }
  return out;
}

/**
 * Review 13, finding 5 and review 14, findings 7 and 14: what each picture shows, by its id (PPTX p:pic's
 * p:cNvPr, DOCX wp:docPr): a hash of the image bytes its blip names, and its blip fill without the relationship
 * ids (the crop a:srcRect, the fill mode, and the blip's own effects: a:alphaModFix, a:duotone, a:clrChange …).
 * No editor operation changes a kept picture's look (moving, resizing and alt text do not touch the blip fill), so
 * a change is a failure wherever the names it uses already occur in the file.
 */
export async function pictureImages(bytes: Uint8Array, part: string): Promise<Map<string, string>> {
  const out = new Map<string, string>();
  const { readRels } = await import("./pptx-parts.js");
  const { indexXml } = await import("@ooxml-editor/opc-patch");
  const { createHash } = await import("node:crypto");
  let pkg, text;
  try {
    pkg = await openPackage(bytes);
    text = await pkg.readText(part);
  } catch {
    return out;
  }
  const rels = await readRels(pkg, part).catch(() => new Map<string, { type: string; target: string }>());
  const idx = indexXml(text);
  const docx = part.startsWith("word/");
  for (const pic of idx.elements.filter((e) => (docx ? e.name === "w:drawing" : e.name === "p:pic"))) {
    const inside = (e: { start: number; end: number }) => e.start > pic.start && e.end < pic.end;
    const c = idx.elements.find((e) => inside(e) && (docx ? /(^|:)docPr$/.test(e.name) : e.name === "p:cNvPr"));
    const blip = idx.elements.find((e) => inside(e) && /(^|:)blip$/.test(e.name));
    if (!c?.attributes.id || !blip) continue;
    let fill = idx.elements[blip.parent];
    while (fill && !/(^|:)blipFill$/.test(fill.name) && fill.start > pic.start) fill = idx.elements[fill.parent];
    const rid = Object.entries(blip.attributes).find(([k]) => /:embed$/.test(k))?.[1] ?? "";
    const rel = rels.get(rid);
    let h = "";
    if (rel) {
      const data = await pkg.readPart(rel.target).catch(() => null);
      h = data ? createHash("sha1").update(data).digest("hex") : rel.target;
    }
    const props = fill && /(^|:)blipFill$/.test(fill.name) ? idx.text.slice(fill.start, fill.end).replace(/\s[\w.-]+:(embed|link)="[^"]*"/g, "").replace(/>\s+</g, "><") : "";
    // Review 15, finding 8: the picture's look outside the blip fill too: hidden, its flip and rotation, its
    // geometry and effects (p:spPr / pic:spPr without the position and size), and for DOCX its aspect ratio
    // (the editor's resize keeps it). Position, size and alt text are what the editors change.
    const spPr = idx.elements.find((e) => inside(e) && /(^|:)spPr$/.test(e.name) && e.name !== "wps:spPr");
    const xfrm = spPr && idx.children(spPr).find((e) => e.name === "a:xfrm");
    const geo = spPr ? idx.children(spPr).filter((e) => e.name !== "a:xfrm").map((e) => idx.text.slice(e.start, e.end).replace(/>\s+</g, "><")).join("") : "";
    const ext = docx ? idx.elements.find((e) => inside(e) && e.name === "wp:extent") : undefined;
    const aspect = ext ? (Number(ext.attributes.cx) / Math.max(1, Number(ext.attributes.cy))).toPrecision(3) : "";
    const look = [c.attributes.hidden ?? "", xfrm?.attributes.flipH ?? "", xfrm?.attributes.flipV ?? "", xfrm?.attributes.rot ?? "", geo, aspect].join("|");
    out.set(c.attributes.id, `${h}|${props}|${look}`);
  }
  return out;
}
