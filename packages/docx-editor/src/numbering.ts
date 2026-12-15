/**
 * word/numbering.xml: find an existing bullet list definition, or add one.
 * Like everything else, the part text is changed by inserting ranges; no
 * existing definition is touched.
 */
import { indexXml, type XmlElementSpan, type XmlIndex } from "@ooxml-editor/opc-patch";

export const NUMBERING_PART = "word/numbering.xml";

interface Defs {
  idx: XmlIndex;
  root: XmlElementSpan;
  abstracts: Map<string, XmlElementSpan>;
  nums: { numId: string; abstractId: string; el: XmlElementSpan }[];
}

function read(text: string): Defs {
  const idx = indexXml(text);
  const root = idx.elements.find((e) => e.name === "w:numbering");
  if (!root) throw new Error("numbering.xml has no w:numbering");
  const abstracts = new Map<string, XmlElementSpan>();
  const nums: Defs["nums"] = [];
  for (const c of idx.children(root)) {
    if (c.name === "w:abstractNum") abstracts.set(c.attributes["w:abstractNumId"] ?? "", c);
    else if (c.name === "w:num") {
      const a = idx.children(c).find((k) => k.name === "w:abstractNumId");
      nums.push({ numId: c.attributes["w:numId"] ?? "", abstractId: a?.attributes["w:val"] ?? "", el: c });
    }
  }
  return { idx, root, abstracts, nums };
}

function level(d: Defs, abstractId: string, ilvl: number): XmlElementSpan | undefined {
  const an = d.abstracts.get(abstractId);
  return an ? d.idx.children(an).find((k) => k.name === "w:lvl" && Number(k.attributes["w:ilvl"]) === ilvl) : undefined;
}

/** Levels (w:ilvl) the list behind numId defines. */
export function levelsOf(text: string, numId: string): Set<number> {
  const d = read(text);
  const n = d.nums.find((x) => x.numId === numId);
  const an = n ? d.abstracts.get(n.abstractId) : undefined;
  return new Set(an ? d.idx.children(an).filter((k) => k.name === "w:lvl").map((k) => Number(k.attributes["w:ilvl"])) : []);
}

/** The first w:num whose level 0 is a bullet, or null. */
export function findBulletNum(text: string): string | null {
  const d = read(text);
  for (const n of d.nums) {
    const lvl = level(d, n.abstractId, 0);
    const fmt = lvl && d.idx.children(lvl).find((k) => k.name === "w:numFmt");
    if (fmt?.attributes["w:val"] === "bullet") return n.numId;
  }
  return null;
}

/**
 * Add a 9-level bullet w:abstractNum after the last one and a w:num after the
 * last one (the schema wants every abstractNum before every num).
 */
export function addBulletDefinition(text: string): { text: string; numId: string; abstractId: string } {
  const d = read(text);
  const maxOf = (xs: string[]) => xs.reduce((m, x) => Math.max(m, Number.isFinite(Number(x)) ? Number(x) : -1), -1);
  const abstractId = String(maxOf([...d.abstracts.keys()]) + 1);
  const numId = String(Math.max(0, maxOf(d.nums.map((n) => n.numId))) + 1);
  const glyphs = ["\u2022", "\u25e6", "\u25aa"];
  const lvls = Array.from({ length: 9 }, (_, k) => `<w:lvl w:ilvl="${k}"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="${glyphs[k % 3]}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${720 * (k + 1)}" w:hanging="360"/></w:pPr></w:lvl>`).join("");
  const abstract = `<w:abstractNum w:abstractNumId="${abstractId}"><w:multiLevelType w:val="hybridMultilevel"/>${lvls}</w:abstractNum>`;
  const num = `<w:num w:numId="${numId}"><w:abstractNumId w:val="${abstractId}"/></w:num>`;
  const kids = d.idx.children(d.root);
  const lastAbstract = [...kids].reverse().find((k) => k.name === "w:abstractNum" || k.name === "w:numPicBullet");
  const firstNum = kids.find((k) => k.name === "w:num");
  const absAt = lastAbstract ? lastAbstract.end : firstNum ? firstNum.start : d.root.selfClosing ? -1 : d.root.contentStart;
  const lastNum = [...kids].reverse().find((k) => k.name === "w:num");
  const numCleanup = kids.find((k) => k.name === "w:numIdMacAtCleanup");
  if (d.root.selfClosing) {
    const open = text.slice(d.root.start, d.root.end).replace(/\s*\/>$/, ">");
    return { text: text.slice(0, d.root.start) + open + abstract + num + "</w:numbering>" + text.slice(d.root.end), numId, abstractId };
  }
  const numAt = lastNum ? lastNum.end : numCleanup ? numCleanup.start : d.root.contentEnd;
  // Insert the later one first so the earlier offset stays valid.
  let out = text.slice(0, numAt) + num + text.slice(numAt);
  out = out.slice(0, absAt) + abstract + out.slice(absAt);
  return { text: out, numId, abstractId };
}

/**
 * Move a whole list left or right (Word: Tab / Shift+Tab on its first item):
 * every level of the list's w:abstractNum gets `delta` twips more w:ind
 * w:left (or w:start). Only the w:ind elements change; null when the list has
 * no level indents or one would go below 0.
 * shortcut: a w:lvlOverride in the w:num that redefines a level is not moved.
 */
export function shiftListIndent(text: string, numId: string, delta: number): { text: string; abstractId: string } | null {
  const d = read(text);
  const n = d.nums.find((x) => x.numId === numId);
  const an = n && d.abstracts.get(n.abstractId);
  if (!n || !an) return null;
  const edits: { start: number; end: number; insert: string }[] = [];
  for (const lvl of d.idx.children(an).filter((k) => k.name === "w:lvl")) {
    const pPr = d.idx.children(lvl).find((k) => k.name === "w:pPr");
    const ind = pPr && d.idx.children(pPr).find((k) => k.name === "w:ind");
    if (!ind) continue;
    const src = text.slice(ind.start, ind.end);
    const attr = /\sw:(left|start)="(-?\d+)"/.exec(src);
    if (!attr) continue;
    const v = Number(attr[2]) + delta;
    if (v < 0) return null;
    edits.push({ start: ind.start, end: ind.end, insert: src.replace(attr[0], ` w:${attr[1]}="${v}"`) });
  }
  if (!edits.length) return null;
  let out = text;
  for (const e of edits.reverse()) out = out.slice(0, e.start) + e.insert + out.slice(e.end);
  return { text: out, abstractId: n.abstractId };
}
