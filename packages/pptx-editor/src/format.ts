/**
 * Text formatting on the txbody model: bold, italic, underline, size, colour
 * on runs (a:rPr), alignment, bullets and line spacing on paragraphs
 * (a:pPr). Only those attributes and children change; every other byte of
 * the property element is kept, and new children go where the schema puts
 * them (CT_TextCharacterProperties, CT_TextParagraphProperties).
 *
 * Declared to the harness with the `fmt` key next to the text body
 * (`p:txBody{fmt,p:<n>}` or `p:spTree{shape:<id>/txBody,shape:<id>/fmt,…}`): it
 * lets exactly these attributes and children differ (docs/lossless.md, L11).
 */
import { comparePos, itemLength, type Body, type Para, type Pos, type RunItem } from "./txbody.js";

export type RunFormat =
  | { kind: "b" | "i"; on: boolean }
  | { kind: "u"; on: boolean }
  | { kind: "sz"; pt: number }
  | { kind: "color"; rgb: string };
export type ParaFormat =
  | { kind: "algn"; value: "l" | "ctr" | "r" | "just" }
  | { kind: "bullet"; value: "none" | "char" | "num" }
  | { kind: "lnSpc"; pct: number };

/** Children of a:rPr in schema order (fill comes after a:ln). */
const R_ORDER = ["a:ln", "a:noFill", "a:solidFill", "a:gradFill", "a:blipFill", "a:pattFill", "a:grpFill", "a:effectLst", "a:effectDag", "a:highlight", "a:uLnTx", "a:uLn", "a:uFillTx", "a:uFill", "a:latin", "a:ea", "a:cs", "a:sym", "a:hlinkClick", "a:hlinkMouseOver", "a:rtl", "a:extLst"];
const P_ORDER = ["a:lnSpc", "a:spcBef", "a:spcAft", "a:buClrTx", "a:buClr", "a:buSzTx", "a:buSzPct", "a:buSzPts", "a:buFontTx", "a:buFont", "a:buNone", "a:buAutoNum", "a:buChar", "a:buBlip", "a:tabLst", "a:defRPr", "a:extLst"];
const FILLS = new Set(["a:noFill", "a:solidFill", "a:gradFill", "a:blipFill", "a:pattFill", "a:grpFill"]);
const BULLETS = new Set(["a:buNone", "a:buAutoNum", "a:buChar", "a:buBlip"]);

/** Top-level children of a property element's source: [name, source]. */
function children(src: string): { tag: string; open: string; kids: [string, string][]; close: string } {
  const m = /^<([\w:]+)([^>]*?)(\/?)>/.exec(src);
  if (!m) throw new Error(`not an element: ${src.slice(0, 30)}`);
  const tag = m[1]!;
  if (m[3]) return { tag, open: `<${tag}${m[2]}>`, kids: [], close: `</${tag}>` };
  const inner = src.slice(m[0].length, src.length - `</${tag}>`.length);
  const kids: [string, string][] = [];
  let i = 0;
  while (i < inner.length) {
    const lt = inner.indexOf("<", i);
    if (lt < 0) break;
    const k = /^<([\w:]+)[^>]*?(\/?)>/.exec(inner.slice(lt))!;
    const name = k[1]!;
    let end: number;
    if (k[2]) end = lt + k[0].length;
    else {
      // Find the matching close tag, counting nested elements of the same name.
      let depth = 0, at = lt;
      const re = new RegExp(`<(/?)${name.replace(/[.]/g, "\\.")}(?=[\\s/>])[^>]*?(/?)>`, "g");
      re.lastIndex = lt;
      for (let x = re.exec(inner); x; x = re.exec(inner)) {
        if (x[1]) depth--;
        else if (!x[2]) depth++;
        if (depth === 0) {
          at = x.index + x[0].length;
          break;
        }
      }
      end = at;
    }
    kids.push([name, inner.slice(lt, end)]);
    i = end;
  }
  return { tag, open: `<${tag}${m[2]}>`, kids, close: `</${tag}>` };
}

function build(p: ReturnType<typeof children>): string {
  if (!p.kids.length) return p.open.replace(/>$/, "/>");
  return p.open + p.kids.map((k) => k[1]).join("") + p.close;
}

function setAttr(open: string, name: string, value: string | null): string {
  const re = new RegExp(`\\s${name}="[^"]*"`);
  const rest = open.replace(re, "");
  if (value === null) return rest;
  return rest.replace(/^(<[\w:]+)/, `$1 ${name}="${value}"`);
}

function putChild(p: ReturnType<typeof children>, order: string[], name: string, xml: string | null, replace: (n: string) => boolean): void {
  p.kids = p.kids.filter(([n]) => !replace(n));
  if (xml === null) return;
  const rank = order.indexOf(name);
  let at = p.kids.findIndex(([n]) => order.indexOf(n) > rank);
  if (at < 0) at = p.kids.length;
  p.kids.splice(at, 0, [name, xml]);
}

/** A run's a:rPr with one format applied ("" = no rPr yet). */
export function applyRunFormat(rPr: string, f: RunFormat): string {
  const p = children(rPr || "<a:rPr/>");
  if (f.kind === "b" || f.kind === "i") p.open = setAttr(p.open, f.kind, f.on ? "1" : "0");
  else if (f.kind === "u") p.open = setAttr(p.open, "u", f.on ? "sng" : "none");
  else if (f.kind === "sz") p.open = setAttr(p.open, "sz", String(Math.round(Math.min(4000, Math.max(1, f.pt)) * 100)));
  else if (f.kind === "color") {
    if (!/^[0-9A-F]{6}$/i.test(f.rgb)) throw new Error(`bad colour ${f.rgb}`);
    putChild(p, R_ORDER, "a:solidFill", `<a:solidFill><a:srgbClr val="${f.rgb.toUpperCase()}"/></a:solidFill>`, (n) => FILLS.has(n));
  }
  return build(p);
}

const BULLET_MARGIN = 342900;

export function applyParaFormat(pPr: string, f: ParaFormat): string {
  const p = children(pPr || "<a:pPr/>");
  if (f.kind === "algn") p.open = setAttr(p.open, "algn", f.value);
  else if (f.kind === "lnSpc") putChild(p, P_ORDER, "a:lnSpc", `<a:lnSpc><a:spcPct val="${Math.round(f.pct * 1000)}"/></a:lnSpc>`, (n) => n === "a:lnSpc");
  else {
    const xml = f.value === "none" ? "<a:buNone/>" : f.value === "char" ? '<a:buFont typeface="Arial"/><a:buChar char="&#8226;"/>' : '<a:buFont typeface="+mj-lt"/><a:buAutoNum type="arabicPeriod"/>';
    p.kids = p.kids.filter(([n]) => !BULLETS.has(n) && n !== "a:buFont" && n !== "a:buFontTx");
    if (f.value !== "none") {
      putChild(p, P_ORDER, "a:buFont", xml.slice(0, xml.indexOf("/>") + 2), () => false);
      putChild(p, P_ORDER, f.value === "char" ? "a:buChar" : "a:buAutoNum", xml.slice(xml.indexOf("/>") + 2), () => false);
      if (!/\smarL="/.test(p.open)) p.open = setAttr(p.open, "marL", String(BULLET_MARGIN));
      if (!/\sindent="/.test(p.open)) p.open = setAttr(p.open, "indent", String(-BULLET_MARGIN));
    } else putChild(p, P_ORDER, "a:buNone", xml, () => false);
  }
  const out = build(p);
  return out === "<a:pPr/>" && !pPr ? "" : out;
}

/** Split the runs of a paragraph at offset o; returns the item index after the boundary. */
function cut(p: Para, o: number): number {
  let at = 0;
  for (let i = 0; i < p.items.length; i++) {
    const it = p.items[i]!;
    const len = itemLength(it);
    if (o === at) return i;
    if (o < at + len && it.kind === "r") {
      p.items.splice(i, 1, { ...it, text: it.text.slice(0, o - at) }, { ...it, text: it.text.slice(o - at) });
      return i + 1;
    }
    at += len;
  }
  return p.items.length;
}

const touch = (body: Body, p: Para) => {
  p.dirty = true;
  if (p.key !== null) body.touched.add(p.key);
};

/**
 * Apply a run format to [a, b). An empty range (a caret) formats the whole
 * paragraph it is in, and its end mark (so text typed after keeps it).
 */
export function formatRuns(body: Body, a: Pos, b: Pos, f: RunFormat): void {
  if (comparePos(a, b) > 0) [a, b] = [b, a];
  const whole = comparePos(a, b) === 0;
  for (let k = a.p; k <= b.p; k++) {
    const p = body.paras[k]!;
    const len = p.items.reduce((n, it) => n + itemLength(it), 0);
    const from = whole || k > a.p ? 0 : a.o, to = whole || k < b.p ? len : b.o;
    const i = cut(p, from), j = cut(p, to);
    let changed = false;
    for (const it of p.items.slice(i, j)) {
      if (it.kind !== "r" || !it.text) continue;
      (it as RunItem).rPr = applyRunFormat(it.rPr, f);
      changed = true;
    }
    // The end mark carries the format when the whole paragraph is formatted, or it has no text.
    if (from === 0 && to === len) {
      const em = p.endPara ? p.endPara.replace(/^<a:endParaRPr\b/, "<a:rPr").replace(/<\/a:endParaRPr>$/, "</a:rPr>") : "";
      if (em || !len) {
        p.endPara = applyRunFormat(em, f).replace(/^<a:rPr\b/, "<a:endParaRPr").replace(/<\/a:rPr>$/, "</a:endParaRPr>");
        changed = true;
      }
    }
    // Neighbour runs that now share their properties stay separate: merging would change more runs than the selection.
    if (changed) touch(body, p);
  }
}

/** Apply a paragraph format to every paragraph [a.p, b.p]. */
export function formatParas(body: Body, a: Pos, b: Pos, f: ParaFormat): void {
  const [x, y] = comparePos(a, b) <= 0 ? [a.p, b.p] : [b.p, a.p];
  for (let k = x; k <= y; k++) {
    const p = body.paras[k]!;
    const next = applyParaFormat(p.pPr, f);
    if (next === p.pPr) continue;
    p.pPr = next;
    touch(body, p);
  }
}

/** The whole body as a range. */
export function wholeBody(body: Body): [Pos, Pos] {
  const last = body.paras.length - 1;
  return [{ p: 0, o: 0 }, { p: last, o: body.paras[last]!.items.reduce((n, it) => n + itemLength(it), 0) }];
}
