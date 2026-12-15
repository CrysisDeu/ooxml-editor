// Random PPTX edit sequences for the property tests (docs/stories/properties.md): the editor's
// own functions (text body, shapes, slides) on the public fixtures, with an undo stack of
// whole-part before/after values as the editor's History keeps them. No browser.
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import fc from "fast-check";
import { indexXml, openPackage } from "@ooxml-editor/opc-patch";
import { Deck } from "../dist/src/deck.js";
import { applyBody, deleteRange, findShape, insertLineBreak, paraLength, parseBody, replaceText, splitParagraph } from "../dist/src/txbody.js";
import { formatParas, formatRuns } from "../dist/src/format.js";
import { addSlide, deleteSlide, duplicateSlide, layouts, moveSlide } from "../dist/src/slides.js";
import { basicShapeXml, copyWithNewIds, findObject, reorder, setAltText, setShapeColor } from "../dist/src/shapes.js";
import { insertShape, nextShapeId, referencesTo, removeShape, textBoxXml } from "../dist/src/geometry.js";

const here = path.dirname(fileURLToPath(import.meta.url));
export const FIX = path.resolve(here, "../../opc-patch/test/fixtures");
export const FILES = ["pptx-008-placeholders.pptx", "pptx-005-japanese-text.pptx", "pptx-003-table-units.pptx", "pptx-007-group-connectors.pptx", "pptx-020-table-row-growth.pptx"];
export const read = (f) => new Uint8Array(fs.readFileSync(path.join(FIX, f)));

const frac = fc.noBias(fc.integer({ min: 0, max: 999_999 })).map((n) => n / 1_000_000);
const text = fc.string({ unit: fc.constantFrom("a", "B", " ", "&", "<", '"', "'", ">", "中", "文", "😀", "👍🏽", "\t", "é", "ש", "ب"), minLength: 0, maxLength: 6 });
const runFormat = fc.oneof(
  fc.record({ kind: fc.constantFrom("b", "i", "u"), on: fc.boolean() }),
  fc.record({ kind: fc.constant("sz"), pt: fc.integer({ min: 1, max: 400 }) }),
  fc.record({ kind: fc.constant("color"), rgb: fc.constantFrom("FF0000", "00B050", "1F3864") }),
);
const paraFormat = fc.oneof(
  fc.record({ kind: fc.constant("algn"), value: fc.constantFrom("l", "ctr", "r", "just") }),
  fc.record({ kind: fc.constant("bullet"), value: fc.constantFrom("none", "char", "num") }),
  fc.record({ kind: fc.constant("lnSpc"), pct: fc.constantFrom(100, 150, 200) }),
);
/** One user action. `s` picks a slide, `x` a shape, the rest are places in the text. */
export const command = fc.oneof(
  { weight: 4, arbitrary: fc.record({ k: fc.constant("type"), s: frac, x: frac, a: frac, b: frac, text }) },
  { weight: 1, arbitrary: fc.record({ k: fc.constantFrom("enter", "br"), s: frac, x: frac, a: frac, b: frac }) },
  { weight: 2, arbitrary: fc.record({ k: fc.constant("delete"), s: frac, x: frac, a: frac, b: frac, c: frac, d: frac }) },
  { weight: 2, arbitrary: fc.record({ k: fc.constant("run"), s: frac, x: frac, a: frac, b: frac, c: frac, d: frac, f: runFormat }) },
  { weight: 1, arbitrary: fc.record({ k: fc.constant("para"), s: frac, x: frac, a: frac, b: frac, f: paraFormat }) },
  { weight: 1, arbitrary: fc.record({ k: fc.constant("addShape"), s: frac, kind: fc.constantFrom("rect", "roundRect", "ellipse", "line", "arrow"), at: fc.integer({ min: 0, max: 8_000_000 }) }) },
  { weight: 1, arbitrary: fc.record({ k: fc.constant("textBox"), s: frac, at: fc.integer({ min: 0, max: 8_000_000 }) }) },
  { weight: 1, arbitrary: fc.record({ k: fc.constant("dupShape"), s: frac, x: frac }) },
  { weight: 1, arbitrary: fc.record({ k: fc.constant("delShape"), s: frac, x: frac }) },
  { weight: 1, arbitrary: fc.record({ k: fc.constant("zorder"), s: frac, x: frac, to: fc.constantFrom("front", "back") }) },
  { weight: 1, arbitrary: fc.record({ k: fc.constant("color"), s: frac, x: frac, which: fc.constantFrom("fill", "line"), rgb: fc.constantFrom("FF0000", "00FF00", "123456") }) },
  { weight: 1, arbitrary: fc.record({ k: fc.constant("alt"), s: frac, x: frac, text }) },
  { weight: 1, arbitrary: fc.record({ k: fc.constant("addSlide"), s: frac }) },
  { weight: 1, arbitrary: fc.record({ k: fc.constant("dupSlide"), s: frac }) },
  { weight: 1, arbitrary: fc.record({ k: fc.constant("delSlide"), s: frac }) },
  { weight: 1, arbitrary: fc.record({ k: fc.constant("moveSlide"), s: frac, t: frac }) },
  { weight: 1, arbitrary: fc.constant({ k: "undo" }) },
  { weight: 1, arbitrary: fc.constant({ k: "redo" }) },
);
export const sequence = (max = 6) => fc.record({ file: fc.constantFrom(...FILES), cmds: fc.array(command, { minLength: 1, maxLength: max }) });

const graphemes = new Intl.Segmenter(undefined, { granularity: "grapheme" });
function pos(body, a, b) {
  const p = Math.floor(a * body.paras.length);
  const para = body.paras[p];
  const t = para.items.map((it) => (it.kind === "r" ? it.text : "\u0001")).join("");
  const bounds = [...graphemes.segment(t)].map((g) => g.index).concat(paraLength(para));
  return { p, o: bounds[Math.floor(b * bounds.length)] };
}
const ordered = (x, y) => (x.p < y.p || (x.p === y.p && x.o <= y.o) ? [x, y] : [y, x]);

/** Slide parts in presentation order. */
export async function slides(deck) {
  const pres = await deck.readText("ppt/presentation.xml");
  const rels = await deck.readText("ppt/_rels/presentation.xml.rels");
  const byId = new Map([...rels.matchAll(/<Relationship\b[^>]*>/g)].map((m) => [/Id="([^"]+)"/.exec(m[0])[1], /Target="([^"]+)"/.exec(m[0])[1]]));
  return [...pres.matchAll(/<p:sldId\b[^>]*r:id="([^"]+)"/g)].map((m) => "ppt/" + byId.get(m[1]).replace(/^\/?ppt\//, "").replace(/^\.\//, ""));
}
/** Top-level shapes of a slide: [id, has a text body]. */
function shapesOf(text) {
  const idx = indexXml(text);
  const tree = idx.elements.find((e) => e.name === "p:spTree");
  return idx.children(tree).filter((e) => /^p:(sp|cxnSp|pic|graphicFrame|grpSp)$/.test(e.name)).map((sp) => {
    const nv = idx.elements.find((e) => e.name === "p:cNvPr" && e.start > sp.start && e.end < sp.end);
    return { id: nv.attributes.id, name: sp.name, text: sp.name === "p:sp" && idx.elements.some((e) => e.name === "p:txBody" && e.start > sp.start && e.end < sp.end) };
  });
}
const pick = (xs, f) => xs[Math.min(xs.length - 1, Math.floor(f * xs.length))];

/** Run one sequence. Returns the deck, the undo stack and a log of what each step did. */
export async function drive(file, cmds) {
  const orig = read(file);
  const deck = new Deck(await openPackage(orig));
  const done = [], undone = [], log = [];
  const commit = async (changes, what) => {
    const real = [];
    for (const [name, after] of changes) {
      const before = await deck.get(name);
      if (before === after) continue;
      real.push({ name, before, after });
      await deck.put(name, after);
    }
    if (real.length) {
      done.push(real);
      undone.length = 0;
    }
    log.push({ what, changed: real.map((c) => c.name) });
  };
  for (const c of cmds) {
    if (c.k === "undo" || c.k === "redo") {
      const from = c.k === "undo" ? done : undone, to = c.k === "undo" ? undone : done;
      const e = from.pop();
      if (e) {
        for (const ch of c.k === "undo" ? [...e].reverse() : e) await deck.put(ch.name, c.k === "undo" ? ch.before : ch.after);
        to.push(e);
      }
      log.push({ what: c.k, changed: e ? e.map((x) => x.name) : [] });
      continue;
    }
    const parts = await slides(deck);
    const si = Math.min(parts.length - 1, Math.floor(c.s * parts.length));
    const part = parts[si];
    const t = await deck.readText(part);
    const all = shapesOf(t);
    if (["type", "enter", "br", "delete", "run", "para"].includes(c.k)) {
      const withText = all.filter((x) => x.text);
      if (!withText.length) continue;
      const sh = pick(withText, c.x);
      const idx = indexXml(t);
      const body = parseBody(idx, findShape(idx, sh.id));
      const at = pos(body, c.a, c.b);
      if (c.k === "type") replaceText(body, at, at, c.text);
      else if (c.k === "enter") splitParagraph(body, at);
      else if (c.k === "br") insertLineBreak(body, at);
      else if (c.k === "delete") deleteRange(body, ...ordered(at, pos(body, c.c, c.d)));
      else if (c.k === "run") formatRuns(body, ...ordered(at, pos(body, c.c, c.d)), c.f);
      else formatParas(body, at, at, c.f);
      await commit([[part, applyBody(t, body)]], { ...c, part, id: sh.id });
    } else if (c.k === "addShape" || c.k === "textBox") {
      const idx = indexXml(t);
      const id = nextShapeId(idx);
      const box = { x: c.at % 6_000_000, y: (c.at * 7) % 4_000_000, w: 1_000_000, h: 600_000 };
      const xml = c.k === "addShape" ? basicShapeXml(c.kind, id, box, { fill: "4472C4", line: "2F528F" }) : textBoxXml(id, box);
      await commit([[part, insertShape(t, idx, xml)]], { ...c, part, id: String(id) });
    } else {
      const top = all.filter((x) => x.name === "p:sp" || x.name === "p:cxnSp");
      const sh = top.length ? pick(top, c.x ?? 0) : null;
      const idx = indexXml(t);
      if (c.k === "dupShape" && sh) {
        const el = findObject(idx, sh.id);
        const { xml } = copyWithNewIds(t.slice(el.start, el.end), nextShapeId(idx), 152400, 152400);
        if (/r:(embed|id|link)=/.test(xml)) continue; // a picture copy brings its relationship: the editor's paste path, not this one
        await commit([[part, insertShape(t, idx, xml)]], { ...c, part });
      } else if (c.k === "delShape" && sh && !referencesTo(idx, sh.id).length) {
        await commit([[part, removeShape(t, findObject(idx, sh.id))]], { ...c, part, id: sh.id });
      } else if (c.k === "zorder" && sh) await commit([[part, reorder(t, sh.id, c.to)]], { ...c, part, id: sh.id });
      else if (c.k === "color" && sh && sh.name === "p:sp") await commit([[part, setShapeColor(t, sh.id, c.which, c.rgb)]], { ...c, part, id: sh.id });
      else if (c.k === "alt" && sh) await commit([[part, setAltText(t, sh.id, c.text)]], { ...c, part, id: sh.id });
      else if (/Slide$/.test(c.k)) {
        let cs = null;
        if (c.k === "addSlide") cs = await addSlide(deck, si, (await layouts(deck))[0].part);
        else if (c.k === "dupSlide") cs = await duplicateSlide(deck, si);
        else if (c.k === "delSlide" && parts.length > 1) cs = await deleteSlide(deck, si);
        else if (c.k === "moveSlide" && parts.length > 1) cs = await moveSlide(deck, si, Math.min(parts.length - 1, Math.floor(c.t * parts.length)));
        if (cs && typeof cs !== "string") await commit([...cs.parts], { ...c });
        else log.push({ what: { ...c, refused: typeof cs === "string" ? cs : null }, changed: [] });
      }
    }
  }
  return { orig, deck, done, undone, log };
}

/** Undo every step left on the stack (as the editor's History). */
export async function undoAll(r) {
  while (r.done.length) {
    const e = r.done.pop();
    for (const ch of [...e].reverse()) await r.deck.put(ch.name, ch.before);
    r.undone.push(e);
  }
}
export async function redoAll(r) {
  while (r.undone.length) {
    const e = r.undone.pop();
    for (const ch of e) await r.deck.put(ch.name, ch.after);
    r.done.push(e);
  }
}
