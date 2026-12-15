// Property tests for docs/stories/properties.md, PPTX: each PR-xx rule in its own test, over
// random edit sequences (driver.mjs: text, shapes, slides, undo, redo) on the public decks.
// fast-check, fixed seed; at least 200 sequences per rule (OOXML_FC_RUNS raises it, OOXML_FC_SEED
// draws others).
import { test } from "node:test";
import assert from "node:assert/strict";
import fc from "fast-check";
import { indexXml, openPackage } from "@ooxml-editor/opc-patch";
import { applyBody, findShape, paraLength, parseBody, replaceText, deleteRange, splitParagraph, insertLineBreak } from "../dist/src/txbody.js";
import { drive, undoAll, redoAll, sequence, slides, read, FILES } from "./driver.mjs";

import { registerPackageProps, prop as P, opts } from "../../opc-patch/cases/props-common.mjs";

/** The driver's run, in the shape props-common.mjs takes. */
async function run(file, cmds) {
  const r = await drive(file, cmds);
  return { ...r, save: () => r.deck.save(), undoAll: () => undoAll(r), redoAll: () => redoAll(r) };
}
registerPackageProps("pptx", {
  sequence: sequence(),
  run,
  todo: { "PR-29": "bug B-PR29: a part the editor adds (a slide, a picture) gets the clock time as its ZIP entry time (opc-patch entries.ts: zip.js's lastModDate default), so two saves of one deck differ" },
});
const prop = (name, check) => P(name, sequence(), run, check);

async function eachSlide(r, f) {
  for (const part of await slides(r.deck)) await f(part, await r.deck.readText(part));
}
prop("PR-10 pptx: shape ids stay unique on each slide", async (r) => {
  await eachSlide(r, (part, t) => {
    const ids = [...t.matchAll(/<p:cNvPr\b[^>]*\bid="(\d+)"/g)].map((m) => m[1]);
    assert.deepEqual(ids.filter((x, i) => ids.indexOf(x) !== i), [], part);
  });
});
prop("PR-20 pptx: slide ids are unique, in 256..2147483647, and each r:id is a slide relationship", async (r) => {
  const pres = await r.deck.readText("ppt/presentation.xml");
  const rels = await r.deck.readText("ppt/_rels/presentation.xml.rels");
  const ids = [...pres.matchAll(/<p:sldId\b[^>]*\bid="(\d+)"/g)].map((m) => +m[1]);
  assert.deepEqual(ids.filter((x, i) => ids.indexOf(x) !== i), []);
  for (const id of ids) assert.ok(id >= 256 && id <= 2147483647, `sldId ${id}`);
  for (const m of pres.matchAll(/<p:sldId\b[^>]*r:id="([^"]+)"/g)) assert.match(rels, new RegExp(`<Relationship\\b(?=[^>]*Id="${m[1]}")(?=[^>]*Type="[^"]*/slide")`), m[1]);
});
prop("PR-21 pptx: every slide has exactly one slide layout relationship", async (r) => {
  for (const part of await slides(r.deck)) {
    const relsName = part.replace(/([^/]+)$/, "_rels/$1.rels");
    const n = ((await r.deck.readText(relsName)).match(/Type="[^"]*\/slideLayout"/g) ?? []).length;
    assert.equal(n, 1, part);
  }
});
/** Every a:txBody / p:txBody element of every slide, as an index span. */
async function bodies(r, f) {
  await eachSlide(r, (part, t) => {
    const idx = indexXml(t);
    for (const b of idx.elements.filter((e) => e.name === "p:txBody" || e.name === "a:txBody")) f(part, idx, b);
  });
}
prop("PR-22 pptx: every text body keeps its a:bodyPr first and at least one a:p", async (r) => {
  await bodies(r, (part, idx, b) => {
    const kids = idx.children(b).map((e) => e.name);
    assert.equal(kids[0], "a:bodyPr", `${part}: ${kids.join(",")}`);
    assert.ok(kids.includes("a:p"), `${part}: a text body with no paragraph`);
  });
});
prop("PR-23 pptx: in every paragraph a:pPr comes first and a:endParaRPr last", async (r) => {
  await bodies(r, (part, idx, b) => {
    for (const p of idx.children(b).filter((e) => e.name === "a:p")) {
      const kids = idx.children(p).map((e) => e.name);
      const i = kids.indexOf("a:pPr"), j = kids.indexOf("a:endParaRPr");
      assert.ok(i <= 0, `${part}: a:pPr at ${i}: ${kids.join(",")}`);
      assert.ok(j === -1 || j === kids.length - 1, `${part}: a:endParaRPr at ${j}: ${kids.join(",")}`);
    }
  });
});
prop("PR-25 pptx: every font size is in ST_TextFontSize (100..400000) and every b, i is a boolean", async (r) => {
  await eachSlide(r, (part, t) => {
    for (const m of t.matchAll(/<a:(?:rPr|endParaRPr|defRPr)\b[^>]*>/g)) {
      const sz = /\bsz="([^"]*)"/.exec(m[0])?.[1];
      if (sz !== undefined) assert.ok(/^\d+$/.test(sz) && +sz >= 100 && +sz <= 400000, `${part}: ${m[0]}`);
      for (const k of ["b", "i"]) {
        const v = new RegExp(`\\s${k}="([^"]*)"`).exec(m[0])?.[1];
        if (v !== undefined) assert.ok(/^(0|1|true|false)$/.test(v), `${part}: ${m[0]}`);
      }
    }
  });
});
prop("PR-26 pptx: every notes slide and its slide point at each other", async (r) => {
  for (const part of await slides(r.deck)) {
    const relsName = part.replace(/([^/]+)$/, "_rels/$1.rels");
    const m = /Target="([^"]*notesSlide\d*\.xml)"/.exec(await r.deck.readText(relsName));
    if (!m) continue;
    const notes = "ppt/" + m[1].replace(/^\.\.\//, "");
    assert.ok(r.deck.has(notes), `${part} -> ${notes}`);
    const back = await r.deck.readText(notes.replace(/([^/]+)$/, "_rels/$1.rels"));
    assert.match(back, new RegExp(`Target="\\.\\./slides/${part.split("/").pop()}"`), `${notes} does not point back at ${part}`);
  }
});

// ---------- text-only sequences: the model of the expected text, other shapes, the caret ----------

const frac = fc.noBias(fc.integer({ min: 0, max: 999_999 })).map((n) => n / 1_000_000);
const typed = fc.string({ unit: fc.constantFrom("a", "Z", " ", "&", "<", ">", '"', "'", "中", "😀", "👍🏽", "\t", "ש"), minLength: 1, maxLength: 5 });
const textCmd = fc.oneof(
  { weight: 3, arbitrary: fc.record({ k: fc.constant("type"), a: frac, b: frac, text: typed }) },
  { weight: 1, arbitrary: fc.record({ k: fc.constantFrom("enter", "br"), a: frac, b: frac }) },
  { weight: 2, arbitrary: fc.record({ k: fc.constant("delete"), a: frac, b: frac, c: frac, d: frac }) },
);
const textSeq = fc.record({ file: fc.constantFrom(...FILES), x: frac, cmds: fc.array(textCmd, { minLength: 1, maxLength: 8 }) });
const graphemes = new Intl.Segmenter(undefined, { granularity: "grapheme" });
const textOf = (p) => p.items.map((it) => (it.kind === "r" ? it.text : "\u0001")).join("");
function at(body, a, b) {
  const p = Math.floor(a * body.paras.length);
  const t = textOf(body.paras[p]);
  const bounds = [...graphemes.segment(t)].map((g) => g.index).concat(t.length);
  return { p, o: bounds[Math.floor(b * bounds.length)] };
}
/** Run text commands on one shape of slide 1, with a plain-string model of the expected text. */
async function textRun(file, x, cmds, each) {
  const deck = (await openPackage(read(file)));
  const S1 = "ppt/slides/slide1.xml";
  const t0 = await deck.readText(S1);
  const idx0 = indexXml(t0);
  const ids = idx0.elements.filter((e) => e.name === "p:sp").map((sp) => ({ sp, id: idx0.elements.find((e) => e.name === "p:cNvPr" && e.start > sp.start && e.end < sp.end)?.attributes.id })).filter((o) => o.id && idx0.elements.some((e) => e.name === "p:txBody" && e.start > o.sp.start && e.end < o.sp.end));
  if (!ids.length) return;
  const id = ids[Math.min(ids.length - 1, Math.floor(x * ids.length))].id;
  const body = parseBody(idx0, findShape(idx0, id));
  const model = body.paras.map(textOf);
  for (const c of cmds) {
    const a = at(body, c.a, c.b);
    let caret;
    const t = model[a.p];
    if (c.k === "type") {
      caret = replaceText(body, a, a, c.text);
      model[a.p] = t.slice(0, a.o) + c.text + t.slice(a.o);
    } else if (c.k === "enter") {
      caret = splitParagraph(body, a);
      model.splice(a.p, 1, t.slice(0, a.o), t.slice(a.o));
    } else if (c.k === "br") {
      caret = insertLineBreak(body, a);
      model[a.p] = t.slice(0, a.o) + "\u0001" + t.slice(a.o);
    } else {
      const b = at(body, c.c, c.d);
      const [x0, y0] = a.p < b.p || (a.p === b.p && a.o <= b.o) ? [a, b] : [b, a];
      caret = deleteRange(body, x0, y0);
      model.splice(x0.p, y0.p - x0.p + 1, model[x0.p].slice(0, x0.o) + model[y0.p].slice(y0.o));
    }
    await each({ t0, id, body, model, caret, c, out: applyBody(t0, body), idx0 });
  }
}
const tprop = (name, each) =>
  test(name, { timeout: 1_800_000 }, () => fc.assert(fc.asyncProperty(textSeq, ({ file, x, cmds }) => textRun(file, x, cmds, each)), opts));

tprop("PR-27 pptx: the text read back from the slide is the expected text after every step", ({ id, model, out }) => {
  const ix = indexXml(out);
  assert.deepEqual(parseBody(ix, findShape(ix, id)).paras.map(textOf), model);
});
tprop("PR-07 pptx: a text edit in one shape leaves every byte outside that shape as it was", ({ t0, id, out, idx0 }) => {
  const ix = indexXml(out);
  const sp = findShape(ix, id), sp0 = findShape(idx0, id);
  assert.equal(out.slice(0, sp.start), t0.slice(0, sp0.start));
  assert.equal(out.slice(sp.end), t0.slice(sp0.end));
});
tprop("PR-28 pptx: the caret after every step is inside the text, on a character boundary", ({ body, caret }) => {
  assert.ok(caret.p >= 0 && caret.p < body.paras.length, JSON.stringify(caret));
  const t = textOf(body.paras[caret.p]);
  assert.ok(caret.o >= 0 && caret.o <= paraLength(body.paras[caret.p]), JSON.stringify(caret));
  const bounds = new Set([...graphemes.segment(t)].map((g) => g.index).concat(t.length));
  assert.ok(bounds.has(caret.o), `caret ${caret.o} inside a character of ${JSON.stringify(t)}`);
});
