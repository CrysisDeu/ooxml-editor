// Handlers for the PPTX text case tables (docs/stories/pptx.md, "cases" marker with
// handlers=packages/pptx-editor/cases/text.handlers.mjs). They drive the editor's own text-body
// functions (dist/src/txbody.js, format.js) on one shape of a small slide, the same calls the
// browser editor makes per key. Words:
//   actions  caret P:O | select P:O-P:O | select all | type "text" | enter | shift-enter
//            | backspace | delete | format b|i|u on|off | format sz N | format color RRGGBB
//            | para algn l|ctr|r|just | para bullet none|char|num | para lnSpc PCT
//   expects  text "a\nb" (paragraphs joined by \n, a:br shown as \v) | contains "x" | caret P:O | paras N
//            | len+ N (characters added since the start) | paras+ N | run-child TAG at P:O
//            | run-attr ATTR=VALUE at P:O | run-attr ATTR absent at P:O | para-attr ATTR=VALUE at P | para-child TAG at P
//            | well-formed | others-kept | lossless-outside
// Contexts are the starting text bodies below; every action is valid in every context (positions
// are clamped to the body, so `caret 0:3` in an empty body is 0:0).
import assert from "node:assert/strict";
import fs from "node:fs";

let m;
async function mods() {
  m ??= {
    tx: await import("../dist/src/txbody.js"),
    fmt: await import("../dist/src/format.js"),
    opc: await import("@ooxml-editor/opc-patch"),
  };
  return m;
}

const NS = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const OTHER = `<p:sp><p:nvSpPr><p:cNvPr id="9" name="Other"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:p><a:r><a:t>keep</a:t></a:r></a:p></p:txBody></p:sp>`;
const slide = (body) => `<?xml version="1.0"?>\n<p:sld ${NS}><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="T"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/>${body}</p:sp>${OTHER}</p:spTree></p:cSld></p:sld>`;
const tb = (paras) => `<p:txBody><a:bodyPr/><a:lstStyle/>${paras}</p:txBody>`;
const run = (t, rPr = '<a:rPr lang="en-US"/>') => `<a:r>${rPr}<a:t>${t}</a:t></a:r>`;

/** Starting text bodies: the states that change what a key does. */
const BODIES = {
  empty: tb(`<a:p><a:endParaRPr lang="en-US" sz="2400"/></a:p>`),
  plain: tb(`<a:p>${run("Hello world")}<a:endParaRPr lang="en-US"/></a:p>`),
  bold: tb(`<a:p>${run("Bold text", '<a:rPr lang="en-US" b="1"/>')}<a:endParaRPr lang="en-US" b="1"/></a:p>`),
  mixed: tb(`<a:p>${run("Plain ")}${run("bold", '<a:rPr lang="en-US" b="1"/>')}${run(" italic", '<a:rPr lang="en-US" i="1"/>')}<a:endParaRPr lang="en-US"/></a:p>`),
  two: tb(`<a:p><a:pPr algn="ctr"/>${run("First line")}</a:p><a:p>${run("Second line")}<a:endParaRPr lang="en-US"/></a:p>`),
  bullets: tb(`<a:p><a:pPr marL="342900" indent="-342900"><a:buFont typeface="Arial"/><a:buChar char="•"/></a:pPr>${run("Item one")}</a:p><a:p><a:pPr marL="342900" indent="-342900"><a:buFont typeface="Arial"/><a:buChar char="•"/></a:pPr>${run("Item two")}</a:p>`),
  cjk: tb(`<a:p>${run("中文标题文字", '<a:rPr lang="zh-CN" altLang="en-US"><a:ea typeface="SimSun"/></a:rPr>')}<a:endParaRPr lang="zh-CN"/></a:p>`),
  rtl: tb(`<a:p><a:pPr rtl="1" algn="r"/>${run("مرحبا بالعالم", '<a:rPr lang="ar-SA"/>')}<a:endParaRPr lang="ar-SA"/></a:p>`),
  emoji: tb(`<a:p>${run("ok 👍🏽 go")}<a:endParaRPr lang="en-US"/></a:p>`),
  field: tb(`<a:p>${run("Slide ")}<a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="slidenum"><a:rPr lang="en-US"/><a:t>3</a:t></a:fld>${run(" of 9")}<a:endParaRPr lang="en-US"/></a:p>`),
  linebreak: tb(`<a:p>${run("Line one")}<a:br><a:rPr lang="en-US"/></a:br>${run("Line two")}<a:endParaRPr lang="en-US"/></a:p>`),
  escaped: tb(`<a:p>${run("a &amp; b &lt; c")}<a:endParaRPr lang="en-US"/></a:p>`),
  numbered: tb(`<a:p><a:pPr marL="342900" indent="-342900"><a:buFont typeface="+mj-lt"/><a:buAutoNum type="arabicPeriod"/></a:pPr>${run("Step one")}</a:p><a:p><a:pPr marL="342900" indent="-342900"><a:buFont typeface="+mj-lt"/><a:buAutoNum type="arabicPeriod"/></a:pPr>${run("Step two")}</a:p>`),
  levels: tb(`<a:p><a:pPr lvl="0"/>${run("Level one")}</a:p><a:p><a:pPr lvl="1"/>${run("Level two")}</a:p><a:p><a:pPr lvl="2"/>${run("Level three")}</a:p>`),
  link: tb(`<a:p>${run("Go ")}<a:r><a:rPr lang="en-US"><a:hlinkClick r:id="rId9"/></a:rPr><a:t>here</a:t></a:r>${run(" now")}<a:endParaRPr lang="en-US"/></a:p>`),
  autofit: `<p:txBody><a:bodyPr><a:normAutofit fontScale="85000" lnSpcReduction="10000"/></a:bodyPr><a:lstStyle/><a:p>${run("Shrunk to fit")}</a:p></p:txBody>`,
  vertical: `<p:txBody><a:bodyPr vert="eaVert"/><a:lstStyle/><a:p>${run("縦書きの文字", '<a:rPr lang="ja-JP"/>')}</a:p></p:txBody>`,
  thai: tb(`<a:p>${run("ภาษาไทยที่นี่", '<a:rPr lang="th-TH"/>')}<a:endParaRPr lang="th-TH"/></a:p>`),
  devanagari: tb(`<a:p>${run("नमस्ते दुनिया", '<a:rPr lang="hi-IN"/>')}<a:endParaRPr lang="hi-IN"/></a:p>`),
  korean: tb(`<a:p>${run("안녕하세요 세계", '<a:rPr lang="ko-KR"/>')}<a:endParaRPr lang="ko-KR"/></a:p>`),
  combining: tb(`<a:p>${run("cafe\u0301 noe\u0308l")}<a:endParaRPr lang="en-US"/></a:p>`),
  zwj: tb(`<a:p>${run("fam 👨‍👩‍👧 🇯🇵 end")}<a:endParaRPr lang="en-US"/></a:p>`),
  tabs: tb(`<a:p>${run("a\tb\tc")}<a:endParaRPr lang="en-US"/></a:p>`),
  spaces: tb(`<a:p>${run("   ")}<a:endParaRPr lang="en-US"/></a:p>`),
  emptymid: tb(`<a:p>${run("Above")}</a:p><a:p><a:endParaRPr lang="en-US"/></a:p><a:p>${run("Below")}</a:p>`),
  long: tb(`<a:p>${run("Lorem ipsum dolor sit amet, consectetur adipiscing elit, sed do eiusmod tempor incididunt ut labore et dolore magna aliqua.")}<a:endParaRPr lang="en-US"/></a:p>`),
  sized: tb(`<a:p>${run("Big", '<a:rPr lang="en-US" sz="4400" b="1"><a:solidFill><a:srgbClr val="1F3864"/></a:solidFill><a:latin typeface="Georgia"/></a:rPr>')}${run(" small", '<a:rPr lang="en-US" sz="1200" i="1" u="sng"/>')}<a:endParaRPr lang="en-US" sz="1200"/></a:p>`),
};

// The text shapes of the public fixture decks (fixture-shapes.json, kept current by fixture-shapes.mjs).
const FIXTURE = JSON.parse(fs.readFileSync(new URL("./fixture-shapes.json", import.meta.url), "utf8"));
const FIX = new URL("../../opc-patch/test/fixtures/", import.meta.url);

async function setup(_env, _row, name) {
  const { tx, opc } = await mods();
  const f = FIXTURE.find((x) => x.name === name);
  const xml = f ? await (await opc.openPackage(new Uint8Array(fs.readFileSync(new URL(f.file, FIX))))).readText(f.part) : slide(BODIES[name]);
  const id = f ? f.id : "2";
  const idx = opc.indexXml(xml);
  const body = tx.parseBody(idx, tx.findShape(idx, id));
  const st = { name, xml, id, body, a: { p: 0, o: 0 }, b: { p: 0, o: 0 } };
  st.len0 = total(st);
  st.paras0 = body.paras.length;
  return st;
}
export const contexts = Object.fromEntries([...Object.keys(BODIES), ...FIXTURE.map((x) => x.name)].map((k) => [k, { setup }]));
/** `@synthetic` (the bodies above), `@fixtures` (the public decks' text shapes), `@withText` (every context that has a run). */
export const groups = { synthetic: Object.keys(BODIES), fixtures: FIXTURE.map((x) => x.name), withText: [...Object.keys(BODIES).filter((k) => !["empty", "spaces"].includes(k)), ...FIXTURE.map((x) => x.name)] };

const len = (s, p) => m.tx.paraLength(s.body.paras[p]);
const total = (s) => s.body.paras.reduce((n, p) => n + m.tx.paraLength(p), 0);
const seg = new Intl.Segmenter(undefined, { granularity: "grapheme" });
/** Grapheme boundaries of a paragraph's text: the editor's caret stops only there. */
function stops(s, p) {
  const t = s.body.paras[p].items.map((it) => (it.kind === "r" ? it.text : "\uFFFC".repeat(m.tx.itemLength(it)))).join("");
  return [...[...seg.segment(t)].map((x) => x.index), t.length];
}
function pos(s, txt) {
  const [p0, o0] = txt.split(":").map(Number);
  const p = Math.min(p0, s.body.paras.length - 1);
  return { p, o: Math.min(o0, len(s, p)) };
}
const ordered = (s) => (m.tx.comparePos(s.a, s.b) <= 0 ? [s.a, s.b] : [s.b, s.a]);
/** A "quoted" argument as JSON text (\v is a line break, as \n is a paragraph end). */
const unquote = (arg) => JSON.parse(arg.startsWith('"') ? arg.replace(/\\v/g, "\\u000b") : JSON.stringify(arg));
const out = (s) => m.tx.applyBody(s.xml, s.body);

export const actions = {
  caret(s, arg) {
    s.a = s.b = pos(s, arg);
  },
  select(s, arg) {
    if (arg === "all") [s.a, s.b] = m.fmt.wholeBody(s.body);
    else [s.a, s.b] = arg.split("-").map((x) => pos(s, x));
  },
  type(s, arg) {
    const [a, b] = ordered(s);
    s.a = s.b = m.tx.replaceText(s.body, a, b, unquote(arg));
  },
  enter(s) {
    const [a, b] = ordered(s);
    const at = m.tx.comparePos(a, b) ? m.tx.deleteRange(s.body, a, b) : a;
    s.a = s.b = m.tx.splitParagraph(s.body, at);
  },
  "shift-enter"(s) {
    const [a, b] = ordered(s);
    const at = m.tx.comparePos(a, b) ? m.tx.deleteRange(s.body, a, b) : a;
    s.a = s.b = m.tx.insertLineBreak(s.body, at);
  },
  backspace(s) {
    let [a, b] = ordered(s);
    if (!m.tx.comparePos(a, b)) {
      if (a.o > 0) a = { p: a.p, o: stops(s, a.p).filter((x) => x < a.o).pop() };
      else if (a.p > 0) a = { p: a.p - 1, o: len(s, a.p - 1) };
      else return;
    }
    s.a = s.b = m.tx.deleteRange(s.body, a, b);
  },
  delete(s) {
    let [a, b] = ordered(s);
    if (!m.tx.comparePos(a, b)) {
      if (b.o < len(s, b.p)) b = { p: b.p, o: stops(s, b.p).find((x) => x > b.o) };
      else if (b.p < s.body.paras.length - 1) b = { p: b.p + 1, o: 0 };
      else return;
    }
    s.a = s.b = m.tx.deleteRange(s.body, a, b);
  },
  format(s, arg) {
    const [k, v] = arg.split(/\s+/);
    const f = k === "sz" ? { kind: "sz", pt: +v } : k === "color" ? { kind: "color", rgb: v } : { kind: k, on: v === "on" };
    let [a, b] = ordered(s);
    if (!m.tx.comparePos(a, b)) [a, b] = m.fmt.wholeBody(s.body); // no selection: the whole box (P-08)
    m.fmt.formatRuns(s.body, a, b, f);
  },
  para(s, arg) {
    const [k, v] = arg.split(/\s+/);
    const f = k === "lnSpc" ? { kind: "lnSpc", pct: +v } : { kind: k, value: v };
    const [a, b] = ordered(s);
    m.fmt.formatParas(s.body, a, b, f);
  },
};

/** The text with paragraphs joined by \n and line breaks as \v. */
function shown(s) {
  return s.body.paras.map((p) => p.items.map((it) => (it.kind === "r" ? it.text : it.tag === "a:br" ? "\v" : it.text)).join("")).join("\n");
}
/** The run item holding offset o of paragraph p (the run before o, as typing would use). */
function runAt(s, p, o) {
  let n = 0;
  const items = s.body.paras[p].items;
  for (const it of items) {
    const l = m.tx.itemLength(it);
    if (it.kind === "r" && o > n && o <= n + l) return it;
    n += l;
  }
  return items.find((it) => it.kind === "r") ?? null;
}
function attrOf(src, name) {
  const mm = new RegExp(`^<[\\w:]+[^>]*\\s${name}="([^"]*)"`).exec(src || "");
  return mm ? mm[1] : null;
}
const where = (arg) => {
  const mm = /^(.*?)\s+at\s+(\d+)(?::(\d+))?$/.exec(arg);
  return mm ? { what: mm[1], p: +mm[2], o: mm[3] === undefined ? null : +mm[3] } : { what: arg, p: 0, o: null };
};

export const expects = {
  text(s, arg) {
    assert.equal(shown(s), unquote(arg));
  },
  contains(s, arg) {
    assert.ok(shown(s).includes(unquote(arg)), JSON.stringify(shown(s)));
  },
  /** Characters added (or, negative, removed) since the start, not counting paragraph ends. */
  "len+"(s, arg) {
    assert.equal(total(s) - s.len0, +arg);
  },
  "paras+"(s, arg) {
    assert.equal(s.body.paras.length - s.paras0, +arg);
  },
  "run-child"(s, arg) {
    const w = where(arg);
    const r = runAt(s, w.p, w.o ?? 1);
    assert.ok(r?.rPr.includes(`<${w.what}`), r?.rPr);
  },
  caret(s, arg) {
    const [p, o] = arg.split(":").map(Number);
    assert.deepEqual(s.b, { p, o });
  },
  paras(s, arg) {
    assert.equal(s.body.paras.length, +arg);
  },
  "run-attr"(s, arg) {
    const w = where(arg);
    const r = runAt(s, w.p, w.o ?? 1);
    assert.ok(r, "a run");
    const absent = /^(\w+) absent$/.exec(w.what);
    if (absent) return assert.equal(attrOf(r.rPr, absent[1]), null, r.rPr);
    const [k, v] = w.what.split("=");
    assert.equal(attrOf(r.rPr, k), v, r.rPr);
  },
  "para-attr"(s, arg) {
    const w = where(arg);
    const [k, v] = w.what.split("=");
    assert.equal(attrOf(s.body.paras[w.p].pPr, k), v, s.body.paras[w.p].pPr);
  },
  "para-child"(s, arg) {
    const w = where(arg);
    assert.ok(s.body.paras[w.p].pPr.includes(`<${w.what}`), s.body.paras[w.p].pPr);
  },
  "well-formed"(s) {
    m.opc.indexXml(out(s));
  },
  /** Every other shape on the slide is byte for byte the same (PR-07). */
  "others-kept"(s) {
    const o = out(s);
    const a = m.tx.findShape(m.opc.indexXml(o), s.id), a0 = m.tx.findShape(m.opc.indexXml(s.xml), s.id);
    assert.equal(o.slice(a.end), s.xml.slice(a0.end));
    assert.equal(o.slice(0, a.start), s.xml.slice(0, a0.start));
  },
  /** Bytes outside this shape's text body are the original bytes (a shape with no text body gets one). */
  "lossless-outside"(s) {
    const o = out(s);
    const ix = m.opc.indexXml(o), ix0 = m.opc.indexXml(s.xml);
    const sp = m.tx.findShape(ix, s.id), sp0 = m.tx.findShape(ix0, s.id);
    const tb = ix.elements.find((e) => e.name === "p:txBody" && e.start > sp.start && e.end < sp.end);
    const tb0 = ix0.elements.find((e) => e.name === "p:txBody" && e.start > sp0.start && e.end < sp0.end);
    assert.equal(o.slice(0, tb.start), s.xml.slice(0, tb0.start));
    assert.equal(o.slice(tb.end), s.xml.slice(tb0.end));
  },
  "run-color"(s, arg) {
    const w = where(arg);
    const r = runAt(s, w.p, w.o ?? 1);
    assert.match(r?.rPr ?? "", new RegExp(`<a:solidFill><a:srgbClr val="${w.what}"/>`), r?.rPr);
  },
};
