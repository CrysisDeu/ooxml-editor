// Handlers for the Word case tables of docs/stories/docx.md (marker handlers=apps/demo/e2e/stories-docx/keys.handlers.mjs).
// They run the real demo in Chromium (OOXML_CHROMIUM): a case opens the small fixture of its
// context (fixture.mjs), puts the caret or selection there, presses the keys or runs the ribbon
// command, and compares the editor with a model of what Word does, worked out from the same start.
//
// Contexts: `<where>-<script>-<sel>` and `<where>-empty`, plus `link-*` and `comment-*`.
//   where   body | heading | bold | cell | list | header | footer
//   script  latin | cjk | rtl      (Latin, Chinese, Arabic text; Arabic paragraphs are w:bidi)
//   sel     start | mid | end      caret at the paragraph start, inside its second word, at its end
//           word                   the second word selected (without its space)
//           para                   the whole paragraph's text selected
//           cross                  from inside paragraph one to inside paragraph two of the same where
//   empty   caret in that where's empty paragraph
// Words:
//   actions  key K (a Playwright key, e.g. Control+Shift+ArrowLeft; the model knows what Word does with it)
//            | type "text" | ime "text" (an IME composition committed) | cmd NAME ARGS (the ribbon command's editor call)
//            | undo-all | redo-all | mark | caret-end (caret to the story's end, for a paste target)
//   expects  text (every paragraph of the story as the model says) | caret (caret and selection as the model says)
//            | selected "text" | selected-model | original (every story part back to its first XML)
//            | marked (as at `mark`) | prop P on|off|toggled (run property P: b i u bCs iCs, on the model's target
//            text: the selection, or the word at the caret) | others-kept | typed-prop P on|off (on the text just typed)
//            | caret-drawn (the caret is drawn at the text's edge) | refused (the command said why it did nothing)
//            | notice-empty | paras+ N | lossless (Save, then the round-trip check L1-L13: no FAIL)
//            | oracle (L14: the save is what the recorded input gives) | page-of-next (after a page break)
//            | align left|center|right (where the drawn text sits in its column) | moved N (leading edge moved N px in)
//            | story PART | jc VALUE | style ID | list (each paragraph a list item or not, as the model says)
//            | level N | rpr TAG=VALUE (on the target text) | spacing KEY=VALUE | find-count N
// Where Word's behaviour depends on what the model cannot know (Word's Chinese word breaker; the x an
// Up / Down keeps), the check is the part that is known, and the tables say so.
import assert from "node:assert/strict";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { MISC, SCRIPTS, WHERES, placesOf } from "./fixture.mjs";

const here = path.dirname(fileURLToPath(import.meta.url));
const repo = path.resolve(here, "../../../..");
const SELS = ["start", "mid", "end", "word", "para", "cross"];

// ---------- contexts ----------

function parseContext(name) {
  const m = /^(\w+)-(latin|cjk|rtl)-(\w+)$/.exec(name);
  if (m) return { where: m[1], script: m[2], sel: m[3] };
  const e = /^(\w+)-empty$/.exec(name);
  if (e) return { where: e[1], script: null, sel: "empty" };
  const x = /^(link|comment)-(\w+)$/.exec(name);
  return { where: "misc", misc: x[1], script: "latin", sel: x[2] };
}

/** The second word of a text: [start, end) (Latin, Arabic: space separated; Chinese: characters 2-4). */
function secondWord(text, script) {
  if (script === "cjk") return [2, 4];
  const a = text.indexOf(" ") + 1;
  return [a, text.indexOf(" ", a)];
}

export const contexts = {};
for (const w of WHERES) {
  for (const s of SCRIPTS) for (const sel of SELS) contexts[`${w}-${s}-${sel}`] = { setup, teardown };
  contexts[`${w}-empty`] = { setup, teardown };
}
for (const x of ["link", "comment"]) for (const sel of ["start", "mid", "end", "word"]) contexts[`${x}-${sel}`] = { setup, teardown };

// ---------- the browser ----------

// caret.handlers.mjs and selection.handlers.mjs re-export open / close: one runner process shares one
// browser and one page between the three tables' handlers (each setup reopens the file when needed).
let shared = null;
let users = 0;
export async function open() {
  users++;
  shared ??= start();
  return shared;
}

export async function close() {
  if (--users > 0 || !shared) return;
  const env = await shared;
  shared = null;
  await env.browser.close();
  env.server.close();
}

async function start() {
  const { chromium } = await import("playwright-core");
  const { startServer } = await import("../../server.mjs");
  const { buildFixture } = await import("./fixture.mjs");
  const { checkRoundtrip, parseEdit } = await import("../../../../packages/roundtrip-harness/dist/src/check.js");
  const out = process.env.OOXML_E2E_OUT ?? fs.mkdtempSync(path.join(os.tmpdir(), "ooxml-docx-cases-"));
  if (path.resolve(out).startsWith(repo + path.sep)) throw new Error("OOXML_E2E_OUT must be outside the repository");
  fs.mkdirSync(out, { recursive: true });
  const files = {};
  for (const w of [...WHERES, "misc"]) {
    files[w] = path.join(out, `story-${w}.docx`);
    fs.writeFileSync(files[w], await buildFixture(w));
  }
  const server = await startServer(0);
  const browser = await chromium.launch({ executablePath: process.env.OOXML_CHROMIUM });
  const context = await browser.newContext({ viewport: { width: 1100, height: 1000 }, permissions: ["clipboard-read", "clipboard-write"] });
  const page = await context.newPage();
  page.on("dialog", (d) => d.accept());
  return { server, browser, context, page, files, base: `http://127.0.0.1:${server.address().port}/`, cur: null, checkRoundtrip, parseEdit, out };
}


const ed = (page, fn, arg) => page.evaluate(([src, a]) => new Function("e", "a", `return (${src})(e, a)`)(window.__docx.editor, a), [fn.toString(), arg]);
/** Wait for queued keys (not for the reopen after a typing pause): what a person sees right away. */
const settle = (page) => page.evaluate(async () => { const e = window.__docx.editor; for (let k = 0; k < 3; k++) await e.queue; });
const idle = (page) => ed(page, (e) => e.idle());

/** Is the loaded file still as opened, in the default modes? Then a case can start on it without reopening. */
async function clean(env) {
  // A page left without an editor (a load that timed out) is not clean: the next case reopens it.
  return ed(env.page, (e) => { const s = e.state; return !s.canUndo && !s.canRedo && !s.editedParts.length && !s.track.on && s.track.showChanges && !s.find && !s.composing; }).catch(() => false);
}

async function load(env, where) {
  // On a busy host the first layout can take a minute, or the renderer crashes: one more try, on a new page.
  for (let k = 0; ; k++) {
    const { page } = env;
    try {
      await page.goto(env.base);
      await page.setInputFiles("#pick", env.files[where]);
      await page.waitForFunction(() => window.__docx?.editor, null, { timeout: 60_000 });
      break;
    } catch (e) {
      if (k) throw e;
      await page.close().catch(() => {});
      env.page = await env.context.newPage();
      env.page.on("dialog", (d) => d.accept());
    }
  }
  await idle(env.page);
  env.cur = where;
  env.orig = await partsNow(env.page);
}

/** Text of every story part the editor holds (body, and the header/footer once opened). */
const partsNow = (page) => ed(page, async (e) => { await e.idle(); return Object.fromEntries([...e.stories].map(([k, v]) => [k, v.dt.text])); });

/** Click into the header or footer band of page 1 (as a person does) so it becomes the edited story. */
async function enterStory(page, kind) {
  const r = await page.evaluate(async (kind) => {
    const d = window.__docx.doc;
    const runs = await d.collectPageRuns(0, { width: Math.round((d.pageSize(0).widthPt * 96) / 72) });
    // The line nearest the page edge: a tall footer reaches up into the body's band.
    const all = runs.filter((q) => q.source?.story === kind && q.text.trim().length > 2).sort((a, b) => a.y - b.y);
    const x = kind === "footer" ? all.at(-1) : all[0];
    return x ? { x: x.x + 2, y: x.y + x.h / 2 } : null;
  }, kind);
  assert.ok(r, `no ${kind} text drawn on page 1`);
  const el = page.locator('.page[data-page="0"]');
  await el.evaluate((n, y) => n.ownerDocument.defaultView.scrollTo(0, n.offsetTop + y - 300), r.y);
  const box = await el.boundingBox();
  await page.mouse.dblclick(box.x + r.x, box.y + r.y);
  await idle(page);
  const part = `word/${kind}1.xml`;
  assert.equal(await ed(page, (e) => e.state.story), part, `the click entered the ${kind}`);
}

const storyTexts = (page) => ed(page, (e) => [...Array(e.paraCount).keys()].map((i) => e.paraText(i)));

async function setup(env, row, name) {
  const c = parseContext(name);
  const fx = c.where === "misc" ? "misc" : c.where;
  if (env.cur !== fx || !(await clean(env))) await load(env, fx);
  const wantStory = c.where === "header" || c.where === "footer" ? `word/${c.where}1.xml` : "word/document.xml";
  if ((await ed(env.page, (e) => e.state.story)) !== wantStory) {
    if (wantStory === "word/document.xml") await load(env, fx);
    else await enterStory(env.page, c.where);
  }
  const { page } = env;
  if (!env.orig[wantStory]) env.orig = { ...env.orig, ...(await partsNow(page)) };
  const texts = await storyTexts(page);
  const paras = texts.map((t) => ({ t, list: false, box: "story" }));
  // Which paragraphs are list items and which sit in which table cell (fixture.mjs lays them out).
  const first = wantStory === "word/document.xml" ? 1 : 0;
  if (c.where === "list") for (let k = 0; k < 7; k++) paras[first + k].list = true;
  if (c.where === "cell") {
    for (let k = 1; k <= 7; k++) paras[k].box = "c1";
    paras[8].box = "c2";
    paras[9].box = "c3";
    paras[10].box = "c4";
  }
  let i, anchor = null, caret;
  if (c.where === "misc") {
    i = texts.indexOf(MISC[c.misc]);
    const t = texts[i];
    const [a, b] = c.misc === "link" ? [4, 20] : [2, 18]; // "the linked words", "commented phrase"
    const mid = c.misc === "link" ? a + 5 : a + 4; // inside "linked", inside "commented"
    if (c.sel === "start") caret = { i, o: 0 };
    else if (c.sel === "mid") caret = { i, o: mid };
    else if (c.sel === "end") caret = { i, o: t.length };
    else (anchor = { i, o: a }), (caret = { i, o: b });
  } else if (c.sel === "empty") {
    i = first + 6;
    assert.equal(texts[i], "", "the empty paragraph");
    caret = { i, o: 0 };
  } else {
    const places = placesOf(c.where);
    const k = places.findIndex((p) => p.script === c.script && p.n === 0);
    i = first + k;
    const t = texts[i];
    assert.equal(t, places[k].text, `fixture paragraph ${i}`);
    const [a, b] = secondWord(t, c.script);
    const mid = a + 1;
    if (c.sel === "start") caret = { i, o: 0 };
    else if (c.sel === "mid") caret = { i, o: mid };
    else if (c.sel === "end") caret = { i, o: t.length };
    else if (c.sel === "word") (anchor = { i, o: a }), (caret = { i, o: b });
    else if (c.sel === "para") (anchor = { i, o: 0 }), (caret = { i, o: t.length });
    else (anchor = { i, o: mid }), (caret = { i: i + 1, o: secondWord(texts[i + 1], c.script)[0] + 1 });
  }
  await ed(page, (e, a) => e.setCaret(a.caret, a.anchor ?? undefined), { caret, anchor });
  await settle(page);
  const st = { env, page, ctx: c, name, story: wantStory, orig: env.orig, m: { paras, caret, anchor }, start: { paras: structuredClone(paras), caret, anchor } };
  st.target = targetOf(st.m, c);
  st.fmt0 = await formats(page);
  return st;
}

async function teardown() {}

// ---------- Word's model ----------

const cmp = (a, b) => a.i - b.i || a.o - b.o;
const ordered = (m) => (m.anchor && cmp(m.anchor, m.caret) > 0 ? [m.caret, m.anchor] : [m.anchor ?? m.caret, m.caret]);
const hasSel = (m) => m.anchor && cmp(m.anchor, m.caret) !== 0;
const graphemes = new Intl.Segmenter(undefined, { granularity: "grapheme" });
function nextG(t, o, dir) {
  const b = [...graphemes.segment(t)].map((s) => s.index).concat(t.length);
  return dir > 0 ? (b.find((x) => x > o) ?? t.length) : ([...b].reverse().find((x) => x < o) ?? 0);
}
/**
 * Word's word units: a word with the spaces after it, punctuation on its own (learn.microsoft.com:
 * "The item in the Words collection includes both the word and the spaces after the word").
 * Returns the start offsets of the units of a Latin or Arabic text, and its length.
 */
function unitStarts(t) {
  const out = [];
  const re = /[\p{L}\p{N}_'’]+\s*|[^\s\p{L}\p{N}]\s*|\s+/gu;
  for (const m of t.matchAll(re)) out.push(m.index);
  return out;
}

function deleteSel(m) {
  const [a, b] = ordered(m);
  const A = m.paras[a.i], B = m.paras[b.i];
  A.t = A.t.slice(0, a.o) + B.t.slice(b.o);
  m.paras.splice(a.i + 1, b.i - a.i);
  m.caret = { ...a };
  m.anchor = null;
}
function insertText(m, s) {
  if (hasSel(m)) deleteSel(m);
  m.anchor = null;
  const lines = s.split("\n");
  const { i, o } = m.caret;
  const P = m.paras[i];
  const rest = P.t.slice(o);
  P.t = P.t.slice(0, o) + lines[0];
  let k = i;
  for (let n = 1; n < lines.length; n++) m.paras.splice(++k, 0, { ...P, t: lines[n] });
  m.paras[k].t += rest;
  m.caret = { i: k, o: m.paras[k].t.length - rest.length };
}
function split(m) {
  if (hasSel(m)) deleteSel(m);
  m.anchor = null;
  const { i, o } = m.caret;
  const P = m.paras[i];
  if (P.list && P.t === "") {
    // Enter on an empty list item ends the list (Word: the paragraph stays, without its bullet).
    P.list = false;
    return;
  }
  m.paras.splice(i + 1, 0, { ...P, t: P.t.slice(o) });
  P.t = P.t.slice(0, o);
  m.caret = { i: i + 1, o: 0 };
}
const sameBox = (m, i, j) => j >= 0 && j < m.paras.length && m.paras[i].box === m.paras[j].box;
function backspace(m) {
  if (hasSel(m)) return deleteSel(m);
  m.anchor = null;
  const { i, o } = m.caret;
  const P = m.paras[i];
  if (o > 0) {
    const a = nextG(P.t, o, -1);
    P.t = P.t.slice(0, a) + P.t.slice(o);
    m.caret = { i, o: a };
  } else if (P.list) P.list = false; // Backspace at the start of a list item takes its bullet off first.
  else if (sameBox(m, i, i - 1)) {
    const Q = m.paras[i - 1];
    m.caret = { i: i - 1, o: Q.t.length };
    Q.t += P.t;
    m.paras.splice(i, 1);
  }
}
function del(m) {
  if (hasSel(m)) return deleteSel(m);
  m.anchor = null;
  const { i, o } = m.caret;
  const P = m.paras[i];
  if (o < P.t.length) P.t = P.t.slice(0, o) + P.t.slice(nextG(P.t, o, 1));
  else if (sameBox(m, i, i + 1)) {
    P.t += m.paras[i + 1].t;
    m.paras.splice(i + 1, 1);
  }
}
/** Ctrl+Left / Ctrl+Right: to the start of this or the previous unit, or of the next unit. */
function wordMove({ paras, caret }, dir, script) {
  const { i, o } = caret;
  const t = paras[i].t;
  // The paragraph mark is a word of its own ("paragraph marks ... are included in the Words collection").
  if (dir < 0 && o === 0) return i > 0 ? { i: i - 1, o: paras[i - 1].t.length } : caret;
  if (dir > 0 && o >= t.length) return i + 1 < paras.length ? { i: i + 1, o: 0 } : caret;
  if (script === "cjk") return null; // Word's Chinese word breaker is its own: the expect checks only the direction.
  return { i, o: dir < 0 ? wordStartBefore(t, o) : (unitStarts(t).find((x) => x > o) ?? t.length) };
}
const wordStartBefore = (t, o) => [...unitStarts(t)].reverse().find((x) => x < o) ?? 0;
/** The text a character command acts on: the selection, else (caret inside a word) that word without its spaces. */
function targetOf(m, c) {
  if (hasSel(m)) return ordered(m);
  const { i, o } = m.caret;
  const t = m.paras[i].t;
  if (c?.script === "cjk" || !t) return null;
  const s = wordStartBefore(t, o + 1);
  const u = unitStarts(t).find((x) => x > s) ?? t.length;
  const end = s + t.slice(s, u).trimEnd().length;
  return o > s && o < end ? [{ i, o: s }, { i, o: end }] : null;
}

/** Up / Down: the line above or below (one line per fixture paragraph); the offset follows x, not checked. */
function vertical(st, dir) {
  const m = st.m;
  const { i } = m.caret;
  let j = i + dir;
  if (st.ctx.where === "cell") {
    // The left cell's last line goes down to the row below, past the right cell.
    if (dir > 0 && i === 7) j = 9;
    if (dir < 0 && i === 9) j = 7;
    if (i === 8) j = dir > 0 ? 10 : 0;
    // The lower row's cells go down to the paragraph after the table.
    if ((i === 9 || i === 10) && dir > 0) j = 11;
  }
  if (j < 0 || j >= m.paras.length) return { i, o: null };
  return { i: j, o: null };
}

/** What Word does with each key, on the model. `null` caret offset: any offset on that paragraph. */
const KEYS = {
  ArrowLeft: (st) => collapseOr(st, -1),
  ArrowRight: (st) => collapseOr(st, 1),
  "Shift+ArrowLeft": (st) => move(st, step(st, -1), true),
  "Shift+ArrowRight": (st) => move(st, step(st, 1), true),
  Home: (st) => move(st, { i: st.m.caret.i, o: 0 }),
  End: (st) => move(st, { i: st.m.caret.i, o: st.m.paras[st.m.caret.i].t.length }),
  "Shift+Home": (st) => move(st, { i: st.m.caret.i, o: 0 }, true),
  "Shift+End": (st) => move(st, { i: st.m.caret.i, o: st.m.paras[st.m.caret.i].t.length }, true),
  "Control+Home": (st) => move(st, { i: 0, o: 0 }),
  "Control+End": (st) => move(st, endOf(st.m)),
  "Control+Shift+Home": (st) => move(st, { i: 0, o: 0 }, true),
  "Control+Shift+End": (st) => move(st, endOf(st.m), true),
  "Control+ArrowLeft": (st) => move(st, wordMove(st.m, -1, st.ctx.script) ?? { dir: -1 }),
  "Control+ArrowRight": (st) => move(st, wordMove(st.m, 1, st.ctx.script) ?? { dir: 1 }),
  "Control+Shift+ArrowLeft": (st) => move(st, wordMove(st.m, -1, st.ctx.script) ?? { dir: -1 }, true),
  "Control+Shift+ArrowRight": (st) => move(st, wordMove(st.m, 1, st.ctx.script) ?? { dir: 1 }, true),
  ArrowUp: (st) => move(st, vertical(st, -1)),
  ArrowDown: (st) => move(st, vertical(st, 1)),
  "Shift+ArrowUp": (st) => move(st, vertical(st, -1), true),
  "Shift+ArrowDown": (st) => move(st, vertical(st, 1), true),
  // Ctrl+Up: to the start of this paragraph, or of the one before when already there; Ctrl+Down: to the start of the next.
  "Control+ArrowUp": (st) => move(st, paraMove(st.m, -1)),
  "Control+ArrowDown": (st) => move(st, paraMove(st.m, 1)),
  "Control+Shift+ArrowUp": (st) => move(st, paraMove(st.m, -1), true),
  "Control+Shift+ArrowDown": (st) => move(st, paraMove(st.m, 1), true),
  "Control+a": (st) => ((st.m.anchor = { i: 0, o: 0 }), (st.m.caret = endOf(st.m))),
  Backspace: (st) => edit(st, backspace),
  Delete: (st) => edit(st, del),
  "Control+Backspace": (st) => edit(st, (m) => (hasSel(m) ? deleteSel(m) : ((m.anchor = { i: m.caret.i, o: wordStartBefore(m.paras[m.caret.i].t, m.caret.o) }), deleteSel(m)))),
  "Control+Delete": (st) => edit(st, (m) => (hasSel(m) ? deleteSel(m) : ((m.anchor = { i: m.caret.i, o: unitStarts(m.paras[m.caret.i].t).find((x) => x > m.caret.o) ?? m.paras[m.caret.i].t.length }), deleteSel(m)))),
  Enter: (st) => edit(st, split),
  "Shift+Enter": (st) => edit(st, (m) => insertText(m, "\u000b")),
  Tab: (st) => tab(st, 1),
  "Shift+Tab": (st) => tab(st, -1),
  "Control+x": (st) => ((st.m.clip = selText(st.m)), edit(st, deleteSel)),
  "Control+c": (st) => (st.m.clip = selText(st.m)),
  "Control+v": (st) => edit(st, (m) => insertText(m, m.clip ?? "")),
  // Formatting keys keep the text and the selection; `prop` / `align` / `moved` check what they did.
  "Control+b": () => {},
  "Control+i": () => {},
  "Control+u": () => {},
  "Control+e": () => {},
  "Control+l": () => {},
  "Control+r": () => {},
  "Control+j": () => {},
  "Control+m": () => {},
  "Control+Shift+M": () => {},
  "Control+Shift+L": (st) => listToggle(st),
  "Control+Shift+E": () => {},
  "Control+Enter": (st) => edit(st, split),
  // Ctrl+Tab types a tab character (in a table cell, where Tab moves to the next cell).
  "Control+Tab": (st) => edit(st, (m) => insertText(m, "\t")),
  // Ctrl+Shift+8 shows or hides formatting marks: the view only.
  "Control+Shift+8": () => {},
  Escape: () => {},
};
const endOf = (m) => ({ i: m.paras.length - 1, o: m.paras[m.paras.length - 1].t.length });
function paraMove(m, dir) {
  const { i, o } = m.caret;
  if (dir < 0) return o > 0 ? { i, o: 0 } : { i: Math.max(0, i - 1), o: 0 };
  return i + 1 < m.paras.length ? { i: i + 1, o: 0 } : { i, o: m.paras[i].t.length };
}
function step(st, dir) {
  const { i, o } = st.m.caret;
  const t = st.m.paras[i].t;
  if (dir < 0 && o === 0) return i > 0 ? { i: i - 1, o: st.m.paras[i - 1].t.length } : { i, o };
  if (dir > 0 && o >= t.length) return i + 1 < st.m.paras.length ? { i: i + 1, o: 0 } : { i, o };
  return { i, o: nextG(t, o, dir) };
}
/** Left / Right with a selection: the caret goes to the selection's start / end. */
function collapseOr(st, dir) {
  if (!hasSel(st.m)) return move(st, step(st, dir));
  const [a, b] = ordered(st.m);
  return move(st, dir < 0 ? a : b);
}
function move(st, to, extend = false) {
  const m = st.m;
  if (extend) m.anchor ??= { ...m.caret };
  else m.anchor = null;
  if (to.dir) {
    // Only the direction is known: the caret moves at least one character that way, within the paragraph.
    st.loose = { from: { ...m.caret }, dir: to.dir };
    return true;
  }
  m.caret = to;
  return true;
}
function edit(st, f) {
  st.edited = true;
  f(st.m);
  if (st.m.caret.o == null) throw new Error("model: an edit with an unknown caret");
}
const selText = (m) => {
  if (!hasSel(m)) return "";
  const [a, b] = ordered(m);
  if (a.i === b.i) return m.paras[a.i].t.slice(a.o, b.o);
  return [m.paras[a.i].t.slice(a.o), ...m.paras.slice(a.i + 1, b.i).map((p) => p.t), m.paras[b.i].t.slice(0, b.o)].join("\n");
};
/** Tab: next cell (its text selected) in a table; level down at the start of a list item; else a tab character. */
function tab(st, dir) {
  const m = st.m;
  const { i, o } = m.caret;
  const P = m.paras[i];
  if (P.box !== "story") {
    const boxes = [...new Set(m.paras.filter((p) => p.box !== "story").map((p) => p.box))];
    const k = boxes.indexOf(P.box) + dir;
    if (k < 0) return; // Shift+Tab in the first cell stays.
    const idx = m.paras.map((p, n) => (p.box === boxes[k] ? n : -1)).filter((n) => n >= 0);
    m.anchor = { i: idx[0], o: 0 };
    m.caret = { i: idx.at(-1), o: m.paras[idx.at(-1)].t.length };
    return;
  }
  if (P.list && (o === 0 || hasSel(m))) return void (st.levelBy = dir);
  if (dir < 0) return;
  edit(st, (mm) => insertText(mm, "\t"));
}
function listToggle(st) {
  const [a, b] = ordered(st.m);
  const all = st.m.paras.slice(a.i, b.i + 1).every((p) => p.list);
  for (let k = a.i; k <= b.i; k++) st.m.paras[k].list = !all;
}

// ---------- formatting, read from the story XML ----------

/** Per paragraph of the story: each character's run properties that matter here, and the paragraph's. */
function formats(page) {
  return ed(page, async (e) => {
    const xml = e.stories.get(e.state.story).dt.text;
    const doc = new DOMParser().parseFromString(xml, "application/xml");
    const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    const on = (el) => !!el && !/^(0|false|off|none)$/.test(el.getAttributeNS(W, "val") ?? "");
    const kid = (el, n) => el && [...el.children].find((k) => k.localName === n);
    const out = [];
    for (const p of doc.getElementsByTagNameNS(W, "p")) {
      const ppr = kid(p, "pPr");
      const style = kid(ppr, "pStyle")?.getAttributeNS(W, "val") ?? "";
      const chars = [];
      for (const r of p.getElementsByTagNameNS(W, "r")) {
        if (r.parentElement?.localName === "del" || r.closest("del")) continue;
        const rpr = kid(r, "rPr");
        const rs = kid(rpr, "rStyle")?.getAttributeNS(W, "val") ?? "";
        const get = (n, styled) => (kid(rpr, n) ? on(kid(rpr, n)) : styled);
        const f = {
          b: get("b", style === "Heading1" || style === "Heading2"),
          bCs: get("bCs", style === "Heading1" || style === "Heading2"),
          i: get("i", false),
          iCs: get("iCs", false),
          u: kid(rpr, "u") ? kid(rpr, "u").getAttributeNS(W, "val") !== "none" : rs === "Hyperlink",
          sz: kid(rpr, "sz")?.getAttributeNS(W, "val") ?? "",
          szCs: kid(rpr, "szCs")?.getAttributeNS(W, "val") ?? "",
          color: kid(rpr, "color")?.getAttributeNS(W, "val") ?? "",
          highlight: kid(rpr, "highlight")?.getAttributeNS(W, "val") ?? "",
          rFonts: kid(rpr, "rFonts")?.getAttributeNS(W, "ascii") ?? "",
        };
        for (const k of r.children) {
          if (k.localName === "t") for (const _ of k.textContent) chars.push(f);
          else if (["tab", "br", "cr", "noBreakHyphen", "softHyphen", "sym", "drawing"].includes(k.localName)) chars.push(f);
        }
      }
      const markRpr = kid(ppr, "rPr");
      out.push({
        chars,
        style,
        jc: kid(ppr, "jc")?.getAttributeNS(W, "val") ?? "",
        list: !!kid(ppr, "numPr") && kid(kid(ppr, "numPr"), "numId")?.getAttributeNS(W, "val") !== "0",
        ind: kid(ppr, "ind") ? Object.fromEntries([...kid(ppr, "ind").attributes].map((a) => [a.localName, a.value])) : {},
        spacing: kid(ppr, "spacing") ? Object.fromEntries([...kid(ppr, "spacing").attributes].map((a) => [a.localName, a.value])) : {},
        markB: markRpr ? on(kid(markRpr, "b")) : false,
      });
    }
    return out;
  });
}

// ---------- actions ----------

const unquote = (arg) => (arg.startsWith('"') ? JSON.parse(arg) : arg);

/** Ribbon commands: the editor call the button makes, and what Word does to the model's text (nothing, mostly). */
const CMDS = {
  bold: (e) => e.format("w:b"),
  italic: (e) => e.format("w:i"),
  underline: (e) => e.format("w:u"),
  font: (e, a) => e.setCharacter("rFonts", a),
  size: (e, a) => e.setCharacter("sz", Number(a) * 2),
  color: (e, a) => e.setCharacter("color", a),
  highlight: (e, a) => e.setCharacter("highlight", a),
  style: (e, a) => e.setParagraph("pStyle", a === "Normal" ? "" : a),
  align: (e, a) => e.setParagraph("jc", a),
  "line-spacing": (e, a) => e.setParagraph("spacing", { line: Math.round(Number(a) * 240), lineRule: "auto" }),
  "space-before": (e, a) => e.setParagraph("spacing", { before: Number(a) * 20 }),
  "space-after": (e, a) => e.setParagraph("spacing", { after: Number(a) * 20 }),
  indent: (e) => e.indentBy(720),
  outdent: (e) => e.indentBy(-720),
  list: (e) => e.toggleList(),
  find: (e, a) => e.find(a, {}),
  "find-case": (e, a) => e.find(a, { matchCase: true }),
  "track-on": (e) => e.setTrackChanges(true, "Story Author"),
  "show-off": (e) => e.setShowChanges(false),
  comment: (e, a) => e.addComment(a),
  link: (e, a) => e.setLink(a),
  "remove-link": (e) => e.removeLink(),
  footnote: (e, a) => e.insertFootnote(a),
  "page-break": (e) => e.insertPageBreak(),
  table: (e, a) => e.insertTable(...a.split("x").map(Number)),
  // A 1x1 PNG, as Insert > Pictures gives the editor.
  image: (e, a) => e.insertImage(Uint8Array.from(atob("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGP4z8DwHwAFAAH/iZk9HQAAAABJRU5ErkJggg=="), (c) => c.charCodeAt(0)), a),
  "replace-all": async (e, a) => {
    const [f, r] = a.split("=>");
    await e.find(f, {});
    await e.replaceAll(r);
    await e.clearFind();
  },
  "accept-all": (e) => e.resolveRevision(null, true),
  "reject-all": (e) => e.resolveRevision(null, false),
};

export const actions = {
  async key(st, arg) {
    const f = KEYS[arg];
    if (!f) throw new Error(`no Word model for key ${arg}`);
    await st.page.keyboard.press(arg);
    await settle(st.page);
    f(st);
    await sync(st);
  },
  async type(st, arg) {
    const s = unquote(arg);
    await st.page.keyboard.type(s);
    await settle(st.page);
    st.typed = s;
    edit(st, (m) => insertText(m, s));
  },
  async ime(st, arg) {
    const s = unquote(arg);
    const cdp = await st.page.context().newCDPSession(st.page);
    await cdp.send("Input.imeSetComposition", { text: "pinyin", selectionStart: 6, selectionEnd: 6 });
    await cdp.send("Input.imeSetComposition", { text: s, selectionStart: s.length, selectionEnd: s.length });
    await cdp.send("Input.insertText", { text: s });
    await cdp.detach();
    await settle(st.page);
    st.typed = s;
    edit(st, (m) => insertText(m, s));
  },
  async cmd(st, arg) {
    const [name, ...rest] = arg.split(" ");
    const a = unquote(rest.join(" "));
    if (!CMDS[name]) throw new Error(`no command ${name}`);
    st.notice = await st.page.evaluate(async ([src, a]) => {
      const e = window.__docx.editor;
      try {
        await new Function("e", "a", `return (${src})(e, a)`)(e, a);
        return "";
      } catch (x) {
        return String(x?.message ?? x);
      }
    }, [CMDS[name].toString(), a]);
    await settle(st.page);
    if (name === "list") listToggle(st);
    if (name === "replace-all") for (const p of st.m.paras) p.t = p.t.split(a.split("=>")[0]).join(a.split("=>")[1]);
    if (name === "table") st.edited = true;
    if (name === "page-break") edit(st, split);
  },
  async "undo-all"(st) {
    for (let k = 0; k < 30 && (await ed(st.page, (e) => e.state.canUndo)); k++) {
      await st.page.keyboard.press("Control+z");
      await settle(st.page);
    }
  },
  async "redo-all"(st) {
    for (let k = 0; k < 30 && (await ed(st.page, (e) => e.state.canRedo)); k++) {
      await st.page.keyboard.press("Control+y");
      await settle(st.page);
    }
  },
  async mark(st) {
    st.marked = await partsNow(st.page);
  },
  async "caret-end"(st) {
    await st.page.keyboard.press("Control+End");
    await settle(st.page);
    KEYS["Control+End"](st);
  },
};

/**
 * Where Word's model knows only the paragraph (Up / Down: the offset follows x) or only the direction
 * (Ctrl+Left / Right in Chinese: Word's own word breaker), check that much now and take the editor's
 * offset, so later steps (typing there) have a place to work from.
 */
async function sync(st) {
  const m = st.m;
  if (!st.loose && m.caret.o != null) return;
  const h = await here2(st);
  if (st.loose) {
    const { from, dir } = st.loose;
    assert.equal(h.caret.i, from.i, `the caret stays in paragraph ${from.i}: ${show(h.caret)}`);
    assert.ok(dir > 0 ? h.caret.o > from.o : h.caret.o < from.o, `the caret moved ${dir > 0 ? "forward" : "back"} from ${show(from)}: ${show(h.caret)}`);
    st.loose = null;
  } else assert.equal(h.caret.i, m.caret.i, `caret paragraph: got ${show(h.caret)}, Word ${show(m.caret)}`);
  m.caret = { ...h.caret };
}

// ---------- expects ----------

const show = (s) => JSON.stringify(s);
const here2 = (st) => ed(st.page, (e) => ({ caret: e.caret, anchor: e.anchor, story: e.state.story, notice: e.state.notice }));
/** Paragraph texts with a line break shown as \v whatever the editor uses for it. */
const norm = (t) => t.replace(/[\n\u2028]/g, "\u000b");

export const expects = {
  async text(st) {
    const got = (await storyTexts(st.page)).map(norm);
    assert.deepEqual(got, st.m.paras.map((p) => p.t), "the story's paragraphs");
  },
  async caret(st) {
    const h = await here2(st);
    const m = st.m;
    if (st.loose) {
      const { from, dir } = st.loose;
      assert.equal(h.caret.i, from.i, `the caret stays in paragraph ${from.i}: ${show(h.caret)}`);
      assert.ok(dir > 0 ? h.caret.o > from.o : h.caret.o < from.o, `the caret moved ${dir > 0 ? "forward" : "back"} from ${show(from)}: ${show(h.caret)}`);
      return;
    }
    assert.equal(h.caret.i, m.caret.i, `caret paragraph: got ${show(h.caret)}, Word ${show(m.caret)}`);
    if (m.caret.o != null) assert.equal(h.caret.o, m.caret.o, `caret offset: got ${show(h.caret)}, Word ${show(m.caret)}`);
    const sel = (p) => (p && cmp(p, h.caret) !== 0 ? p : null);
    const ga = h.anchor && cmp(h.anchor, h.caret) !== 0 ? h.anchor : null;
    const wa = m.anchor && (m.caret.o == null || cmp(m.anchor, m.caret) !== 0) ? m.anchor : null;
    assert.deepEqual(sel(ga), sel(wa), `selection anchor: got ${show(h.anchor)}, Word ${show(m.anchor)}`);
  },
  async selected(st, arg) {
    const want = unquote(arg);
    assert.equal(norm(await ed(st.page, (e) => e.state.selection)), want);
  },
  async "selected-model"(st) {
    assert.equal(await ed(st.page, (e) => e.state.selection), selText(st.m));
  },
  async original(st) {
    const now = await partsNow(st.page);
    for (const [k, v] of Object.entries(now)) assert.equal(v, st.orig[k] ?? v, `${k} is back to its first XML`);
  },
  async marked(st) {
    const now = await partsNow(st.page);
    assert.deepEqual(now, st.marked, "every part as it was after the edit");
  },
  async "paras+"(st, arg) {
    assert.equal(await ed(st.page, (e) => e.paraCount), st.start.paras.length + Number(arg), "paragraph count");
  },
  async prop(st, arg) {
    const [p, v] = arg.split(" ");
    const f = await formats(st.page);
    const tg = st.target;
    assert.ok(tg, "the context has text the command acts on");
    const [a, b] = tg;
    // The text keeps its offsets (formatting keys do not move text), so the start's target still names it.
    let want = v === "on";
    if (v === "toggled") {
      let all = true;
      for (let i = a.i; i <= b.i; i++) for (let o = i === a.i ? a.o : 0; o < (i === b.i ? b.o : st.fmt0[i].chars.length); o++) all &&= st.fmt0[i].chars[o][p.replace(/Cs$/, "")];
      want = !all;
    }
    for (let i = a.i; i <= b.i; i++) {
      const lo = i === a.i ? a.o : 0, hi = i === b.i ? b.o : f[i].chars.length;
      for (let o = lo; o < hi; o++) assert.equal(f[i].chars[o]?.[p], want, `${p} at ${i}:${o} (${show(st.m.paras[i].t[o])})`);
    }
  },
  async "others-kept"(st) {
    const f = await formats(st.page);
    const tg = st.target ?? [st.m.caret, st.m.caret];
    const [a, b] = tg;
    for (let i = 0; i < f.length; i++)
      for (let o = 0; o < f[i].chars.length; o++) {
        const inside = cmp({ i, o }, a) >= 0 && cmp({ i, o }, b) < 0;
        if (!inside) assert.deepEqual(f[i].chars[o], st.fmt0[i].chars[o], `text outside the target keeps its look at ${i}:${o}`);
      }
  },
  async "typed-prop"(st, arg) {
    // The text just typed (it ends at the caret) has run property P on / off.
    const [p, v] = arg.split(" ");
    const f = await formats(st.page);
    const { i, o } = await ed(st.page, (e) => e.caret);
    for (let k = o - st.typed.length; k < o; k++) assert.equal(f[i].chars[k]?.[p], v === "on", `${p} on the typed text at ${i}:${k}`);
  },
  async lossless(st) {
    // L1-L13: the save changes only what the editor declares, and stays well formed.
    const failed = (await roundtrip(st)).filter((r) => r.status === "FAIL" && !/^L14\b/.test(r.id));
    assert.deepEqual(failed.map((r) => `${r.id} ${r.detail}`), [], "the save passes the round-trip check");
  },
  async oracle(st) {
    // L14: the saved text is what the recorded keys and clicks give (roundtrip-harness, input-ops.ts).
    const failed = (await roundtrip(st)).filter((r) => r.status === "FAIL" && /^L14\b/.test(r.id));
    assert.deepEqual(failed.map((r) => `${r.id} ${r.detail}`), [], "the save is what the recorded input gives");
  },
  async "notice-empty"(st) {
    assert.equal(st.notice ?? "", "", "the command was not refused");
    assert.equal((await here2(st)).notice, "", "no notice");
  },
  async "caret-drawn"(st) {
    // The caret at a line's start or end is drawn at that edge of the text (the right edge first in Arabic).
    const h = await here2(st);
    const len = (await storyTexts(st.page))[h.caret.i].length;
    assert.ok(h.caret.o === 0 || h.caret.o === len, `the caret is at a line's edge: ${show(h.caret)}`);
    const keep = st.start;
    st.start = { anchor: null, caret: h.caret };
    const [x] = await extents({ ...st, env: { ...st.env, box: { [st.ctx.where]: [0, 0] } } });
    st.start = keep;
    await ed(st.page, (e, c) => e.setCaret(c), h.caret);
    const g = await ed(st.page, (e) => e.caretGeometry());
    const rtl = st.ctx.script === "rtl";
    const want = (h.caret.o === 0) !== rtl ? x.min : x.max;
    assert.ok(Math.abs(g.x - want) <= 2, `the caret is drawn at x ${g.x}, the text's ${h.caret.o === 0 ? "start" : "end"} is at ${want}`);
  },
  async refused(st) {
    assert.notEqual(st.notice ?? "", "", "the command was refused with a message");
  },
  async story(st, arg) {
    assert.equal((await here2(st)).story, arg);
  },
  async jc(st, arg) {
    const f = await formats(st.page);
    for (const i of selParas(st)) assert.equal(f[i].jc, arg, `w:jc of paragraph ${i}`);
  },
  async style(st, arg) {
    const f = await formats(st.page);
    for (const i of selParas(st)) assert.equal(f[i].style, arg === "Normal" ? "" : arg, `style of paragraph ${i}`);
  },
  async list(st) {
    const f = await formats(st.page);
    st.m.paras.forEach((p, i) => assert.equal(f[i].list, p.list, `paragraph ${i} ${p.list ? "is" : "is not"} a list item`));
  },
  async level(st, arg) {
    const f = await formats(st.page);
    for (const i of selParas(st)) assert.ok(f[i].list, `paragraph ${i} is still a list item`);
    const lv = await ed(st.page, (e, ps) => ps.map((i) => /<w:ilvl w:val="(\d+)"/.exec(e.stories.get(e.state.story).dt.src(i))?.[1] ?? "0"), selParas(st));
    for (const v of lv) assert.equal(v, arg, "list level");
  },
  async rpr(st, arg) {
    const [k, v] = arg.split("=");
    const f = await formats(st.page);
    const [a, b] = st.target ?? [];
    assert.ok(a, "the context has text the command acts on");
    for (let i = a.i; i <= b.i; i++) for (let o = i === a.i ? a.o : 0; o < (i === b.i ? b.o : f[i].chars.length); o++) assert.equal(f[i].chars[o][k], v, `${k} at ${i}:${o}`);
  },
  async spacing(st, arg) {
    const [k, v] = arg.split("=");
    const f = await formats(st.page);
    for (const i of selParas(st)) assert.equal(f[i].spacing[k], v, `w:spacing ${k} of paragraph ${i}`);
  },
  async align(st, arg) {
    const g = await extents(st);
    for (const x of g) {
      const mid = (x.min + x.max) / 2;
      if (arg === "left") assert.ok(Math.abs(x.min - x.boxL) <= 3, `paragraph ${x.i} starts at the column's left (${x.min} vs ${x.boxL})`);
      if (arg === "right") assert.ok(Math.abs(x.max - x.boxR) <= 3, `paragraph ${x.i} ends at the column's right (${x.max} vs ${x.boxR})`);
      if (arg === "center") assert.ok(Math.abs(mid - (x.boxL + x.boxR) / 2) <= 3, `paragraph ${x.i} is centred (${mid} vs ${(x.boxL + x.boxR) / 2})`);
    }
  },
  async moved(st, arg) {
    // The paragraph's leading edge (left in Latin and Chinese, right in Arabic) moved N px into the text.
    const now = await extents(st);
    for (const x of now) {
      const was = st.ext0.find((y) => y.i === x.i);
      const d = st.ctx.script === "rtl" ? was.max - x.max : x.min - was.min;
      assert.ok(Math.abs(d - Number(arg)) <= 2, `paragraph ${x.i} moved ${d} px, Word ${arg}`);
    }
  },
  async "find-count"(st, arg) {
    assert.equal(await ed(st.page, (e) => e.state.find?.count ?? 0), Number(arg), "matches");
  },
  async "page-of-next"(st) {
    // The text after a page break starts on the next page (the fixture's story fits on page 1).
    const g = await ed(st.page, async (e, i) => { await e.idle(); const c = e.caret; await e.setCaret({ i: 0, o: 0 }); const a = e.caretGeometry(); await e.setCaret({ i: i + 1, o: 0 }); const b = e.caretGeometry(); await e.setCaret(c); return [a?.page, b?.page]; }, st.start.caret.i);
    assert.equal(g[1], g[0] + 1, `the rest starts on the page after the story's first one (${g})`);
  },
};

/** Save through the editor and run the round-trip check on the bytes (no reopen in LibreOffice). */
async function roundtrip(st) {
  const { page, env } = st;
  await idle(page);
  const decl = await ed(page, (e) => e.declaredEdits());
  // Parts the editor adds on purpose (a picture's media part, a new footnotes part) are declared as added.
  const added = await ed(page, (e) => e.addedParts());
  const b64 = await ed(page, async (e) => {
    const u = await e.save();
    let s = "";
    for (let k = 0; k < u.length; k += 0x8000) s += String.fromCharCode(...u.subarray(k, k + 0x8000));
    return btoa(s);
  });
  return env.checkRoundtrip(new Uint8Array(fs.readFileSync(env.files[env.cur])), new Uint8Array(Buffer.from(b64, "base64")), { edits: decl.map(env.parseEdit), added, reopen: false });
}

/** Paragraph indexes of the start selection (or the caret's paragraph). */
function selParas(st) {
  const s = st.start;
  const [a, b] = s.anchor && cmp(s.anchor, s.caret) > 0 ? [s.caret, s.anchor] : [s.anchor ?? s.caret, s.caret];
  return Array.from({ length: b.i - a.i + 1 }, (_, k) => a.i + k);
}

/**
 * Left and right edge of each selected paragraph's text as the renderer drew it (its run boxes on
 * the caret's line), and its column's edges (px on the page). The caret only finds the line: its x
 * is not the text's edge in Arabic.
 */
async function extents(st) {
  const ps = selParas(st);
  const box = st.env.box[st.ctx.where];
  const kind = st.story === "word/document.xml" ? "body" : st.ctx.where;
  return ed(st.page, async (e, [ps, box, kind]) => {
    await e.idle();
    const c = e.caret, an = e.anchor;
    const d = window.__docx.doc;
    const out = [];
    for (const i of ps) {
      await e.setCaret({ i, o: 0 });
      const g = e.caretGeometry();
      const runs = await d.collectPageRuns(g.page, { width: Math.round((d.pageSize(g.page).widthPt * 96) / 72) });
      // In the table, the right cell's text shares the first line: keep the runs left of this cell's right edge.
      const on = runs.filter((r) => r.source?.story === kind && r.text?.trim() && r.y < g.y + g.h - 1 && r.y + r.h > g.y + 1 && (!box[1] || r.x < box[1] + 12));
      out.push({ i, min: Math.min(...on.map((r) => r.x)), max: Math.max(...on.map((r) => r.x + r.w)), boxL: box[0], boxR: box[1] });
    }
    await e.setCaret(c, an ?? undefined);
    return out;
  }, [ps, box, kind]);
}

/**
 * The column of a where, px on the page: its left edge is where the where's second Latin paragraph
 * (left-aligned, as opened) starts; it is as wide as the text column (fixture.mjs: A4, 1440-twip
 * side margins, so 9026 twips) or the table cell (4500 twips less 108 each side).
 */
async function measureBox(st) {
  const px = (tw) => (tw / 1440) * 96;
  const first = st.story === "word/document.xml" ? 1 : 0;
  const keep = st.start;
  st.start = { anchor: null, caret: { i: first + 1, o: 0 } };
  const [x] = await extents({ ...st, env: { ...st.env, box: { [st.ctx.where]: [0, 0] } } });
  st.start = keep;
  const L = x.min;
  const R = st.ctx.where === "cell" ? L + px(4500 - 216) : px(11906 - 1440);
  return [L, R];
}

// Measure the start extents for `moved` and `align` (the column, then each selected paragraph) before the actions run.
const origSetup = setup;
for (const k of Object.keys(contexts))
  contexts[k].setup = async (env, row, name) => {
    const st = await origSetup(env, row, name);
    if (row.expect.some((s) => s.startsWith("moved") || s.startsWith("align"))) {
      env.box ??= {};
      env.box[st.ctx.where] ??= await measureBox(st);
      st.ext0 = await extents(st);
    }
    return st;
  };
