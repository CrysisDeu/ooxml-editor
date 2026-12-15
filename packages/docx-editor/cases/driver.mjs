// Random DOCX edit sequences for the property tests (docs/stories/properties.md): the editor's own
// paragraph functions on DocText, as DocxEditor calls them (typing, Enter, delete, join, bold /
// italic / underline, paragraph and character formats, a page break, tracked insertions and
// deletions), with undo and redo over DocText snapshots. No browser.
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import fc from "fast-check";
import { indexXml, openPackage } from "@ooxml-editor/opc-patch";
import { deleteRange, EditRefused, formatRange, graphemeBounds, insertText, mergeParas, parsePara, splitAt } from "../dist/src/para.js";
import { appendPageBreak, setCharProp, setParaProp } from "../dist/src/format.js";
import { deleteTracked, insertTracked } from "../dist/src/track.js";
import { assignOrigins, DocText, readStory } from "../dist/src/story.js";

const here = path.dirname(fileURLToPath(import.meta.url));
const FIX = path.resolve(here, "../../opc-patch/test/fixtures");
export const FILES = ["docx-001-type-scale.docx", "docx-002-tab-stops-indents.docx", "docx-003-table-iso-216.docx", "docx-006-japanese-columns.docx", "docx-008-numbering.docx", "docx-009-headers-footers.docx", "docx-033-article-sections.docx", "docx-066-cell-clipping.docx", "docx-081-float-page-foot.docx"];
export const read = (f) => new Uint8Array(fs.readFileSync(path.join(FIX, f)));
export const DOC = "word/document.xml";

const frac = fc.noBias(fc.integer({ min: 0, max: 999_999 })).map((n) => n / 1_000_000);
const text = fc.string({ unit: fc.constantFrom("a", "B", " ", "&", "<", '"', "'", ">", "中", "文", "é", "😀", "👍🏽", "ש"), minLength: 1, maxLength: 6 });
export const command = fc.oneof(
  { weight: 4, arbitrary: fc.record({ k: fc.constant("type"), p: frac, o: frac, text }) },
  { weight: 1, arbitrary: fc.record({ k: fc.constant("enter"), p: frac, o: frac }) },
  { weight: 2, arbitrary: fc.record({ k: fc.constant("delete"), p: frac, o: frac, len: fc.integer({ min: 1, max: 8 }) }) },
  { weight: 1, arbitrary: fc.record({ k: fc.constant("join"), p: frac }) },
  { weight: 2, arbitrary: fc.record({ k: fc.constant("format"), p: frac, o: frac, len: fc.integer({ min: 1, max: 8 }), prop: fc.constantFrom("w:b", "w:i", "w:u"), on: fc.boolean() }) },
  { weight: 1, arbitrary: fc.record({ k: fc.constant("jc"), p: frac, v: fc.constantFrom("left", "center", "right", "both") }) },
  { weight: 1, arbitrary: fc.record({ k: fc.constant("char"), p: frac, o: frac, len: fc.integer({ min: 1, max: 8 }), prop: fc.constantFrom("sz", "color", "highlight"), v: fc.integer({ min: 0, max: 5 }) }) },
  { weight: 1, arbitrary: fc.record({ k: fc.constant("pagebreak"), p: frac, o: frac }) },
  { weight: 2, arbitrary: fc.record({ k: fc.constant("trackType"), p: frac, o: frac, text }) },
  { weight: 1, arbitrary: fc.record({ k: fc.constant("trackDelete"), p: frac, o: frac, len: fc.integer({ min: 1, max: 8 }) }) },
  { weight: 1, arbitrary: fc.constant({ k: "undo" }) },
  { weight: 1, arbitrary: fc.constant({ k: "redo" }) },
);
const TRACKED = new Set(["trackType", "trackDelete", "undo", "redo"]);
/**
 * A sequence with Track Changes off (plain commands) or on (tracked typing and deleting), as in
 * the editor, where one session edits in one mode (a mix would track only part of the change).
 */
export const sequence = (max = 6, files = FILES) =>
  fc.oneof(
    fc.record({ file: fc.constantFrom(...files), cmds: fc.array(command.filter((c) => !c.k.startsWith("track")), { minLength: 1, maxLength: max }) }),
    fc.record({ file: fc.constantFrom(...files), cmds: fc.array(command.filter((c) => TRACKED.has(c.k)), { minLength: 1, maxLength: max }) }),
  );

function at(t, f) {
  const b = graphemeBounds(t);
  return b[Math.floor(f * b.length)];
}
function after(t, a, len) {
  const b = graphemeBounds(t).filter((x) => x >= a);
  return b[Math.min(b.length - 1, len)];
}
const CHAR = { sz: (v) => 16 + v * 4, color: (v) => ["FF0000", "00B050", "0070C0", "7030A0", "000000", ""][v], highlight: (v) => ["yellow", "green", "cyan", "magenta", "red", ""][v] };

/** One step, as DocxEditor does it; returns the caret after it, or null when refused (nothing changes). */
function step(dt, c, rev, model) {
  const i = Math.floor(c.p * dt.paras.length);
  const para = dt.para(i);
  const t = model?.[i];
  switch (c.k) {
    case "type": {
      const a = at(para.text, c.o);
      dt.replace(i, i, [insertText(para, a, c.text)], undefined, { a, b: a, len: c.text.length });
      if (model) model[i] = t.slice(0, a) + c.text.replace(/[\r\n]/g, "") + t.slice(a);
      return { i, o: a + c.text.replace(/[\r\n]/g, "").length };
    }
    case "trackType": {
      const a = at(para.text, c.o);
      dt.replace(i, i, [insertTracked(para, a, c.text, rev)]);
      if (model) model[i] = t.slice(0, a) + c.text.replace(/[\r\n]/g, "") + t.slice(a);
      return { i, o: a + c.text.length };
    }
    case "enter": {
      const o = at(para.text, c.o);
      dt.replace(i, i, splitAt(para, o));
      if (model) model.splice(i, 1, t.slice(0, o), t.slice(o));
      return { i: i + 1, o: 0 };
    }
    case "delete":
    case "trackDelete": {
      const a = at(para.text, c.o), b = after(para.text, a, c.len);
      if (a === b) return null;
      dt.replace(i, i, [c.k === "delete" ? deleteRange(para, a, b) : deleteTracked(para, a, b, rev)], undefined, { a, b, len: 0 });
      if (model && c.k === "delete") model[i] = t.slice(0, a) + t.slice(b);
      return { i, o: a };
    }
    case "join": {
      if (i + 1 >= dt.paras.length) return null;
      const [x, y] = [dt.paras[i], dt.paras[i + 1]];
      if (x.parent !== y.parent || dt.text.slice(x.end, y.start).trim()) return null;
      const len = para.text.length;
      dt.replace(i, i + 1, [mergeParas(para, dt.para(i + 1))]);
      if (model) model.splice(i, 2, t + model[i + 1]);
      return { i, o: len };
    }
    case "format": {
      const a = at(para.text, c.o), b = after(para.text, a, c.len);
      if (a === b) return null;
      dt.replace(i, i, [formatRange(para, a, b, c.prop, c.on)], `rpr@${a}-${b}`);
      return { i, o: b };
    }
    case "char": {
      // DocxEditor.setCharacter: fresh ids above every w:id, declared rp:<prop>@<range>.
      const a = at(para.text, c.o), b = after(para.text, a, c.len);
      if (a === b) return null;
      let id = Math.max(0, ...[...dt.text.matchAll(/\sw:id="(\d+)"/g)].map((m) => Number(m[1])));
      const next = setCharProp(para, a, b, c.prop, CHAR[c.prop](c.v), () => String(++id));
      if (next === para.src) return null;
      dt.replace(i, i, [next], `rp:${c.prop}@${a}-${b}`);
      return { i, o: b };
    }
    case "jc": {
      // DocxEditor.setParagraph: declared pp:<prop>.
      const next = setParaProp(para, "jc", c.v);
      if (next === para.src) return null;
      dt.replace(i, i, [next], "pp:jc");
      return { i, o: 0 };
    }
    case "pagebreak": {
      // DocxEditor.insertPageBreak: split at the caret, the break ends the first half; refused in a table cell.
      const before = dt.text.slice(0, dt.paras[i].start);
      if ((before.match(/<w:tc\b/g) ?? []).length > (before.match(/<\/w:tc>/g) ?? []).length) return null;
      const o = at(para.text, c.o);
      const [l, r] = splitAt(para, o);
      dt.replace(i, i, [appendPageBreak(parsePara(l)), r]);
      if (model) model.splice(i, 1, t.slice(0, o), t.slice(o));
      return { i: i + 1, o: 0 };
    }
  }
  return null;
}

/** Run one sequence on word/document.xml. `model` (optional): the paragraph texts expected, kept in step. */
export async function drive(file, cmds, { model: withModel = false, each } = {}) {
  const orig = read(file);
  const pkg = await openPackage(orig);
  const text0 = await pkg.readText(DOC);
  const idx = indexXml(text0);
  const paras = readStory(idx).paras;
  assignOrigins(idx, paras);
  const dt = new DocText(text0, paras);
  const origSrc = new Map(dt.paras.map((p, i) => [p.origin, dt.src(i)]));
  // DocxEditor.rv(): ids above every w:id of the part, each declared rev:<id>.
  let n = 0;
  const rev = { author: "Prop Tester", date: "2026-12-14T00:00:00Z", own: new Set(), id() {
    for (const m of dt.text.matchAll(/\sw:id="(\d+)"/g)) n = Math.max(n, Number(m[1]));
    const id = String(++n);
    dt.key(`rev:${id}`);
    this.own.add(id);
    return id;
  } };
  const model = withModel ? dt.paras.map((_, i) => dt.para(i).text) : null;
  const done = [], undone = [];
  const log = [];
  for (const c of cmds) {
    if (c.k === "undo" || c.k === "redo") {
      const from = c.k === "undo" ? done : undone, to = c.k === "undo" ? undone : done;
      const e = from.pop();
      if (e) {
        to.push(dt.snapshot());
        dt.restore(e);
      }
      log.push({ c, ok: !!e });
      continue;
    }
    const snap = dt.snapshot();
    const m0 = model && [...model];
    let caret = null;
    try {
      caret = step(dt, c, rev, model);
    } catch (e) {
      if (!(e instanceof EditRefused)) throw e;
    }
    if (caret === null || dt.text === snap.text) {
      if (model) model.splice(0, model.length, ...m0);
      if (dt.text !== snap.text) throw new Error(`a refused step changed the text: ${JSON.stringify(c)}`);
      log.push({ c, refused: true });
      continue;
    }
    done.push(snap);
    undone.length = 0;
    log.push({ c, caret });
    if (each) await each({ dt, c, caret, model, text0 });
  }
  const save = async () => {
    const cur = await pkg.readText(DOC);
    if (cur !== dt.text) await pkg.editPart(DOC, [{ start: 0, end: cur.length, insert: dt.text }]);
    return pkg.save();
  };
  return { orig, pkg, dt, done, undone, log, text0, origSrc, save, model };
}

export function undoAll(r) {
  while (r.done.length) {
    r.undone.push(r.dt.snapshot());
    r.dt.restore(r.done.pop());
  }
}
export function redoAll(r) {
  while (r.undone.length) {
    r.done.push(r.dt.snapshot());
    r.dt.restore(r.undone.pop());
  }
}
