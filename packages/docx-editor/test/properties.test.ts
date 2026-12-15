// s1 property tests (docs/stories/properties.md): random edit sequences (typing, Enter,
// deleting inside a paragraph, joining two paragraphs, bold / italic / underline on a range)
// through the editor's own paragraph functions and DocText on the public DOCX fixtures. After
// every step the round-trip harness (L1-L7, L11-L13, no browser) must PASS with the
// declaration built from DocText's operation record the way DocxEditor.declaredFor builds it,
// and restoring the first snapshot (undo) gives the original bytes back. fast-check (MIT),
// fixed seed; OOXML_FC_SEED and OOXML_FC_RUNS widen a run.
//
// Review 16, finding 1: these tests call the paragraph functions, so they check losslessness, the text model and
// undo only. The expected-result oracle (L14) reads the app shell's input log, and the oracle's property test and
// the seeded bugs that need it (K1-K4, K8-K11, K13, K14) run through the recorder and the editor classes in the
// browser: apps/demo/e2e/properties.e2e.mjs, seeded by scripts/seed-props.mjs.
//
// Review 13, finding 9: the declaration is the editor's own (declaration.ts), and every step is
// checked against a model of the expected result: the paragraphs' texts, with each command applied
// to plain strings. The review's seeded bug (typing inserts the text twice, evidence/seed13.sh S1)
// is run through the same property and must be found.
import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import fc from "fast-check";
import { indexXml, openPackage } from "@ooxml-editor/opc-patch";
import { deleteRange, EditRefused, formatRange, graphemeBounds, insertText, mergeParas, splitAt, type RunProp } from "../src/para.js";
import { assignOrigins, DocText, readStory } from "../src/story.js";
import { declarationOf } from "../src/declaration.js";

const here = path.dirname(fileURLToPath(import.meta.url));
const FIX = path.resolve(here, "../../../opc-patch/test/fixtures");
const read = (f: string) => new Uint8Array(fs.readFileSync(path.join(FIX, f)));
const SEED = Number(process.env.OOXML_FC_SEED ?? 20261211);
const RUNS = Number(process.env.OOXML_FC_RUNS ?? 10);
const DOC = "word/document.xml";

// The harness is built after this package (npm run build), so it is loaded from its build at run time.
type Rule = { id: string; status: string; detail: string };
const harness = (await import(new URL("../../../roundtrip-harness/dist/src/check.js", import.meta.url).href)) as {
  checkRoundtrip(o: Uint8Array, s: Uint8Array, opt: { edits: unknown[]; reopen: boolean; scratch?: string }): Promise<Rule[]>;
  parseEdit(s: string): unknown;
};
async function failures(o: Uint8Array, s: Uint8Array, edits: string[]): Promise<string[]> {
  const rules = await harness.checkRoundtrip(o, s, { edits: edits.map(harness.parseEdit), reopen: false, scratch: process.env.TMPDIR ?? "/tmp" });
  return rules.filter((r) => r.status === "FAIL").map((r) => `${r.id}: ${r.detail.slice(0, 300)}`);
}

type Cmd =
  | { k: "type"; p: number; o: number; text: string }
  | { k: "enter"; p: number; o: number }
  | { k: "delete"; p: number; o: number; len: number }
  | { k: "join"; p: number }
  | { k: "format"; p: number; o: number; len: number; prop: RunProp; on: boolean };
// A place in the text as a fraction in [0, 1), spread evenly (fc.double leans hard towards 0).
const frac = fc.noBias(fc.integer({ min: 0, max: 999_999 })).map((n) => n / 1_000_000);
const text = fc.string({ unit: fc.constantFrom("a", "B", " ", "&", "<", "\"", "中", "文", "é", "😀"), minLength: 1, maxLength: 6 });
const cmd: fc.Arbitrary<Cmd> = fc.oneof(
  { weight: 4, arbitrary: fc.record({ k: fc.constant("type" as const), p: frac, o: frac, text }) },
  { weight: 1, arbitrary: fc.record({ k: fc.constant("enter" as const), p: frac, o: frac }) },
  { weight: 2, arbitrary: fc.record({ k: fc.constant("delete" as const), p: frac, o: frac, len: fc.integer({ min: 1, max: 8 }) }) },
  { weight: 1, arbitrary: fc.record({ k: fc.constant("join" as const), p: frac }) },
  { weight: 2, arbitrary: fc.record({ k: fc.constant("format" as const), p: frac, o: frac, len: fc.integer({ min: 1, max: 8 }), prop: fc.constantFrom("w:b" as RunProp, "w:i" as RunProp, "w:u" as RunProp), on: fc.boolean() }) },
);

/** A caret offset from a fraction, on a grapheme boundary as the editor's caret is (never inside an emoji). */
function at(text: string, f: number): number {
  const b = graphemeBounds(text);
  return b[Math.floor(f * b.length)]!;
}
/** The end of a selection of `len` graphemes from `a`. */
function after(text: string, a: number, len: number): number {
  const b = graphemeBounds(text).filter((x) => x >= a);
  return b[Math.min(b.length - 1, len)]!;
}

// Findings S1-1, S1-2, S1-4 and S1-5 (docs/handover/s1.md) are fixed in a23: Enter at a
// paragraph's start, a join and an Enter in one sequence, and an edit after an Enter are drawn.

/** The paragraph functions a step uses; the seeded-bug test swaps one for a broken one. */
const OPS = { insertText, splitAt, deleteRange, mergeParas, formatRange };
type Ops = typeof OPS;

/**
 * The expected paragraph texts after a step (the oracle): typing inserts its text (line breaks
 * dropped, as the editor does), Enter splits, a delete removes the range, a join concatenates, a
 * format changes no text.
 */
function expect(model: string[], c: Cmd, i: number, a: number, b: number): void {
  const t = model[i]!;
  if (c.k === "type") model[i] = t.slice(0, a) + c.text.replace(/[\r\n]/g, "") + t.slice(a);
  else if (c.k === "enter") model.splice(i, 1, t.slice(0, a), t.slice(a));
  else if (c.k === "delete") model[i] = t.slice(0, a) + t.slice(b);
  else if (c.k === "join") model.splice(i, 2, t + model[i + 1]!);
}

/** One step on DocText, the way DocxEditor does it; false when the step is refused (nothing changes). */
function apply(dt: DocText, c: Cmd, model: string[], { insertText, splitAt, deleteRange, mergeParas, formatRange }: Ops, log: Record<string, unknown>[] = []): boolean {
  const i = Math.floor(c.p * dt.paras.length);
  const para = dt.para(i);
  const rec = (o: Record<string, unknown>) => log.push({ ...o, t: DOC, d: log.length + 1 });
  try {
    switch (c.k) {
      case "type": {
        const a = at(para.text, c.o);
        dt.replace(i, i, [insertText(para, a, c.text)], undefined, { a, b: a, len: c.text.length });
        rec({ k: "replace", a: { p: i, o: a }, b: { p: i, o: a }, text: c.text });
        expect(model, c, i, a, a);
        return true;
      }
      case "enter": {
        const o = at(para.text, c.o);
        dt.replace(i, i, splitAt(para, o));
        rec({ k: "split", a: { p: i, o }, b: { p: i, o } });
        expect(model, c, i, o, o);
        return true;
      }
      case "delete": {
        const a = at(para.text, c.o);
        const b = after(para.text, a, c.len);
        if (a === b) return false;
        dt.replace(i, i, [deleteRange(para, a, b)], undefined, { a, b, len: 0 });
        rec({ k: "replace", a: { p: i, o: a }, b: { p: i, o: b }, text: "" });
        expect(model, c, i, a, b);
        return true;
      }
      case "join": {
        if (i + 1 >= dt.paras.length) return false;
        const [x, y] = [dt.paras[i]!, dt.paras[i + 1]!];
        // DocxEditor.join refuses a join across a parent, or with anything but whitespace between.
        if (x.parent !== y.parent || dt.text.slice(x.end, y.start).trim()) return false;
        const len = para.text.length;
        dt.replace(i, i + 1, [mergeParas(para, dt.para(i + 1))]);
        rec({ k: "replace", a: { p: i, o: len }, b: { p: i + 1, o: 0 }, text: "" });
        expect(model, c, i, 0, 0);
        return true;
      }
      case "format": {
        const a = at(para.text, c.o);
        const b = after(para.text, a, c.len);
        if (a === b) return false;
        dt.replace(i, i, [formatRange(para, a, b, c.prop, c.on)], `rpr@${a}-${b}`);
        rec({ k: "fmt", a: { p: i, o: a }, b: { p: i, o: b }, f: { kind: c.prop.slice(2), prop: c.prop, on: c.on } });
        return true;
      }
    }
  } catch (e) {
    if (e instanceof EditRefused) return false;
    throw e;
  }
}

/** The editor's own declaration (DocxEditor.declaredFor). */
const declaration = (dt: DocText, origText: string, origSrc: Map<string, string>) => declarationOf({ part: DOC, root: "w:body", dt, origText, origSrc });

const FILES = ["docx-001-type-scale.docx", "docx-002-tab-stops-indents.docx", "docx-003-table-iso-216.docx", "docx-008-numbering.docx", "docx-009-headers-footers.docx", "docx-066-cell-clipping.docx"];

/** The property on one file; `ops` swaps in a broken paragraph function for the seeded-bug test. */
async function property(file: string, ops: Ops, runs: number): Promise<void> {
    const orig = read(file);
    const base = await (await openPackage(orig)).save();
    // P2 and P5: no edit changes no part, and our own output saved again is the same bytes.
    assert.deepEqual(await failures(orig, base, []), []);
    assert.deepEqual(await (await openPackage(base)).save(), base);
    const text0 = await (await openPackage(orig)).readText(DOC);
    await fc.assert(
      fc.asyncProperty(fc.array(cmd, { minLength: 1, maxLength: 6 }), async (cmds) => {
        const idx = indexXml(text0);
        const paras = readStory(idx).paras;
        assignOrigins(idx, paras);
        const dt = new DocText(text0, paras);
        const origSrc = new Map(dt.paras.map((p, i) => [p.origin!, dt.src(i)]));
        const first = dt.snapshot();
        const pkg = await openPackage(orig);
        const model = dt.paras.map((_, i) => dt.para(i).text);
        const log: Record<string, unknown>[] = [];
        for (const c of cmds) {
          if (!apply(dt, c, model, ops, log)) continue;
          indexXml(dt.text);
          const cur = await pkg.readText(DOC);
          if (cur !== dt.text) await pkg.editPart(DOC, [{ start: 0, end: cur.length, insert: dt.text }]);
          const saved = await pkg.save();
          assert.deepEqual(await failures(orig, saved, [...declaration(dt, text0, origSrc)]), [], `${file} after ${JSON.stringify(c)}`);
          // The oracle: the saved paragraphs, read again from the saved part, hold the model's texts.
          const again = new DocText(await (await openPackage(saved)).readText(DOC), readStory(indexXml(await (await openPackage(saved)).readText(DOC))).paras);
          assert.deepEqual(again.paras.map((_, i) => again.para(i).text), model, `${file}: the text after ${JSON.stringify(c)} is not the expected one`);
        }
        // P1: undo to the first snapshot gives the original part and the original parts.
        dt.restore(first);
        assert.equal(dt.text, text0);
        const cur = await pkg.readText(DOC);
        if (cur !== dt.text) await pkg.editPart(DOC, [{ start: 0, end: cur.length, insert: dt.text }]);
        assert.deepEqual(await pkg.save(), base);
      }),
      { seed: SEED, numRuns: runs, endOnFailure: !process.env.OOXML_FC_SHRINK },
    );
}

for (const file of FILES) {
  test(`properties: random DOCX edit sequences on ${file} stay lossless and undo to the original bytes`, { timeout: 600_000 }, () => property(file, OPS, RUNS));
}

test("properties: review 13's seeded DOCX bug (typing inserts the text twice) is found", { timeout: 600_000 }, async () => {
  const twice: Ops = { ...OPS, insertText: (p, o, t) => insertText(p, o, t + t) };
  await assert.rejects(property(FILES[0]!, twice, RUNS), (e: Error) => /is not the expected one|L14/.test(String((e.cause as Error | undefined)?.message)));
});

/** Review 14, finding 11: the first file (in FILES order) on which the property fails with `ops`, and its message; null when none does. */
async function foundOn(ops: Ops, runs: number): Promise<string | null> {
  for (const file of FILES) {
    try {
      await property(file, ops, runs);
    } catch (e) {
      return `${file}: ${String((e as Error & { cause?: Error }).cause?.message ?? (e as Error).message)}`;
    }
  }
  return null;
}

test("properties: review 14's seeded DOCX bug T2 (a format reaches one character past the selection) is found", { timeout: 1_800_000 }, async () => {
  // evidence/seed14.sh T2: para.ts formatRange's restyleRange(para, a, b, …) gets min(b + 1, length).
  const tooFar: Ops = { ...OPS, formatRange: (p, a, b, prop, on) => formatRange(p, a, Math.min(b + 1, p.text.length), prop, on) };
  assert.match((await foundOn(tooFar, Math.max(RUNS, 50))) ?? "not found", /L\d|rpr|outside/i);
});

test("properties: review 14's seeded DOCX bug T3 (Enter drops the paragraph style of the second half) is found", { timeout: 1_800_000 }, async () => {
  // evidence/seed14.sh T3: para.ts splitAt's right half gets pPr.full without its w:pStyle.
  const dropsStyle: Ops = { ...OPS, splitAt: (p, o) => { const [l, r] = splitAt(p, o); return [l, r.replace(/<w:pStyle [^>]*\/>/, "")]; } };
  assert.match((await foundOn(dropsStyle, Math.max(RUNS, 50))) ?? "not found", /L\d|pStyle|style/i);
});
