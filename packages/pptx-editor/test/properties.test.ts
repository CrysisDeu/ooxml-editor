// s1 property tests (docs/stories/properties.md): random text edit sequences (typing, Enter,
// Shift+Enter, deleting a range, the format buttons) through the editor's own text-body
// functions on the public PPTX fixtures. After every step the round-trip harness (L1-L7,
// L11-L13, no browser) must PASS with the declaration built from the body's own op log, the
// slide must stay well-formed and keep every other shape byte for byte, and undoing every step
// through History gives the original bytes back. fast-check (MIT), fixed seed; OOXML_FC_SEED and
// OOXML_FC_RUNS widen a run.
//
// Review 16, finding 1: these tests call the paragraph functions, so they check losslessness, the text model and
// undo only. The expected-result oracle (L14) reads the app shell's input log, and the oracle's property test and
// the seeded bugs that need it (K1-K4, K8-K11, K13, K14) run through the recorder and the editor classes in the
// browser: apps/demo/e2e/properties.e2e.mjs, seeded by scripts/seed-props.mjs.
//
// Review 13, finding 9: every step is also checked against a model of the expected result: the
// paragraphs' texts (an atom such as a line break or a field is one character), with each command
// applied to plain strings, compared with the body read again from the saved slide. The review's
// seeded bug (Enter drops the first run after the caret, evidence/seed13.sh S2) runs through the
// same property and must be found.
import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import fc from "fast-check";
import { indexXml, openPackage } from "@ooxml-editor/opc-patch";
import { Deck } from "../src/deck.js";
import { applyBody, deleteRange, findShape, insertLineBreak, paraLength, parseBody, replaceText, splitParagraph, type Body, type Pos } from "../src/txbody.js";
import { formatParas, formatRuns, type ParaFormat, type RunFormat } from "../src/format.js";
import { History } from "../src/history.js";
import { remapRanges } from "../src/fmt-ranges.js";

const here = path.dirname(fileURLToPath(import.meta.url));
const FIX = path.resolve(here, "../../../opc-patch/test/fixtures");
const read = (f: string) => new Uint8Array(fs.readFileSync(path.join(FIX, f)));
const SEED = Number(process.env.OOXML_FC_SEED ?? 20261211);
const RUNS = Number(process.env.OOXML_FC_RUNS ?? 10);
const S1 = "ppt/slides/slide1.xml";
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
  | { k: "type"; a: number; b: number; text: string }
  | { k: "enter" | "br"; a: number; b: number }
  | { k: "delete"; a: number; b: number; c: number; d: number }
  | { k: "run"; a: number; b: number; c: number; d: number; f: RunFormat }
  | { k: "para"; a: number; b: number; f: ParaFormat };
// A place in the text as a fraction in [0, 1), spread evenly (fc.double leans hard towards 0).
const frac = fc.noBias(fc.integer({ min: 0, max: 999_999 })).map((n) => n / 1_000_000);
const text = fc.string({ unit: fc.constantFrom("a", "B", " ", "&", "<", "\"", "中", "文", "😀", "\t", "é"), minLength: 0, maxLength: 6 });
const runFormat: fc.Arbitrary<RunFormat> = fc.oneof(
  fc.record({ kind: fc.constantFrom("b" as const, "i" as const, "u" as const), on: fc.boolean() }),
  fc.record({ kind: fc.constant("sz" as const), pt: fc.integer({ min: 8, max: 60 }) }),
  fc.record({ kind: fc.constant("color" as const), rgb: fc.constantFrom("FF0000", "00B050", "1F3864") }),
);
const paraFormat: fc.Arbitrary<ParaFormat> = fc.oneof(
  fc.record({ kind: fc.constant("algn" as const), value: fc.constantFrom("l" as const, "ctr" as const, "r" as const, "just" as const) }),
  fc.record({ kind: fc.constant("bullet" as const), value: fc.constantFrom("none" as const, "char" as const, "num" as const) }),
  fc.record({ kind: fc.constant("lnSpc" as const), pct: fc.constantFrom(100, 150, 200) }),
);
const cmd: fc.Arbitrary<Cmd> = fc.oneof(
  { weight: 4, arbitrary: fc.record({ k: fc.constant("type" as const), a: frac, b: frac, text }) },
  { weight: 1, arbitrary: fc.record({ k: fc.constantFrom("enter" as const, "br" as const), a: frac, b: frac }) },
  { weight: 2, arbitrary: fc.record({ k: fc.constant("delete" as const), a: frac, b: frac, c: frac, d: frac }) },
  { weight: 2, arbitrary: fc.record({ k: fc.constant("run" as const), a: frac, b: frac, c: frac, d: frac, f: runFormat }) },
  { weight: 1, arbitrary: fc.record({ k: fc.constant("para" as const), a: frac, b: frac, f: paraFormat }) },
);

/** A position in the body now, from two fractions (paragraph, offset), on a grapheme boundary as the caret is. */
const graphemes = new Intl.Segmenter(undefined, { granularity: "grapheme" });
function pos(body: Body, a: number, b: number): Pos {
  const p = Math.floor(a * body.paras.length);
  const para = body.paras[p]!;
  const text = para.items.map((it) => (it.kind === "r" ? it.text : "\u0001")).join("");
  const bounds = [...graphemes.segment(text)].map((g) => g.index).concat(paraLength(para));
  return { p, o: bounds[Math.floor(b * bounds.length)]! };
}
const ordered = (x: Pos, y: Pos): [Pos, Pos] => (x.p < y.p || (x.p === y.p && x.o <= y.o) ? [x, y] : [y, x]);

// Finding S1-6 (docs/handover/s1.md) is fixed in a23: Enter at a paragraph's start, an Enter
// and a join in one hunk, and edits after an Enter are drawn.

/** The text functions a step uses; the seeded-bug tests swap one for a broken one. */
const OPS = { replaceText, splitParagraph, insertLineBreak, deleteRange, formatRuns, remapRanges };
type Ops = typeof OPS;
/** A paragraph's text with each atom (a line break, a field) as one character, as positions count it. */
const textOf = (p: Body["paras"][number]) => p.items.map((it) => (it.kind === "r" ? it.text : "\u0001")).join("");

/**
 * Review 14, finding 11: the formats' places, as the editor tracks them (editor.ts format() and apply()): undefined
 * before any format, the selections a run format went to, moved with every later edit (remapRanges), null once a
 * paragraph count change made them the whole body.
 */
type Fmt = { ranges: string[] | null | undefined };
function apply(body: Body, c: Cmd, done: Set<string>, model: string[], ops: Ops, fmt: Fmt, log: Record<string, unknown>[], t: string): boolean {
  const before = body.paras.map(textOf);
  const formatted = step(body, c, done, model, ops, fmt, log, t);
  if (!formatted && fmt.ranges) fmt.ranges = ops.remapRanges(fmt.ranges, before, body.paras.map(textOf));
  return formatted;
}
function step(body: Body, c: Cmd, done: Set<string>, model: string[], ops: Ops, fmt: Fmt, log: Record<string, unknown>[], target: string): boolean {
  const at = pos(body, c.a, c.b);
  // A record of the commands, one history step each (shown nowhere; the oracle reads the input log instead).
  const d = log.length + 1;
  const rec = (o: Record<string, unknown>) => log.push({ ...o, t: target, d });
  done.add(c.k);
  const t = model[at.p]!;
  switch (c.k) {
    case "type":
      rec({ k: "replace", a: at, b: at, text: c.text });
      ops.replaceText(body, at, at, c.text);
      model[at.p] = t.slice(0, at.o) + c.text + t.slice(at.o);
      return false;
    case "enter":
      rec({ k: "split", a: at, b: at });
      ops.splitParagraph(body, at);
      model.splice(at.p, 1, t.slice(0, at.o), t.slice(at.o));
      return false;
    case "br":
      rec({ k: "br", a: at, b: at });
      ops.insertLineBreak(body, at);
      model[at.p] = t.slice(0, at.o) + "\u0001" + t.slice(at.o);
      return false;
    case "delete": {
      const [x, y] = ordered(at, pos(body, c.c, c.d));
      if (x.p !== y.p) done.add("join");
      rec({ k: "replace", a: x, b: y, text: "" });
      ops.deleteRange(body, x, y);
      model.splice(x.p, y.p - x.p + 1, model[x.p]!.slice(0, x.o) + model[y.p]!.slice(y.o));
      return false;
    }
    case "run": {
      const [x, y] = ordered(at, pos(body, c.c, c.d));
      if (fmt.ranges === undefined) fmt.ranges = [];
      const same = x.p === y.p && x.o === y.o;
      if (fmt.ranges) fmt.ranges.push(same ? `${x.p}.0-${x.p}.${Number.MAX_SAFE_INTEGER}` : `${x.p}.${x.o}-${y.p}.${y.o}`);
      rec({ k: "fmt", a: x, b: y, f: c.f });
      ops.formatRuns(body, x, y, c.f);
      return true;
    }
    case "para":
      if (fmt.ranges === undefined) fmt.ranges = [];
      rec({ k: "pfmt" });
      formatParas(body, at, at, c.f);
      return true;
  }
}

/** The editor's text declaration for one shape: its body, the format key (`fmt@<ranges>` while they are known), `p:<n>` per original paragraph touched, `p:+<k>` for new ones. */
function declaration(id: string, body: Body, formatted: boolean, fmt: Fmt): string {
  const fresh = body.paras.filter((p) => p.key === null).length;
  const fk = fmt.ranges ? `shape:${id}/fmt@${fmt.ranges.join(";")}` : `shape:${id}/fmt`;
  const keys = [`shape:${id}/txBody`, ...(formatted ? [fk] : []), ...[...body.touched].sort((x, y) => x - y).map((n) => `shape:${id}/p:${n}`), ...(fresh ? [`shape:${id}/p:+${fresh}`] : [])];
  return `${S1}#p:spTree{${keys.join(",")}}`;
}

const FILES = ["pptx-008-placeholders.pptx", "pptx-005-japanese-text.pptx", "pptx-003-table-units.pptx", "pptx-007-group-connectors.pptx", "pptx-020-table-row-growth.pptx"];

/** The property on one file; `ops` swaps in a broken text function for the seeded-bug test. */
async function property(file: string, ops: Ops, runs: number): Promise<void> {
  {
    const orig = read(file);
    const base = await (await openPackage(orig)).save();
    // P2 and P5: no edit changes no part, and our own output saved again is the same bytes.
    assert.deepEqual(await failures(orig, base, []), []);
    assert.deepEqual(await (await openPackage(base)).save(), base);
    const text0 = await (await openPackage(orig)).readText(S1);
    const idx0 = indexXml(text0);
    // Top-level text shapes of slide 1 (group children move in their group's space; the e2e covers them).
    const tree = idx0.elements.find((e) => e.name === "p:spTree")!;
    const ids = idx0.children(tree).filter((e) => e.name === "p:sp").map((sp) => idx0.elements.find((e) => e.name === "p:cNvPr" && e.start > sp.start && e.end < sp.end)!.attributes.id!);
    if (!ids.length) return;
    await fc.assert(
      fc.asyncProperty(fc.integer({ min: 0, max: ids.length - 1 }), fc.array(cmd, { minLength: 1, maxLength: 8 }), async (si, cmds) => {
        const id = ids[si]!;
        const deck = new Deck(await openPackage(orig));
        const history = new History();
        let formatted = false;
        let t = text0;
        const body = parseBody(indexXml(t), findShape(indexXml(t), id)!);
        const done = new Set<string>();
        const model = body.paras.map(textOf);
        const fmt: Fmt = { ranges: undefined };
        const log: Record<string, unknown>[] = [];
        for (const c of cmds) {
          formatted = apply(body, c, done, model, ops, fmt, log, `${S1}#${id}`) || formatted;
          const next = applyBody(text0, body);
          indexXml(next);
          history.push({ part: S1, slide: 0, shapeId: id, before: t, after: next, selBefore: { p: 0, o: 0 }, selAfter: { p: 0, o: 0 }, kind: "other", at: 0 });
          t = next;
          await deck.put(S1, t);
          const saved = await deck.save();
          assert.deepEqual(await failures(orig, saved, t === text0 ? [] : [declaration(id, body, formatted, fmt)]), [], `${file} shape ${id} after ${JSON.stringify(c)}`);
          // Every other shape of the slide is byte for byte the original.
          const idx = indexXml(t);
          const sp = findShape(idx, id)!;
          const sp0 = findShape(idx0, id)!;
          assert.equal(t.slice(0, sp.start), text0.slice(0, sp0.start));
          assert.equal(t.slice(sp.end), text0.slice(sp0.end));
          // The oracle: the shape's paragraphs, read again from the saved slide, hold the model's texts.
          const ix = indexXml(await (await openPackage(saved)).readText(S1));
          const again = parseBody(ix, findShape(ix, id)!);
          assert.deepEqual(again.paras.map(textOf), model, `${file} shape ${id}: the text after ${JSON.stringify(c)} is not the expected one`);
        }
        // P1: undo every step gives the original part text and the original parts.
        while (history.canUndo) {
          const e = history.undo()!;
          await deck.put(e.part, e.before);
        }
        assert.equal(await deck.readText(S1), text0);
        assert.deepEqual(await deck.save(), base);
      }),
      { seed: SEED, numRuns: runs, endOnFailure: !process.env.OOXML_FC_SHRINK },
    );
  }
}

for (const file of FILES) {
  test(`properties: random PPTX text edit sequences on ${file} stay lossless and undo to the original bytes`, { timeout: 600_000 }, () => property(file, OPS, RUNS));
}

test("properties: review 13's seeded PPTX bug (Enter drops the first run after the caret) is found", { timeout: 600_000 }, async () => {
  const drops: Ops = {
    ...OPS,
    splitParagraph: (b, at) => {
      const r = splitParagraph(b, at);
      const tail = b.paras[r.p]!;
      const k = tail.items.findIndex((it) => it.kind === "r" && it.text);
      if (k >= 0) tail.items.splice(k, 1);
      return r;
    },
  };
  await assert.rejects(property(FILES[0]!, drops, RUNS), (e: Error) => /is not the expected one|L14/.test(String((e.cause as Error | undefined)?.message)));
});

test("properties: review 14's seeded PPTX bug T1 (a run format goes on to the paragraph's end) is found", { timeout: 600_000 }, async () => {
  // evidence/seed14.sh T1: format.ts `to = whole || k < b.p ? len : b.o` becomes `to = len`.
  const toEnd: Ops = { ...OPS, formatRuns: (b, x, y, f) => formatRuns(b, x, { p: y.p, o: paraLength(b.paras[y.p]!) }, f) };
  await assert.rejects(property(FILES[0]!, toEnd, Math.max(RUNS, 50)), (e: Error) => /outside the formatted selection|L6|L14/.test(String((e.cause as Error | undefined)?.message ?? e.message)));
});
