// The package-level property tests every format shares (docs/stories/properties.md): one test per
// rule and format, each over at least 200 random edit sequences from that format's driver.
//
//   registerPackageProps("pptx", { sequence, run, todo })
//   run(file, cmds) -> { orig, save(), undoAll(), redoAll(), added?() }
import { test, mock } from "node:test";
import assert from "node:assert/strict";
import fc from "fast-check";
import { openPackage } from "../dist/src/index.js";
import * as inv from "./invariants.mjs";

export const SEED = Number(process.env.OOXML_FC_SEED ?? 20261214);
// OOXML_FC_QUICK=<n>: only n sequences, to debug a test (never below 200 in a real run).
export const RUNS = process.env.OOXML_FC_QUICK ? Number(process.env.OOXML_FC_QUICK) : Math.max(200, Number(process.env.OOXML_FC_RUNS ?? 200));
export const opts = { seed: SEED, numRuns: RUNS, endOnFailure: !process.env.OOXML_FC_SHRINK };
export const bytesEq = (a, b) => a.length === b.length && a.every((x, i) => x === b[i]);

/** A property test: `check(run result, file, cmds)` throws when the rule breaks. `todo`: a known bug. */
export function prop(name, arb, run, check, todo) {
  test(name, { timeout: 1_800_000, todo }, () =>
    fc.assert(
      fc.asyncProperty(arb, async ({ file, cmds }) => {
        const r = await run(file, cmds);
        try {
          await check(r, file, cmds);
        } finally {
          await r.dispose?.();
        }
      }),
      opts,
    ),
  );
}

/** Problems the saved package has that the original did not ("no new problem"). */
export async function fresh(rule, orig, saved) {
  const o = await rule(await inv.load(orig));
  const s = await rule(await inv.load(saved));
  return s.filter((x) => !o.includes(x));
}

const bases = new Map();
async function baseOf(orig) {
  const k = orig;
  if (!bases.has(k)) bases.set(k, await (await openPackage(orig)).save());
  return bases.get(k);
}

export function registerPackageProps(fmt, { sequence, run, todo = {} }) {
  // Names are written out (`PR-xx ${fmt}: …`) so scripts/check-stories.mjs finds each test by its name.
  const P = (name, check) => prop(name, sequence, run, check, todo[name.split(" ")[0]]);
  P(`PR-01 ${fmt}: undo every step gives the original package bytes`, async (r) => {
    await r.undoAll();
    // The original bytes (XLSX: the session keeps them), or the original saved with no edit (PPTX, DOCX).
    const b = await r.save();
    assert.ok(bytesEq(b, r.orig) || bytesEq(b, await baseOf(r.orig)), "undo all differs from the original");
  });
  P(`PR-14 ${fmt}: redo every undone step gives the parts of the save before the undo`, async (r) => {
    await r.redoAll();
    const before = await inv.load(await r.save());
    await r.undoAll();
    await r.redoAll();
    assert.deepEqual(await inv.changedParts(before, await inv.load(await r.save())), []);
  });
  P(`PR-02 ${fmt}: a part whose bytes did not change keeps its ZIP entry (method, size, CRC)`, async (r) => {
    const o = await inv.load(r.orig), s = await inv.load(await r.save());
    const changed = new Set(await inv.changedParts(o, s));
    assert.deepEqual(inv.entriesKept(o, s, o.names.filter((n) => !changed.has(n))), []);
  });
  P(`PR-05 ${fmt}: our saved file opened and saved again gives the same bytes`, async (r) => {
    // After undo to the start XLSX holds the original file itself, which is not our output: save it once first.
    let a = await r.save();
    if (bytesEq(a, r.orig)) a = await (await openPackage(a)).save();
    assert.ok(bytesEq(await (await openPackage(a)).save(), a));
  });
  P(`PR-29 ${fmt}: saving twice without an edit gives the same bytes, also a second later`, async (r) => {
    // The clock moves 2.1 s between the saves (ZIP times count in 2 s steps): a mocked Date, no sleep.
    mock.timers.enable({ apis: ["Date"], now: Date.UTC(2026, 0, 1, 12) });
    try {
      const a = await r.save();
      mock.timers.tick(2100);
      assert.ok(bytesEq(a, await r.save()), "the two saves differ");
    } finally {
      mock.timers.reset();
    }
  });
  const rule = (name, f) => P(name, async (r) => assert.deepEqual(await fresh(f, r.orig, await r.save()), []));
  rule(`PR-06 ${fmt}: every XML part stays well-formed`, inv.wellFormed);
  rule(`PR-09 ${fmt}: every internal relationship resolves to a part`, inv.relationshipsResolve);
  rule(`PR-15 ${fmt}: relationship Ids are unique in each relationships part`, inv.relationshipIdsUnique);
  rule(`PR-16 ${fmt}: every part has a content type`, inv.contentTypes);
  rule(`PR-17 ${fmt}: every content-type Override names a part in the package`, inv.overridesExist);
  rule(`PR-18 ${fmt}: part names are unique ignoring case`, inv.partNames);
  rule(`PR-19 ${fmt}: every r:id in a part names one of its relationships`, inv.referencesHaveRelationships);
  rule(`PR-24 ${fmt}: no edit cuts a character in half (no lone UTF-16 surrogate)`, inv.noLoneSurrogates);
}
