// The sixteenth independent review (docs/reviews/r16.md, docs/handover/r17.md).
//
// Review 16, finding 1: the oracle (L14) read an op log the editor wrote, so an editor-layer bug that also moved the
// log (evidence/seed16k.diff: K13 DOCX bold writes nothing, K14 PPTX getSelection one left) passed. In r17 the app
// shell's input recorder logs what the person did, and the oracle reads that. Three sets of files, read in place and
// skipped when missing:
// - the review's own (OOXML_R16_EVIDENCE, default ooxml-review-main-16/evidence): its 78 sessions and the 7 sessions
//   driven with the editor-layer seeds, with the declarations the editor wrote then; they carry no input log, so
//   the oracle has nothing to compare and they PASS (no false alarm from the new rules);
// - this build's (OOXML_R16_NEW, default ooxml-r17-evidence): the review's drive15.mjs sessions driven again
//   (sessions16/), all PASS; the review's bad saves (attack16.mjs, attack16x.mjs: 56, of which the review found 26
//   PASSing) all FAIL and every good save next to one PASSes;
// - SD1 and SP3 driven again with seed16k.diff in a scratch copy (sessions16k/, drive16k.mjs): both FAIL L14.
import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import { checkRoundtrip, parseEdit } from "../src/check.js";

const OLD = process.env.OOXML_R16_EVIDENCE ?? new URL("../../../../../ooxml-review-main-16/evidence", import.meta.url).pathname;
const NEW = process.env.OOXML_R16_NEW ?? new URL("../../../../../ooxml-r17-evidence", import.meta.url).pathname;
const rd = (p: string) => new Uint8Array(fs.readFileSync(p));
interface Parts { added?: string[]; removed?: string[]; pasted?: string[]; copies?: [string, string][] }
interface Session { id: string; fmt: string; declared: string[]; parts?: Parts }

async function fails(orig: Uint8Array, bytes: Uint8Array, declared: string[], p: Parts = {}): Promise<string[]> {
  const rows = await checkRoundtrip(orig, bytes, { edits: declared.map(parseEdit), added: p.added ?? [], removed: p.removed ?? [], pasted: p.pasted, copies: p.copies, reopen: false, scratch: process.env.TMPDIR ?? "/tmp" });
  return rows.filter((r) => r.status === "FAIL").map((r) => `${r.id}: ${r.detail.slice(0, 200)}`);
}
const sessionsIn = (d: string): Session[] => (fs.existsSync(d) ? fs.readdirSync(d).filter((f) => f.endsWith(".json")).sort().map((f) => JSON.parse(fs.readFileSync(`${d}/${f}`, "utf8")) as Session) : []);
async function verdicts(d: string): Promise<Map<string, string[]>> {
  const out = new Map<string, string[]>();
  for (const s of sessionsIn(d)) out.set(s.id, await fails(rd(`${d}/${s.id}.orig.${s.fmt}`), rd(`${d}/${s.id}.saved.${s.fmt}`), s.declared, s.parts));
  return out;
}

for (const [name, d, min] of [
  ["the review's sessions", `${OLD}/sessions16`, 78],
  ["the review's editor-seeded sessions (no input log)", `${OLD}/sessions16k`, 7],
  ["this build's sessions", `${NEW}/sessions16`, 78],
] as const) {
  const n = sessionsIn(d).length;
  test(`review 16: ${name} all PASS`, { skip: n ? false : `no sessions in ${d}`, timeout: 900_000 }, async () => {
    const v = await verdicts(d);
    assert.deepEqual([...v].filter(([, f]) => f.length).map(([id, f]) => `${id}: ${f[0]}`), []);
    assert.ok(v.size >= min, `${v.size} sessions`);
  });
}

const seeded = `${NEW}/sessions16k`;
test("review 16, finding 1: SD1 and SP3 driven with the editor-layer seeds (seed16k.diff) FAIL L14", { skip: sessionsIn(seeded).length ? false : `no sessions in ${seeded}`, timeout: 900_000 }, async () => {
  const v = await verdicts(seeded);
  for (const id of ["SD1-docx-format-then-enter", "SP3-pptx-format-then-type-before"]) assert.match(v.get(id)?.join("\n") ?? "missing", /^L14 /m, id);
});

const have = fs.existsSync(`${NEW}/attack16.json`) && fs.existsSync(`${NEW}/attack16x.json`);
test("review 16: every bad save of attack16 and attack16x FAILs and every good save next to one PASSes", { skip: have ? false : `no bad saves in ${NEW}`, timeout: 900_000 }, async () => {
  const load = (id: string) => JSON.parse(fs.readFileSync(`${NEW}/sessions16/${id}.json`, "utf8")) as Session;
  const missed: string[] = [], goods: string[] = [];
  let n = 0;
  for (const b of (JSON.parse(fs.readFileSync(`${NEW}/attack16.json`, "utf8")) as { bad: { id: string; from: string; declared?: string[] }[] }).bad) {
    const s = load(b.from), base = `${NEW}/bad16/${b.id}`;
    if (!fs.existsSync(`${base}.${s.fmt}`)) continue;
    const own = fs.existsSync(`${base}.orig.${s.fmt}`);
    const orig = own ? rd(`${base}.orig.${s.fmt}`) : rd(`${NEW}/sessions16/${b.from}.orig.${s.fmt}`);
    const declared = b.declared ?? s.declared;
    n++;
    if (!(await fails(orig, rd(`${base}.${s.fmt}`), declared, s.parts)).length) missed.push(b.id);
    if (own) {
      const g = await fails(orig, rd(`${base}.good.${s.fmt}`), declared, s.parts);
      if (g.length) goods.push(`${b.id}: ${g[0]}`);
    }
  }
  for (const b of JSON.parse(fs.readFileSync(`${NEW}/attack16x.json`, "utf8")) as { id: string; declared?: string[]; added?: string[] }[]) {
    if (!b.declared || !fs.existsSync(`${NEW}/bad16/${b.id}.xlsx`)) continue;
    const orig = rd(`${NEW}/bad16/${b.id}.orig.xlsx`);
    n++;
    if (!(await fails(orig, rd(`${NEW}/bad16/${b.id}.xlsx`), b.declared, { added: b.added })).length) missed.push(b.id);
    const g = await fails(orig, rd(`${NEW}/bad16/${b.id}.good.xlsx`), b.declared, { added: b.added });
    if (g.length) goods.push(`${b.id}: ${g[0]}`);
  }
  assert.deepEqual(missed, [], "bad saves that PASS");
  assert.deepEqual(goods, [], "good saves that FAIL");
  assert.ok(n >= 56, `${n} bad saves`);
});
