// The fifteenth independent review (docs/reviews/r15.md, docs/handover/r15.md).
//
// Two sets of files, read in place and skipped when missing:
// - the review's own (OOXML_R15_EVIDENCE, default ooxml-review-main-15/evidence): its 76 real editing sessions,
//   with the declarations the editor wrote then (no op log), all PASS: the three false-alarm classes (findings 1-3)
//   are gone without the oracle;
// - the same sessions driven again on this build (OOXML_R15_NEW, default ooxml-r17-evidence: the review's
//   drive15.mjs, check15.mjs and attack-x15b.mjs run against this repository, writing to sessions16/ and bad16/),
//   whose declarations carry the app shell's input log (review 16, finding 1; r17): every session PASSes, every bad
//   save FAILs (controls and attacks alike) and every good save next to one PASSes. The attacks the declaration
//   rules missed are FAILed by L14 expected-result (the oracle, reading the input log) or by the XLSX rules
//   (oracle-xlsx.ts).
import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import { checkRoundtrip, parseEdit } from "../src/check.js";

const OLD = process.env.OOXML_R15_EVIDENCE ?? new URL("../../../../../ooxml-review-main-15/evidence", import.meta.url).pathname;
const NEW = process.env.OOXML_R15_NEW ?? new URL("../../../../../ooxml-r17-evidence", import.meta.url).pathname;
/** The session and bad-save folders: the review's own names, and this build's (r17 evidence). */
const SUB = (dir: string) => (dir === OLD ? { ses: "sessions15", bad: "bad15" } : { ses: "sessions16", bad: "bad16" });
const rd = (p: string) => new Uint8Array(fs.readFileSync(p));
interface Parts { added?: string[]; removed?: string[]; pasted?: string[]; copies?: [string, string][] }
interface Session { id: string; fmt: string; declared: string[]; parts?: Parts }

async function fails(orig: Uint8Array, bytes: Uint8Array, declared: string[], p: Parts = {}): Promise<string[]> {
  const rows = await checkRoundtrip(orig, bytes, { edits: declared.map(parseEdit), added: p.added ?? [], removed: p.removed ?? [], pasted: p.pasted, copies: p.copies, reopen: false, scratch: process.env.TMPDIR ?? "/tmp" });
  return rows.filter((r) => r.status === "FAIL").map((r) => `${r.id}: ${r.detail.slice(0, 200)}`);
}
const sessionsIn = (dir: string): Session[] => {
  const d = `${dir}/${SUB(dir).ses}`;
  return fs.existsSync(d) ? fs.readdirSync(d).filter((f) => f.endsWith(".json")).sort().map((f) => JSON.parse(fs.readFileSync(`${d}/${f}`, "utf8")) as Session) : [];
};

for (const [name, dir] of [["the review's", OLD], ["this build's", NEW]] as const) {
  const ses = sessionsIn(dir);
  test(`review 15: ${name} real editing sessions all PASS (findings 1-3: no false alarm)`, { skip: ses.length ? false : `no sessions in ${dir}`, timeout: 900_000 }, async () => {
    const bad: string[] = [];
    for (const s of ses) {
      const d = `${dir}/${SUB(dir).ses}`;
      const f = await fails(rd(`${d}/${s.id}.orig.${s.fmt}`), rd(`${d}/${s.id}.saved.${s.fmt}`), s.declared, s.parts);
      if (f.length) bad.push(`${s.id}: ${f[0]}`);
    }
    assert.deepEqual(bad, []);
    assert.ok(ses.length >= 76, `${ses.length} sessions`);
  });
}

const newBad = fs.existsSync(`${NEW}/check15.json`) && fs.existsSync(`${NEW}/attack-x15b.json`);
test("review 15: on this build's sessions every bad save FAILs and every good save next to one PASSes", { skip: newBad ? false : `no bad saves in ${NEW}`, timeout: 900_000 }, async () => {
  const { ses: S, bad: B } = SUB(NEW);
  const load = (id: string) => JSON.parse(fs.readFileSync(`${NEW}/${S}/${id}.json`, "utf8")) as Session;
  const missed: string[] = [], goods: string[] = [];
  let n = 0;
  for (const b of (JSON.parse(fs.readFileSync(`${NEW}/check15.json`, "utf8")) as { bad: { id: string; from: string }[] }).bad) {
    // A7's good save was the review's false alarm (finding 1); the review set it aside. It is kept: it must FAIL too.
    const s = load(b.from), base = `${NEW}/${B}/${b.id}`;
    if (!fs.existsSync(`${base}.${s.fmt}`)) continue;
    const own = fs.existsSync(`${base}.orig.${s.fmt}`);
    const orig = own ? rd(`${base}.orig.${s.fmt}`) : rd(`${NEW}/${S}/${b.from}.orig.${s.fmt}`);
    n++;
    if (!(await fails(orig, rd(`${base}.${s.fmt}`), s.declared, s.parts)).length) missed.push(b.id);
    if (own) {
      const g = await fails(orig, rd(`${base}.good.${s.fmt}`), s.declared, s.parts);
      if (g.length) goods.push(`${b.id}: ${g[0]}`);
    }
  }
  for (const b of JSON.parse(fs.readFileSync(`${NEW}/attack-x15b.json`, "utf8")) as { id: string; declared?: string[]; added?: string[] }[]) {
    if (!b.declared || !fs.existsSync(`${NEW}/${B}/${b.id}.xlsx`)) continue;
    const orig = rd(`${NEW}/${B}/${b.id}.orig.xlsx`);
    n++;
    if (!(await fails(orig, rd(`${NEW}/${B}/${b.id}.xlsx`), b.declared, { added: b.added })).length) missed.push(b.id);
    const g = await fails(orig, rd(`${NEW}/${B}/${b.id}.good.xlsx`), b.declared, { added: b.added });
    if (g.length) goods.push(`${b.id}: ${g[0]}`);
  }
  assert.deepEqual(missed, [], "bad saves that PASS");
  assert.deepEqual(goods, [], "good saves that FAIL");
  assert.ok(n >= 56, `${n} bad saves`);
});
