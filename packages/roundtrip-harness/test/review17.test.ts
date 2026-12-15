// The seventeenth independent review (docs/handover/r18.md; the review's evidence is outside the repo,
// ooxml-review-main-17/evidence).
//
// Review 17: the oracle did not follow what a real person does (a click on a DOCX page, Home, End, Up, Down, word moves,
// held keys, a pause before an undo, a PPTX table), and a give-up was a PASS. Read in place and skipped when missing,
// from this build's evidence (OOXML_R17_NEW, default ooxml-r18-evidence: the review's drive17.mjs, attack17.mjs,
// drive15.mjs and drive16k.mjs run against this repository, the seeded ones in scratch copies):
// - s17clean: the review's 26 real sessions on the clean build: no false alarm;
// - s17seed, s17k16, sessions17k: the same input on editors seeded with seed17k.diff and seed16k.diff: the listed
//   sessions FAIL (the seeded editor's save is not what the input asks for);
// - bad17 (attack17.json): the review's 43 bad saves FAIL, and the good saves next to them PASS;
// - sessions17: the 78 sessions of reviews 15 and 16, driven again: no false alarm.
import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import { openPackage } from "@ooxml-editor/opc-patch";
import { checkRoundtrip, parseEdit } from "../src/check.js";

const NEW = process.env.OOXML_R17_NEW ?? new URL("../../../../../ooxml-r18-evidence", import.meta.url).pathname;
const rd = (p: string) => new Uint8Array(fs.readFileSync(p));
interface Parts { added?: string[]; removed?: string[]; pasted?: string[]; copies?: [string, string][] }
interface Session { id: string; fmt: string; declared: string[]; parts?: Parts }

async function rows(orig: Uint8Array, bytes: Uint8Array, declared: string[], p: Parts = {}) {
  return checkRoundtrip(orig, bytes, { edits: declared.map(parseEdit), added: p.added ?? [], removed: p.removed ?? [], pasted: p.pasted, copies: p.copies, reopen: false, scratch: process.env.TMPDIR ?? "/tmp" });
}
const sessionsIn = (d: string): Session[] => (fs.existsSync(d) ? fs.readdirSync(d).filter((f) => f.endsWith(".json") && !/^drive/.test(f)).sort().map((f) => JSON.parse(fs.readFileSync(`${d}/${f}`, "utf8")) as Session).filter((s) => s.fmt) : []);
async function verdicts(d: string): Promise<Map<string, string[]>> {
  const out = new Map<string, string[]>();
  for (const s of sessionsIn(d)) out.set(s.id, (await rows(rd(`${d}/${s.id}.orig.${s.fmt}`), rd(`${d}/${s.id}.saved.${s.fmt}`), s.declared, s.parts)).filter((r) => r.status === "FAIL").map((r) => `${r.id}: ${r.detail.slice(0, 200)}`));
  return out;
}

for (const [name, sub, min] of [
  ["the review's 26 real sessions on this build", "s17clean", 26],
  ["the 78 sessions of reviews 15 and 16, driven again", "sessions17", 78],
] as const) {
  const d = `${NEW}/${sub}`, n = sessionsIn(d).length;
  test(`review 17: ${name} all PASS`, { skip: n ? false : `no sessions in ${d}`, timeout: 900_000 }, async () => {
    const v = await verdicts(d);
    assert.deepEqual([...v].filter(([, f]) => f.length).map(([id, f]) => `${id}: ${f[0]}`), []);
    assert.ok(v.size >= min, `${v.size} sessions`);
  });
}

// The sessions whose seeded editor saved something other than what the input asks for (attack17.json "seeded").
const SEEDED: [string, string[]][] = [
  ["s17seed", ["DC1-docx-click-type", "DC3-docx-click-enter-type", "DH1-docx-home-type", "DH4-docx-wordright-type", "DG3-docx-type-pause-type-undo", "DG5-docx-type-pause-type-undo-2s", "PG1-pptx-type-pause-type-undo", "PG2-pptx-type-pause2-type-undo"]],
  ["s17k16", ["DC2-docx-click-select-bold"]],
];
for (const [sub, ids] of SEEDED) {
  const d = `${NEW}/${sub}`;
  test(`review 17: the seeded editors' sessions in ${sub} FAIL`, { skip: sessionsIn(d).length ? false : `no sessions in ${d}`, timeout: 900_000 }, async () => {
    const v = await verdicts(d);
    assert.deepEqual(ids.filter((id) => !v.get(id)?.length), [], "seeded sessions that PASS");
  });
}

const have = fs.existsSync(`${NEW}/attack17.json`);
test("review 17: every bad save of attack17 FAILs and every good save next to one PASSes", { skip: have ? false : `no bad saves in ${NEW}`, timeout: 900_000 }, async () => {
  const j = JSON.parse(fs.readFileSync(`${NEW}/attack17.json`, "utf8")) as { bad: { id: string; from: string; got: string }[]; xlsx: { id: string; got: string }[] };
  const C = `${NEW}/s17clean`, B = `${NEW}/bad17`;
  const missed: string[] = [];
  let n = 0;
  for (const b of j.bad) {
    if (!fs.existsSync(`${C}/${b.from}.json`)) continue;
    const s = JSON.parse(fs.readFileSync(`${C}/${b.from}.json`, "utf8")) as Session;
    if (!fs.existsSync(`${B}/${b.id}.${s.fmt}`)) continue;
    n++;
    const f = (await rows(rd(`${C}/${b.from}.orig.${s.fmt}`), rd(`${B}/${b.id}.${s.fmt}`), s.declared, s.parts)).filter((r) => r.status === "FAIL");
    if (!f.length) missed.push(b.id);
  }
  for (const x of j.xlsx) if (/^XA\d/.test(x.id)) (n++, x.got !== "FAIL" && missed.push(x.id));
  assert.deepEqual(missed, [], "bad saves that PASS");
  assert.ok(n >= 39, `${n} bad saves`); // 32 B + 7 XA; the 9 seeded-editor saves are the test above
});

// r18: Home read with a layout taken after later typing ("> " is already drawn): the caret was on the paragraph's
// first line, so Home went to its start. A real session (a click, "r18 ", Home, "> ") recorded on this build.
const HERE = new URL("../../test/", import.meta.url).pathname;
const FIX17 = new URL("../../../opc-patch/test/fixtures/", import.meta.url).pathname;
test("r18: Home with a layout read after later typing is followed, a wrong save still fails", async () => {
  const orig = rd(`${FIX17}docx-001-type-scale.docx`);
  // The save that session made: the paragraph's text with "> " at its start and "r18 " where the click was.
  const pkg = await openPackage(orig);
  const xml = await pkg.readText("word/document.xml");
  const at = xml.indexOf("This paragraph is set in 9 point");
  assert.ok(at > 0);
  await pkg.editPart("word/document.xml", [{ start: at, end: at + 26, insert: "&gt; This paragraph is set in 9 r18" }]);
  const saved = await pkg.save();
  const declared = JSON.parse(fs.readFileSync(`${HERE}r18-home.declared.json`, "utf8")) as string[];
  const l14 = async (b: Uint8Array, d: string[]) => (await rows(orig, b, d)).find((r) => r.id.startsWith("L14"))!;
  const ok = await l14(saved, declared);
  assert.equal(ok.status, "PASS", ok.detail);
  assert.match(ok.detail, /0 paragraphs not followed/);
  // The same input against a save without the edit: the model's text is not in it.
  assert.equal((await l14(orig, declared)).status, "FAIL");
  // A drawn text the model's text is not a subsequence of (something was deleted later): Home is not followed.
  const log = declared[1]!;
  const cut = log.replace("%22%3E%20This%20paragraph", "%22%3E%20Tis%20paragraph");
  assert.notEqual(cut, log);
  const part = await l14(saved, [declared[0]!, cut]);
  assert.equal(part.status, "PARTIAL", part.detail);
});
