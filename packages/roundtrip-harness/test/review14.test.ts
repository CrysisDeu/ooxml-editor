// The fourteenth independent review (docs/reviews/r14.md, docs/handover/r14.md).
//
// The review's own files (evidence/bad14 and fa14, read in place, skipped when missing, OOXML_R14_EVIDENCE): each of
// the 44 bad saves FAILs without LibreOffice or the viewer, every good save next to it PASSes, and the false alarm
// FA8 (edit a slide, then duplicate it) PASSes. FA1-FA7 run through the real XLSX session in xlsx-editor's
// review14.test.ts.
import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import { openPackage } from "@ooxml-editor/opc-patch";
import { checkRoundtrip, parseEdit } from "../src/check.js";

const E = process.env.OOXML_R14_EVIDENCE ?? new URL("../../../../../ooxml-review-main-14/evidence", import.meta.url).pathname;
const here = fs.existsSync(`${E}/bad14`);
const skip = here ? false : "review 14 evidence not found (OOXML_R14_EVIDENCE)";
const rd = (p: string) => new Uint8Array(fs.readFileSync(p));

interface Case { id: string; declared?: string[] | null; parts?: { added?: string[]; removed?: string[]; copies?: [string, string][] }; added?: string[] }
const files = ["attack-p14.json", "attack-x14.json", "attack-d14.json"];
/** The review's controls: D7g is a good save with no bad one. */
const CONTROL = new Set(["D7g-docx-footnote-good-control"]);
/** ... and the bad saves whose ".good" file is a save under another declaration (the review used D7g instead). */
const GOOD_IS_CONTROL = new Set(["D7-docx-two-footnotes-one-id"]);
const cases: Case[] = here ? files.flatMap((f) => JSON.parse(fs.readFileSync(`${E}/${f}`, "utf8")) as Case[]).filter((c) => c.declared?.length && !CONTROL.has(c.id)) : [];
const ext = (id: string) => (id.includes("-pptx-") ? "pptx" : id.includes("-xlsx-") ? "xlsx" : "docx");

/**
 * Declarations the editors write since review 14 where the review recorded the older form:
 * - a format then typing in the same paragraph keeps its selection, moved by the typing (finding 3): P3 bolded
 *   "Subtitle" (0-8) and typed Z before it, so 0-9; D2 sized "This " (0-5) and typed X before it, so 0-6;
 * - a duplicate carries the source's edits and its own (finding 4): P8 typed into the copy's title (shape 2);
 * - a new note declares its cell, author and text (finding 5).
 */
const note = (ref: string, author: string, text: string) => `note:${ref}/${encodeURIComponent(author)}/${encodeURIComponent(text)}`;
const OVERRIDE: Record<string, (d: string) => string> = {
  "P3-pptx-fmt-then-type-spills-whole-paragraph": (d) => d.replace("fmt@0.0-0.8", "fmt@0.0-0.9"),
  "D2-docx-size-then-type-sizes-paragraph": (d) => d.replace("rp:sz:p:6}", "rp:sz:p:6@0-6}"),
  "X1-xlsx-new-note-text-differs": (d) => d.replace("{legacyDrawing}", `{legacyDrawing,${note("H5", "Ann", "check the 2026 totals")}}`),
  "X2-xlsx-new-note-author-differs": (d) => d.replace("{legacyDrawing}", `{legacyDrawing,${note("H5", "Ann", "check the 2026 totals")}}`),
  "X3-xlsx-new-note-on-other-cell": (d) => d.replace("{legacyDrawing}", `{legacyDrawing,${note("H5", "Ann", "check the 2026 totals")}}`),
};
const EXTRA: Record<string, string[]> = {
  "P8-pptx-duplicate-then-type-copy-loses-shape": ["ppt/slides/slide3.xml#p:spTree{shape:2/txBody,shape:2/p:0}"],
};
const declaredOf = (c: Case) => [...c.declared!.map((d) => (OVERRIDE[c.id] ? OVERRIDE[c.id]!(ext(c.id) === "xlsx" ? d.replace(/\{\}$/, "+") : d) : ext(c.id) === "xlsx" ? d.replace(/\{\}$/, "+") : d)), ...(EXTRA[c.id] ?? [])];

async function partsOf(c: Case, o: Uint8Array, ref: Uint8Array) {
  if (c.parts?.added || c.added) {
    const copies = c.parts?.copies ?? [];
    // P8: the review dropped the edited copy from the copies; the editor keeps it declared a copy.
    const all = EXTRA[c.id] ? [...copies, ["ppt/slides/slide3.xml", "ppt/slides/slide1.xml"] as [string, string]] : copies;
    return { added: c.parts?.added ?? c.added ?? [], removed: c.parts?.removed ?? [], copies: all };
  }
  const on = new Set((await openPackage(o)).entries.map((e) => e.name)), sn = (await openPackage(ref)).entries.map((e) => e.name);
  return { added: sn.filter((x) => !on.has(x)), removed: [...on].filter((x) => !sn.includes(x)), copies: [] };
}
async function verdict(c: Case, which: "bad" | "good"): Promise<string[] | null> {
  const x = ext(c.id), b = `${E}/bad14/${c.id}`;
  const o = rd(`${b}.orig.${x}`), good = fs.existsSync(`${b}.good.${x}`) ? rd(`${b}.good.${x}`) : null;
  const s = which === "bad" ? rd(`${b}.${x}`) : good;
  if (!s) return null;
  const rows = await checkRoundtrip(o, s, { edits: declaredOf(c).map(parseEdit), ...(await partsOf(c, o, good ?? s)), reopen: false });
  return rows.filter((r) => r.status === "FAIL").map((r) => `${r.id}: ${r.detail.slice(0, 300)}`);
}

test("review 14: the evidence has the 44 bad saves", { skip }, () => {
  assert.equal(cases.length, 44, cases.map((c) => c.id).join(" "));
});
for (const c of cases) {
  test(`review 14 ${c.id}: the bad save FAILs, the good save PASSes`, { skip }, async () => {
    const bad = await verdict(c, "bad");
    assert.ok(bad!.length, `${c.id}: the bad save passed`);
    const good = await verdict(c, "good");
    if (good && !GOOD_IS_CONTROL.has(c.id)) assert.deepEqual(good, [], `${c.id}: the good save failed`);
  });
}

test("review 14 FA8 (false alarm): type in slide 1, then duplicate it: PASSes with the copy carrying the edit's keys", { skip }, async () => {
  const f = JSON.parse(fs.readFileSync(`${E}/fa14b.json`, "utf8")) as { declared: string[]; copies: [string, string][] };
  const o = rd(`${E}/fa14/FA8-pptx-edit-then-duplicate.orig.pptx`), s = rd(`${E}/fa14/FA8-pptx-edit-then-duplicate.saved.pptx`);
  const on = new Set((await openPackage(o)).entries.map((e) => e.name)), sn = (await openPackage(s)).entries.map((e) => e.name);
  const edits = [...f.declared, "ppt/slides/slide3.xml#p:spTree{shape:2/txBody,shape:2/p:0}"].map(parseEdit);
  const rows = await checkRoundtrip(o, s, { edits, added: sn.filter((x) => !on.has(x)), removed: [], copies: f.copies, reopen: false });
  assert.deepEqual(rows.filter((r) => r.status === "FAIL").map((r) => `${r.id}: ${r.detail.slice(0, 300)}`), []);
  // ... and without the copy's keys it still FAILs (the copy is not its original source).
  const bare = await checkRoundtrip(o, s, { edits: f.declared.map(parseEdit), added: sn.filter((x) => !on.has(x)), removed: [], copies: f.copies, reopen: false });
  assert.ok(bare.some((r) => r.status === "FAIL"));
});
