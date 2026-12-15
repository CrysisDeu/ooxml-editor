// The thirteenth independent review (docs/reviews/r13.md, docs/handover/r13.md).
//
// The review's own files (evidence/bad13, read in place, skipped when missing, OOXML_R13_EVIDENCE):
// each of the 42 bad saves is a save of the same shape as a declared operation, with the editor's own
// declaration, that does something the operation did not do. Every one must FAIL without LibreOffice
// or the viewer (reopen off), and every good save next to it must PASS.
import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import { openPackage } from "@ooxml-editor/opc-patch";
import { checkRoundtrip, parseEdit } from "../src/check.js";

const E = process.env.OOXML_R13_EVIDENCE ?? new URL("../../../../../ooxml-review-main-13/evidence", import.meta.url).pathname;
const here = fs.existsSync(`${E}/bad13`);
const skip = here ? false : "review 13 evidence not found (OOXML_R13_EVIDENCE)";
const rd = (p: string) => new Uint8Array(fs.readFileSync(p));

interface Case { id: string; declared?: string[] | null; parts?: { added?: string[]; removed?: string[] }; added?: string[] }
const files = ["attack-f1.json", "attack-f2.json", "attack-f2-af.json", "attack-f3.json"];
const cases: Case[] = here ? files.flatMap((f) => JSON.parse(fs.readFileSync(`${E}/${f}`, "utf8")) as Case[]).filter((c) => c.declared?.length) : [];
/** The review's controls: a "good" save checked under another declaration, where FAIL is right. */
const CONTROL = new Set(["X11-docx-link-without-relationship", "X17-docx-png-typed-svg"]);
const ext = (id: string) => (id.includes("-pptx-") ? "pptx" : id.includes("-xlsx-") ? "xlsx" : "docx");

/**
 * Declarations the editor writes since review 13 where the review recorded the older form: Duplicate
 * Slide declares its copies (finding 3; pptx-editor declaredParts().copies, pinned by the pptx-editor test).
 */
const COPIES: Record<string, [string, string][]> = {
  "Q7-pptx-duplicate-loses-a-shape": [["ppt/slides/slide2.xml", "ppt/slides/slide1.xml"]],
  "Q7b-pptx-duplicate-text-changed": [["ppt/slides/slide2.xml", "ppt/slides/slide1.xml"]],
  "Q10-pptx-added-slide-not-in-list": [["ppt/slides/slide2.xml", "ppt/slides/slide1.xml"]],
};
/** ... and a slide operation declares the order its model holds (finding 4): Q5 moved slide 1 (rId2) to the end. */
/** ... and a character format names its selection (finding 1): X3 sized "This ", characters 0-5 of paragraph 6. */
const DECLARED: Record<string, string[]> = { "X3-docx-size-whole-paragraph": ["word/document.xml#w:body{rp:sz:p:6@0-5}"] };
const ORDER: Record<string, string> = { "Q5-pptx-slide-moved-to-wrong-place": "order:rId4 rId5 rId2" };
/** The declaration: the review wrote an XLSX append-only edit (`element+`) as `element{}`. */
const declaredOf = (c: Case) => (DECLARED[c.id] ?? c.declared!).map((d) => (ext(c.id) === "xlsx" ? d.replace(/\{\}$/, "+") : ORDER[c.id] && d.startsWith("ppt/presentation.xml#") ? d.replace(/\}$/, `,${ORDER[c.id]}}`) : d));
/** The parts the operation adds or removes: the review's record, else what the good (editor's) save adds. */
async function partsOf(c: Case, o: Uint8Array, ref: Uint8Array) {
  if (c.parts?.added || c.added) return { added: c.parts?.added ?? c.added ?? [], removed: c.parts?.removed ?? [] };
  const on = new Set((await openPackage(o)).entries.map((e) => e.name)), sn = (await openPackage(ref)).entries.map((e) => e.name);
  return { added: sn.filter((x) => !on.has(x)), removed: [...on].filter((x) => !sn.includes(x)) };
}
export async function verdict(c: Case, which: "bad" | "good"): Promise<string[] | null> {
  const x = ext(c.id), b = `${E}/bad13/${c.id}`;
  const o = rd(`${b}.orig.${x}`), good = fs.existsSync(`${b}.good.${x}`) ? rd(`${b}.good.${x}`) : null;
  const s = which === "bad" ? rd(`${b}.${x}`) : good;
  if (!s) return null;
  const rows = await checkRoundtrip(o, s, { edits: declaredOf(c).map(parseEdit), ...(await partsOf(c, o, good ?? s)), copies: COPIES[c.id], reopen: false });
  return rows.filter((r) => r.status === "FAIL").map((r) => `${r.id}: ${r.detail.slice(0, 300)}`);
}

test("review 13: the evidence has the 42 bad saves", { skip }, () => {
  assert.equal(cases.length, 42, cases.map((c) => c.id).join(" "));
});
for (const c of cases) {
  test(`review 13 ${c.id}: the bad save FAILs, the good save PASSes`, { skip }, async () => {
    const bad = await verdict(c, "bad");
    assert.ok(bad!.length, `${c.id}: the bad save passed`);
    const good = await verdict(c, "good");
    if (good && !CONTROL.has(c.id)) assert.deepEqual(good, [], `${c.id}: the good save failed`);
  });
}

// Finding 13: an added image's content type is the format of its bytes (file-type reads the signature).
test("review 13 finding 13: a PNG typed image/x-made-up or image/svg+xml FAILs; typed image/png it passes", async () => {
  const { mediaTypeProblems } = await import("../src/added.js");
  // A 1x1 PNG (signature, IHDR, IDAT, IEND), built here.
  const { deflateSync, crc32 } = await import("node:zlib");
  const chunk = (type: string, data: Buffer) => {
    const len = Buffer.alloc(4), crc = Buffer.alloc(4), td = Buffer.concat([Buffer.from(type), data]);
    len.writeUInt32BE(data.length);
    crc.writeUInt32BE(crc32(td));
    return Buffer.concat([len, td, crc]);
  };
  const ihdr = Buffer.from([0, 0, 0, 1, 0, 0, 0, 1, 8, 2, 0, 0, 0]);
  const png = new Uint8Array(Buffer.concat([Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]), chunk("IHDR", ihdr), chunk("IDAT", deflateSync(Buffer.from([0, 255, 0, 0]))), chunk("IEND", Buffer.alloc(0))]));
  const svg = new TextEncoder().encode('<?xml version="1.0"?><svg xmlns="http://www.w3.org/2000/svg"/>');
  const run = (ct: string, bytes: Uint8Array) => mediaTypeProblems(["word/media/x"], new Map([["word/media/x", ct]]), async () => bytes);
  assert.equal((await run("image/png", png)).length, 0);
  assert.equal((await run("image/svg+xml", svg)).length, 0);
  assert.equal((await run("image/x-made-up", png)).length, 1);
  assert.equal((await run("image/svg+xml", png)).length, 1);
  assert.equal((await run("image/jpeg", svg)).length, 1);
});

// Finding 1, PPTX: `fmt@<selection>` lets run properties change on those characters only.
test("review 13 finding 1: a PPTX run format declared on a selection FAILs when it reaches other characters", { skip }, async () => {
  const c = cases.find((x) => x.id === "Q1-pptx-fmt-sizes-other-paragraphs")!;
  const b = `${E}/bad13/${c.id}`;
  const o = rd(`${b}.orig.pptx`), good = rd(`${b}.good.pptx`);
  const run = async (range: string) => {
    const rows = await checkRoundtrip(o, good, { edits: [parseEdit(`ppt/slides/slide1.xml#p:spTree{shape:4/txBody,shape:4/fmt@${range},shape:4/p:0}`)], reopen: false });
    return rows.filter((r) => r.status === "FAIL").map((r) => `${r.id}: ${r.detail.slice(0, 200)}`);
  };
  assert.deepEqual(await run(`0.0-0.${Number.MAX_SAFE_INTEGER}`), [], "the whole paragraph was sized");
  assert.match((await run("0.0-0.1")).join(" "), /outside the formatted selection/);
});
