// The eighth independent review (docs/reviews/r8.md).
//
// Self-contained (repo fixtures): finding 15 (DOCX rules read WordprocessingML under
// any prefix: an ns0: document's honest save passes, a bad one FAILs) and finding 6
// (a trailing space written as a character reference still needs xml:space).
//
// On the review's own files (evidence/bad8, evidence/fa8, read in place from the
// review folder; skipped when it is missing, OOXML_R8_EVIDENCE):
// - bad8: every bad save FAILs and every good save PASSes; the probes' editor saves PASS;
// - fa8: the false-alarm saves PASS with their declarations (the L9/L10 ones with the
//   viewer when OOXML_CHROMIUM is set); the a16 editor's RP047 save (finding 12) FAILs.
import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import { openPackage, type TextEdit } from "@ooxml-editor/opc-patch";
import { checkRoundtrip, parseEdit } from "../src/check.js";
import { openViewer, type Viewer } from "../src/viewer.js";

const FX = new URL("../../../opc-patch/test/fixtures/", import.meta.url).pathname;
const rd = (p: string) => new Uint8Array(fs.readFileSync(p));

async function fails(o: Uint8Array, s: Uint8Array, declared: string[], viewer?: Viewer): Promise<string[]> {
  const on = new Set((await openPackage(o)).entries.map((e) => e.name)), sn = (await openPackage(s)).entries.map((e) => e.name);
  const rows = await checkRoundtrip(o, s, {
    edits: declared.map(parseEdit), added: sn.filter((x) => !on.has(x)), removed: [...on].filter((x) => !sn.includes(x)),
    reopen: !!viewer, viewer, scratch: viewer ? fs.mkdtempSync((process.env.TMPDIR ?? "/tmp") + "/r8-") : undefined,
  });
  return rows.filter((r) => r.status === "FAIL").map((r) => `${r.id}: ${r.detail.slice(0, 300)}`);
}
async function rewrite(bytes: Uint8Array, part: string, fn: (t: string) => string): Promise<Uint8Array> {
  const pkg = await openPackage(bytes);
  const t = await pkg.readText(part);
  await pkg.editPart(part, [{ start: 0, end: t.length, insert: fn(t) }] as TextEdit[]);
  return pkg.save();
}
const DOC = "word/document.xml";
const paraOf = (t: string, text: string) => [...t.matchAll(/<w:p[ >]/g)].findIndex((m) => t.indexOf(text, m.index) >= 0 && t.indexOf(text, m.index) < t.indexOf("</w:p>", m.index));

test("review 8 finding 15: an ns0:-prefixed document's honest save passes, an undeclared change FAILs", async () => {
  const base = rd(FX + "docx-001-type-scale.docx");
  const t0 = await (await openPackage(base)).readText(DOC);
  const n = paraOf(t0, "Twenty-four point"), m = paraOf(t0, "Title: 24 pt type");
  const ns0 = (t: string) => t.replace(/(<\/?)w:/g, "$1ns0:").replace(/(\s)w:(?=[\w.-]+\s*=)/g, "$1ns0:").replace(/xmlns:w=/, "xmlns:ns0=");
  const o = await rewrite(base, DOC, ns0);
  const decl = [`${DOC}#w:body{p:${n}}`];
  assert.deepEqual(await fails(o, await rewrite(o, DOC, (t) => t.replace("Twenty-four point", "Twenty-four pointX")), decl), []);
  const f = await fails(o, await rewrite(o, DOC, (t) => t.replace("Twenty-four point", "Twenty-four pointX").replace("Title: 24 pt type", "Title: 25 pt type")), decl);
  assert.ok(f.some((x) => /^L11 /.test(x)) && m !== n, f.join("\n"));
});

test("review 8 finding 6: a trailing space written &#x20; needs xml:space too", async () => {
  const o = rd(FX + "docx-001-type-scale.docx");
  const t0 = await (await openPackage(o)).readText(DOC);
  const decl = [`${DOC}#w:body{p:${paraOf(t0, "Twenty-four point")}}`];
  const f = await fails(o, await rewrite(o, DOC, (t) => t.replace("<w:t>Twenty-four point</w:t>", "<w:t>Twenty-four point X&#x20;</w:t>")), decl);
  assert.ok(f.some((x) => /xml:space="preserve"/.test(x)), f.join("\n"));
});

const E = process.env.OOXML_R8_EVIDENCE ?? new URL("../../../../../ooxml-review-main-8/evidence", import.meta.url).pathname;
const here = fs.existsSync(`${E}/bad8`) && fs.existsSync(`${E}/fa8`);
const skip = here ? false : "review 8 evidence not found (OOXML_R8_EVIDENCE)";

interface Case { id: string; expect: string; declared?: string[] }
const cases: Case[] = here ? (JSON.parse(fs.readFileSync(`${E}/new-bad-8-all.json`, "utf8")) as Case[]).filter((c) => c.declared?.length) : [];
const ext = (c: Case) => (/^(docx|pptx|xlsx)$/.test(c.id.split("-")[1]!) ? c.id.split("-")[1]! : "docx");
for (const c of cases) {
  const probe = c.expect === "probe";
  test(`review 8 ${probe ? "probe (the editor's save) passes" : "bad save FAILs, the good save passes"}: ${c.id}`, { skip }, async () => {
    const f = ext(c);
    const base = fs.existsSync(`${E}/bad8/${c.id}.orig.${f}`) ? c.id : c.id.replace(/-(Backspace|Delete-at-end|select-and-type)$/, "");
    const o = rd(`${E}/bad8/${base}.orig.${f}`);
    if (!probe) assert.deepEqual(await fails(o, rd(`${E}/bad8/${c.id}.good.${f}`), c.declared!), [], "the good save");
    const got = await fails(o, rd(`${E}/bad8/${c.id}.${f}`), c.declared!);
    if (probe) assert.deepEqual(got, []);
    else assert.ok(got.length > 0, "every rule passed");
  });
}
test("review 8: the bad saves and probe saves are all here", { skip }, () => assert.equal(cases.length, 22));

const fa = (s: string, x: string, side: "before" | "after") => rd(`${E}/fa8/${s}.${side}.${x}`);
// [before, after, extension, declaration, needs the viewer]
const FA: [string, string, string, string[], boolean][] = [
  ["table-pagebreak", "table-pagebreak-shift-tab", "docx", [`${DOC}#w:body{p:+1,tbl:0/tr:+1}`], false],
  ["footnote-cross-delete", "footnote-cross-delete", "docx", [`${DOC}#w:body{p:1,p:2}`], false],
  ["libreoffice__too-many-cols-rows.xlsx-sheet-rename", "libreoffice__too-many-cols-rows.xlsx-sheet-rename", "xlsx", ["xl/workbook.xml#sheet{sheet:rId2}"], true],
  ["libreoffice__too-many-cols-rows.xlsx-delete-2-rows-at-5", "libreoffice__too-many-cols-rows.xlsx-delete-2-rows-at-5", "xlsx", ["xl/worksheets/sheet1.xml#sheetData{rowTag:16777212,rowTag:16777214,rowTag:16777215,rowTag:16777217,shift:row:5:-2}"], true],
  ["libreoffice__Sparklines.xlsx-paste-formulas", "libreoffice__Sparklines.xlsx-paste-formulas", "xlsx", ["xl/worksheets/sheet1.xml#worksheet{cell:F3,cell:F4,cell:G3,cell:G4,dimension,rowTag:4}"], true],
];
for (const [b, a, x, decl] of FA)
  test(`review 8 false alarm ${a}: passes L1-L7, L11, L12`, { skip }, async () => {
    assert.deepEqual(await fails(fa(b, x, "before"), fa(a, x, "after"), decl), []);
  });

test("review 8 finding 12: the a16 Enter that copied a paragraph mark's w:ins id FAILs", { skip }, async () => {
  const f = await fails(fa("RP047", "docx", "before"), fa("RP047-enter-mid-type", "docx", "after"), [`${DOC}#w:body{p:2,p:+1}`]);
  assert.ok(f.some((x) => /revision ids used twice/.test(x)), f.join("\n"));
});

const noViewer = !process.env.OOXML_CHROMIUM || !fs.existsSync("/usr/local/bin/soffice") ? "needs OOXML_CHROMIUM and LibreOffice" : false;
test("review 8 findings 10 and 17: the viewer false alarms pass with LibreOffice and the viewer", { skip: skip || noViewer, timeout: 900_000 }, async () => {
  const viewer = await openViewer();
  try {
    for (const [b, a, x, decl, view] of FA) if (view) assert.deepEqual(await fails(fa(b, x, "before"), fa(a, x, "after"), decl, viewer), [], a);
  } finally {
    await viewer.close();
  }
});
