// The seventh independent review (docs/reviews/r7.md).
//
// Self-contained (repo fixtures): finding 1 (a name is its namespace URI and local
// name: an unprefixed cell in an x:-prefixed sheet, a prefix rebound to Strict),
// finding 3 (typed text with edge spaces keeps xml:space="preserve"), finding 9
// (a link run split in two is one link).
//
// On the review's own files (evidence/bad7, evidence/fa7, read in place from the
// review folder; skipped when it is missing, OOXML_R7_EVIDENCE):
// - bad7: every bad save FAILs and every good save PASSes; the probes P2-P4 are
//   the a15 editor's saves of edits it now refuses or clamps (findings 4, 11), and FAIL;
// - fa7: the false-alarm saves PASS with their declarations (the L8 ones with
//   LibreOffice and the viewer, when OOXML_CHROMIUM is set); the editor-bug saves
//   (findings 4, 5) FAIL.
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
    reopen: !!viewer, viewer, scratch: viewer ? fs.mkdtempSync((process.env.TMPDIR ?? "/tmp") + "/r7-") : undefined,
  });
  return rows.filter((r) => r.status === "FAIL").map((r) => `${r.id}: ${r.detail.slice(0, 300)}`);
}
async function mutate(bytes: Uint8Array, part: string, from: string, to: string): Promise<Uint8Array> {
  const pkg = await openPackage(bytes);
  const t = await pkg.readText(part);
  const at = t.indexOf(from);
  assert.ok(at >= 0, `${from} not in ${part}`);
  await pkg.editPart(part, [{ start: at, end: at + from.length, insert: to }] as TextEdit[]);
  return pkg.save();
}

test("review 7 finding 1: a new cell in no namespace, or in Strict, FAILs L5 in an x:-prefixed sheet; the right one passes", async () => {
  const o = rd(FX + "xlsx-012-prefixed.xlsx");
  const ws = "xl/worksheets/sheet1.xml";
  const text = await (await openPackage(o)).readText(ws);
  const c = /<x:c r="C7"[^>]*>[\s\S]*?<\/x:c>/.exec(text)![0];
  const decl = [`${ws}#x:sheetData{cell:C7}`];
  const good = c.replace(/<x:v>[^<]*<\/x:v>/, "<x:v>842</x:v>");
  assert.deepEqual(await fails(o, await mutate(o, ws, c, good), decl), []);
  for (const bad of ['<c r="C7"><v>842</v></c>', '<x:c xmlns:x="http://purl.oclc.org/ooxml/spreadsheetml/main" r="C7"><x:v>842</x:v></x:c>']) {
    const f = await fails(o, await mutate(o, ws, c, bad), decl);
    assert.ok(f.some((x) => /^L5 .*names the original does not have there/.test(x)), `${bad}: ${f.join("\n")}`);
  }
});

test("review 7 finding 3: typed text with a trailing space and no xml:space FAILs L11; with it, passes", async () => {
  const o = rd(FX + "docx-001-type-scale.docx");
  const doc = "word/document.xml";
  const text = await (await openPackage(o)).readText(doc);
  const ps = [...text.matchAll(/<w:p[ >]/g)].map((m) => m.index!);
  const n = ps.findIndex((at) => text.indexOf("Type scale", at) >= 0 && text.indexOf("Type scale", at) < text.indexOf("</w:p>", at));
  const decl = [`${doc}#w:body{p:${n}}`];
  assert.deepEqual(await fails(o, await mutate(o, doc, "<w:t>Type scale</w:t>", '<w:t xml:space="preserve">Type scale X </w:t>'), decl), []);
  const f = await fails(o, await mutate(o, doc, "<w:t>Type scale</w:t>", "<w:t>Type scale X </w:t>"), decl);
  assert.ok(f.some((x) => /^L11 .*xml:space="preserve"/.test(x)), f.join("\n"));
});

const E = process.env.OOXML_R7_EVIDENCE ?? new URL("../../../../../ooxml-review-main-7/evidence", import.meta.url).pathname;
const here = fs.existsSync(`${E}/bad7`) && fs.existsSync(`${E}/fa7`);
const skip = here ? false : "review 7 evidence not found (OOXML_R7_EVIDENCE)";

interface Case { id: string; expect: string; declared: string[] }
const cases: Case[] = here ? (JSON.parse(fs.readFileSync(`${E}/new-bad-7-all.json`, "utf8")) as Case[]) : [];
const ext = (c: Case) => c.id.split("-")[1]!;
for (const c of cases) {
  const short = c.id.split("-")[0]!;
  const probe = c.expect === "probe";
  test(`review 7 ${probe ? "probe" : "bad save"} ${c.id}: ${short === "P1" ? "passes" : "FAILs"}${probe ? "" : "; the good save passes"}`, { skip }, async () => {
    const f = ext(c), o = rd(`${E}/bad7/${c.id}.orig.${f}`);
    if (!probe) assert.deepEqual(await fails(o, rd(`${E}/bad7/${c.id}.good.${f}`), c.declared), [], "the good save");
    const got = await fails(o, rd(`${E}/bad7/${c.id}.${f}`), c.declared);
    if (short === "P1") assert.deepEqual(got, []);
    else assert.ok(got.length > 0, "every rule passed");
  });
}
test("review 7: the bad saves and probes are all here", { skip }, () => assert.equal(cases.length, 30));

// fa7: [sample, extension, declaration, needs LibreOffice and the viewer]
const FA: [string, string, string[], boolean][] = [
  ["block_hyperlink-delete", "pptx", ["ppt/slides/slide1.xml#p:txBody{p:0}"], false],
  ["calamine__oversized_sparse_range.xlsx-edit-a1", "xlsx", ["sheet1.xml#worksheet{cell:A1,dimension}"], true],
  ["calamine__pivot_table_part_paths.xlsx-edit-a1", "xlsx", ["xl/workbook.xml#workbook{calcPr}", "sheet1.xml#t{cell:A1}"], true],
  ["calamine__zip_local_header_mismatch.xlsx-edit-a1", "xlsx", ["xl/worksheets/sheet1.xml#v{cell:A1}", "xl/sharedStrings.xml#sst+"], true],
  ["openxmlsdk__FilterByCF.xlsx-edit-a1", "xlsx", ["xl/worksheets/sheet1.xml#worksheet{cell:A1,dimension,rowTag:1}"], true],
];
const sample = (s: string, x: string, side: "before" | "after") => `${E}/fa7/${s}.${side}.${x}`;
for (const [s, x, decl] of FA)
  test(`review 7 false alarm ${s}: passes L1-L7, L11, L12`, { skip }, async () => {
    assert.deepEqual(await fails(rd(sample(s, x, "before")), rd(sample(s, x, "after")), decl), []);
  });

test("review 7 finding 9: a link split by Enter passes; the link copied onto text typed after Enter at its end FAILs", { skip }, async () => {
  const o = rd(sample("block_hyperlink-delete", "pptx", "before"));
  const S = "ppt/slides/slide1.xml";
  const run = (t: string) => `<a:r><a:rPr lang="en-US" smtClean="0"><a:hlinkClick r:id="rId2"/></a:rPr><a:t>${t}</a:t></a:r>`;
  const end = '<a:endParaRPr lang="en-US" smtClean="0"/></a:p><a:p>';
  const decl = [`${S}#p:txBody{p:0,p:+1}`];
  assert.deepEqual(await fails(o, await mutate(o, S, run("http://www.foo.com"), run("htt") + end + run("midp://www.foo.com")), decl), []);
  const f = await fails(o, await mutate(o, S, run("http://www.foo.com"), run("http://www.foo.com") + end + run("new")), decl);
  assert.ok(f.some((x) => /fields or hyperlinks changed/.test(x)), f.join("\n"));
});

// The a15 editor's saves the review found as editor bugs: the check was right.
const BUGS: [string, string, string[], RegExp][] = [
  ["br2-5-join", "docx", ["word/document.xml#w:body{p:0,p:1}"], /changed outside its paragraphs/],
  ["testHoverAndVml-join", "docx", ["word/document.xml#w:body{p:0,p:1}"], /changed outside its paragraphs/],
  ["closedxml__Add_one_column_and_two_values.xlsx-sheet-rename", "xlsx", ["xl/workbook.xml#x:sheet{sheet:rId2}", "docProps/app.xml#ap:TitlesOfParts{TitlesOfParts}"], /pivot cache/],
];
for (const [s, x, decl, why] of BUGS)
  test(`review 7 editor bug ${s}: the a15 save FAILs`, { skip }, async () => {
    const f = await fails(rd(sample(s, x, "before")), rd(sample(s, x, "after")), decl);
    assert.ok(f.some((m) => why.test(m)), f.join("\n"));
  });

const noViewer = !process.env.OOXML_CHROMIUM || !fs.existsSync("/usr/local/bin/soffice") ? "needs OOXML_CHROMIUM and LibreOffice" : false;
test("review 7 findings 6, 7, 8, 13: the L8 false alarms pass with LibreOffice and the viewer", { skip: skip || noViewer, timeout: 900_000 }, async () => {
  const viewer = await openViewer();
  try {
    for (const [s, x, decl, view] of FA) if (view) assert.deepEqual(await fails(rd(sample(s, x, "before")), rd(sample(s, x, "after")), decl, viewer), [], s);
  } finally {
    await viewer.close();
  }
});
