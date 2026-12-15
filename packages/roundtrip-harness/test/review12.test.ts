// The twelfth independent review (docs/reviews/r12.md).
//
// Formulas (findings 1, 3): Excel's limits first, then the grammar of an exact-pinned parser
// (fast-formula-parser), then the XLSX editor's formula engine in a worker thread, per cell. Cell
// and style values (2, 9, 10) in L12. L13's blocks (4, 5, 6, 8, 11, 12) map to the original
// blocks they come from and may have only their errors, once each; the containers are checked
// for the order of their children; every mc:Choice is read. L11 takes `<w:rPr />` as empty (7).
//
// Self-contained cases first; then the review's own files (evidence/bad12, read in place, skipped
// when missing, OOXML_R12_EVIDENCE): every bad save FAILs, every good save PASSes.
import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import os from "node:os";
import { fileURLToPath } from "node:url";
import { openPackage } from "@ooxml-editor/opc-patch";
import { checkRoundtrip, parseEdit } from "../src/check.js";
import { formulaIssue } from "../src/formula-grammar.js";
import { engineVerdicts } from "../src/formulas.js";
import { partProblems } from "../src/schema-units.js";

const rd = (p: string) => new Uint8Array(fs.readFileSync(p));
async function fails(o: Uint8Array, s: Uint8Array, declared: string[]): Promise<string[]> {
  const on = new Set((await openPackage(o)).entries.map((e) => e.name)), sn = (await openPackage(s)).entries.map((e) => e.name);
  const rows = await checkRoundtrip(o, s, { edits: declared.map(parseEdit), added: sn.filter((x) => !on.has(x)), removed: [...on].filter((x) => !sn.includes(x)), reopen: false });
  return rows.filter((r) => r.status === "FAIL").map((r) => `${r.id}: ${r.detail.slice(0, 300)}`);
}

test("review 12 finding 3: the grammar refuses what Excel cannot read, and reads what Excel writes", () => {
  for (const f of ["SUM(A1:A2", "1+2)", "A1..A2", "A0+1", '"["&(1+', "XFE1+1", "1+(", "SUM(1;2)", "(1)(2)", "Table1[Col", "A1048577"]) assert.ok(formulaIssue(f), f);
  for (const f of ["1+2", "RATE(48,-200,8000,0,0,)", "Table1[[#This Row],[a b]]", "SUM(Tabelle1[[#This Row],[Field 2]:[Field 3]])", "[1]Sheet1!A1", "'[a.xlsx]S'!A1", "[1]!Name", "SUM(Query!$A:$N)", "1:2", "XFD1048576", "{1,2;3,4}", "_xlfn.LET(_xlpm.x,1,_xlpm.x+1)", "IF(A1,,1)", "'My Sheet'!A1:B2", "#N/A", "SUM((A1:A2,B1:B2))"])
    assert.equal(formulaIssue(f), null, f);
});

test("review 12 finding 1: Excel's limits come before any parser; a crash of the engine is contained", async () => {
  assert.match(formulaIssue("1".repeat(8193))!, /longer than 8192/);
  assert.match(formulaIssue("(".repeat(65) + "1" + ")".repeat(65))!, /nested deeper than 64/);
  assert.equal(formulaIssue("(".repeat(64) + "1" + ")".repeat(64)), null);
  assert.match(formulaIssue(`SUM(${Array(256).fill(1).join(",")})`)!, /more than 255 arguments/);
  assert.equal(formulaIssue(`SUM(${Array(255).fill(1).join(",")})`), null);
  // 2 000 chained additions are inside the limits and crash the engine (a stack overflow): that
  // formula's verdict is "crash", and the next formulas get a working engine.
  const chain = "1+".repeat(2000) + "1";
  assert.equal((await engineVerdicts([chain, "4*5"])).get(chain), "crash");
  assert.deepEqual([...(await engineVerdicts(["2*3", "RATE(48,-200,8000,0,0,)"])).values()], ["ok", "unparsable"]);
});

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const doc = (body: string, ns = "") => `<w:document ${W}${ns}><w:body>${body}</w:body></w:document>`;
const P = (t: string, rPr = "<w:rPr><w:b/></w:rPr>") => `<w:p><w:r>${rPr}<w:t>${t}</w:t></w:r></w:p>`;
const PBAD = (t: string) => `<w:p><w:r><w:t>${t}</w:t><w:rPr><w:b/></w:rPr></w:r></w:p>`;
const PPRLATE = (t: string) => `<w:p><w:r><w:t>${t}</w:t></w:r><w:pPr><w:jc w:val="center"/></w:pPr></w:p>`;
const U = (v: string) => `<w:rPr><w:u w:val="${v}"/></w:rPr>`;
const tmp = os.tmpdir();

test("review 12 finding 4: an invalid element copied from anywhere but the block's own source is new", () => {
  // The bogus underline is in another paragraph; the edited paragraph gains it: new.
  assert.equal(partProblems(doc(P("a", U("wavyheavyish")) + P("b")), doc(P("a", U("wavyheavyish")) + P("b", U("wavyheavyish"))), tmp)!.length, 1);
  // The edited paragraph had it itself: not new.
  assert.deepEqual(partProblems(doc(P("a") + P("b", U("wavyheavyish"))), doc(P("a") + P("b2", U("wavyheavyish"))), tmp), []);
});

test("review 12 finding 5: one old error excuses one saved error, not one per block of the group", () => {
  // Enter in a paragraph whose pPr is after its run: one half may keep the old error, not both.
  const split = (a: string, b: string) => doc(P("x") + a + b + P("y"));
  const was = doc(P("x") + PPRLATE("ab") + P("y"));
  assert.deepEqual(partProblems(was, split(PPRLATE("a"), `<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>b</w:t></w:r></w:p>`), tmp), []);
  assert.equal(partProblems(was, split(PPRLATE("a"), PPRLATE("b")), tmp)!.length, 1);
});

test("review 12 finding 6: a new table row that copies its row's cell properties, old order error and all, passes", () => {
  const tc = (t: string, pr: string) => `<w:tc>${pr}<w:p><w:r><w:t>${t}</w:t></w:r></w:p></w:tc>`;
  const BAD = '<w:tcPr><w:shd w:val="clear" w:fill="FF0000"/><w:tcBorders><w:top w:val="single"/></w:tcBorders></w:tcPr>'; // shd belongs after tcBorders
  const OTHER = '<w:tcPr><w:shd w:val="clear" w:fill="00FF00"/><w:tcBorders><w:top w:val="single"/></w:tcBorders></w:tcPr>';
  const tbl = (rows: string[]) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="100"/></w:tblGrid>${rows.map((r) => `<w:tr>${r}</w:tr>`).join("")}</w:tbl>`;
  const was = doc(tbl([tc("a", "<w:tcPr/>"), tc("b", BAD)]) + P("z"));
  assert.deepEqual(partProblems(was, doc(tbl([tc("a", "<w:tcPr/>"), tc("b", BAD), tc("", BAD)]) + P("z")), tmp), []);
  // A new row with an order error it did not copy is new.
  assert.equal(partProblems(was, doc(tbl([tc("a", "<w:tcPr/>"), tc("b", BAD), tc("", OTHER)]) + P("z")), tmp)!.length, 1);
});

test("review 12 finding 11: an old order error in w:body does not hide a new one after it", () => {
  const was = doc("<w:sectPr/>" + P("a") + P("b"));
  assert.deepEqual(partProblems(was, doc("<w:sectPr/>" + P("a") + P("b") + P("c")), tmp), []);
  // A run straight in w:body, after the old error: new.
  const got = partProblems(was, doc("<w:sectPr/>" + P("a") + P("b") + "<w:r><w:t>c</w:t></w:r>"), tmp)!;
  assert.ok(got.some((x) => /^body\/w:r: .*not expected/.test(x)), got.join("\n"));
});

test("a22: after a row delete, a moved formula cell keeps its own old error, not its neighbour's", () => {
  const X = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"';
  const ws = (rows: string) => `<worksheet ${X}><sheetData>${rows}</sheetData></worksheet>`;
  const c = (r: number, sp: boolean) => `<row r="${r}"><c r="C${r}" t="str"><f>TEXT(D${r},"0")</f><v${sp ? ' xml:space="preserve"' : ""}> 1</v></c></row>`;
  // xml:space on a SpreadsheetML v is a schema error. Rows 2-4: only row 3 has it.
  const was = ws(c(1, false) + c(2, false) + c(3, true) + c(4, false));
  assert.deepEqual(partProblems(was, ws(c(1, false) + c(2, true) + c(3, false)), tmp, ["shift:row:1:-1"]), []);
  // The error moved to another cell: new.
  assert.equal(partProblems(was, ws(c(1, true) + c(2, false) + c(3, false)), tmp, ["shift:row:1:-1"])!.length, 1);
});

const MC = ' xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"';
// A run whose content is an mc:AlternateContent: each reading is run content.
const box = (inside: string) => `<w:p><w:r><mc:AlternateContent>${inside}</mc:AlternateContent></w:r></w:p>`;
const choice = (req: string, content: string) => `<mc:Choice Requires="${req}">${content}</mc:Choice>`;
const FB = "<mc:Fallback><w:t>x</w:t></mc:Fallback>";

test("review 12 finding 12: every mc:Choice is checked, and mc:AlternateContent holds only Choice and Fallback", () => {
  const was = doc(box(choice("wps", "<w:t>x</w:t>") + FB), MC);
  // M6: an error in a second mc:Choice.
  assert.deepEqual(partProblems(was, doc(box(choice("wps", "<w:t>x</w:t>") + choice("wpg", "<w:t>y</w:t>") + FB), MC), tmp), []);
  const m6 = partProblems(was, doc(box(choice("wps", "<w:t>x</w:t>") + choice("wpg", `${U("wavyheavyish")}<w:t>y</w:t>`) + FB), MC), tmp)!;
  assert.ok(m6.some((x) => x.startsWith("(mc:Choice 2) ")), m6.join("\n"));
  // M5: a run straight inside mc:AlternateContent.
  const m5 = partProblems(was, doc(box(`<w:r><w:t>x</w:t></w:r>` + choice("wps", "<w:t>x</w:t>") + FB), MC), tmp)!;
  assert.ok(m5.some((x) => /AlternateContent\/r: mc:AlternateContent holds only/.test(x)), m5.join("\n"));
});

test("review 12 finding 7: a run whose properties are <w:rPr /> made bold changes only the bold", async () => {
  const fixture = fileURLToPath(new URL("../../../opc-patch/test/fixtures/docx-001-type-scale.docx", import.meta.url));
  const pkg = await openPackage(rd(fixture));
  const t = await pkg.readText("word/document.xml");
  const body = t.indexOf("<w:body>") + "<w:body>".length;
  const one = (runs: string) => t.slice(0, body) + `<w:p>${runs}</w:p>` + t.slice(body);
  await pkg.editPart("word/document.xml", [{ start: 0, end: t.length, insert: one("<w:r><w:rPr /><w:t>Actual output.</w:t></w:r>") }]);
  const orig = await pkg.save();
  const p2 = await openPackage(orig);
  const t2 = await p2.readText("word/document.xml");
  const t3 = t2.replace("<w:p><w:r><w:rPr /><w:t>Actual output.</w:t></w:r></w:p>", '<w:p><w:r><w:rPr /><w:t xml:space="preserve">Actual </w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>output</w:t></w:r><w:r><w:rPr /><w:t>.</w:t></w:r></w:p>');
  await p2.editPart("word/document.xml", [{ start: 0, end: t2.length, insert: t3 }]);
  assert.deepEqual(await fails(orig, await p2.save(), ["word/document.xml#w:body{rpr:p:0}"]), []);
});

const E = process.env.OOXML_R12_EVIDENCE ?? new URL("../../../../../ooxml-review-main-12/evidence", import.meta.url).pathname;
const here = fs.existsSync(`${E}/bad12`);
const skip = here ? false : "review 12 evidence not found (OOXML_R12_EVIDENCE)";

interface Case { id: string; declared?: string[] }
const files = ["new-bad-12-xlsx.json", "new-bad-12-docx.json", "new-bad-12-pptx.json", "new-bad-12-docx-K1.json", "new-bad-12-docx-K1b.json"];
const all: Case[] = here ? files.flatMap((f) => JSON.parse(fs.readFileSync(`${E}/${f}`, "utf8")) as Case[]).filter((c, i, a) => c.declared?.length && a.findIndex((x) => x.id === c.id) === i) : [];
/** The review's controls: saves that are right (D1c, D2c, P1c are bad saves on a file without the old error, so they FAIL too). */
const CONTROL = new Set(["Q1s", "F7b"]);
for (const c of all) {
  const short = c.id.split("-")[0]!, f = c.id.split("-")[1]!;
  test(`review 12 ${CONTROL.has(short) ? "control" : "bad save"} ${c.id}: ${CONTROL.has(short) ? "the good save passes" : "FAILs; the good save passes"}`, { skip }, async () => {
    const o = rd(`${E}/bad12/${c.id}.orig.${f}`);
    assert.deepEqual(await fails(o, rd(`${E}/bad12/${c.id}.good.${f}`), c.declared!), [], "the good save");
    if (!CONTROL.has(short)) assert.ok((await fails(o, rd(`${E}/bad12/${c.id}.${f}`), c.declared!)).length > 0, "every rule passed");
  });
}
// 37 bad saves: the 35 with files here (F7 included), less the controls D1c, D2c, P1c counted
// with them, and M5, M6 above (made on schema-units.ts, as the review made them).
test("review 12: the bad saves are all here", { skip }, () => {
  const bad = all.filter((c) => !CONTROL.has(c.id.split("-")[0]!) && !/^(D1c|D2c|P1c)$/.test(c.id.split("-")[0]!));
  assert.equal(bad.length + 2, 37);
});

test("review 12 finding 1: a formula that breaks the engine does not break the next check (F7, then F7b)", { skip }, async () => {
  const id = (s: string) => fs.readdirSync(`${E}/bad12`).find((n) => n.startsWith(s) && n.endsWith(".orig.xlsx"))!.replace(/\.orig\.xlsx$/, "");
  const f7 = id("F7-"), f7b = id("F7b-xlsx-after-F7-a-right");
  const d = ["xl/worksheets/sheet1.xml#c{cell:B20}"];
  assert.match((await fails(rd(`${E}/bad12/${f7}.orig.xlsx`), rd(`${E}/bad12/${f7}.xlsx`), d)).join("\n"), /nested deeper than 64/);
  assert.deepEqual(await fails(rd(`${E}/bad12/${f7b}.orig.xlsx`), rd(`${E}/bad12/${f7b}.xlsx`), d), []);
});
