// The XLSX cases of the sixth independent review (docs/reviews/r6.md):
// - the editor bugs (finding 2: a new sheet's r: prefix undeclared; finding 7: no
//   styles part or no cellXfs gives a clear refusal);
// - the false-alarm classes on derived fixtures: SpreadsheetML written with an x:
//   prefix and ns0: relationships (finding 1), and indented XML (finding 4);
// - the review's own samples (evidence/fa6, read in place from the review folder and
//   skipped when it is missing): the editor's op on the original passes.
import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import { openPackage, type TextEdit } from "@ooxml-editor/opc-patch";
import { checkRoundtrip, formatEdit, parseEdit } from "@ooxml-editor/roundtrip-harness/dist/src/check.js";
import { RefusedEdit, XlsxEditSession, type EditResult } from "../src/session.js";
import { InProcessEngine, REPO_FIXTURES, read } from "./helpers.js";

type Step = (s: XlsxEditSession, sh: string) => Promise<EditResult>;
async function run(bytes: Uint8Array, steps: Step[]): Promise<{ orig: Uint8Array; r: EditResult }[]> {
  const s = await XlsxEditSession.open(bytes, new InProcessEngine());
  const out: { orig: Uint8Array; r: EditResult }[] = [];
  try {
    let prev = bytes;
    for (const st of steps) {
      const r = await st(s, (await s.sheetNames())[0]!);
      out.push({ orig: prev, r });
      prev = r.bytes;
    }
  } finally {
    s.dispose();
  }
  return out;
}
async function fails(orig: Uint8Array, r: EditResult, saved = r.bytes): Promise<string[]> {
  const rows = await checkRoundtrip(orig, saved, { edits: r.editSet.map(formatEdit).map(parseEdit), added: r.addedParts ?? [], removed: r.removedParts ?? [], reopen: false });
  return rows.filter((x) => x.status === "FAIL").map((x) => `${x.id}: ${x.detail.slice(0, 300)}`);
}
async function mutate(bytes: Uint8Array, part: string, fn: (t: string) => TextEdit[]): Promise<Uint8Array> {
  const pkg = await openPackage(bytes);
  await pkg.editPart(part, fn(await pkg.readText(part)));
  return pkg.save();
}
const whole = (to: (t: string) => string) => (t: string): TextEdit[] => [{ start: 0, end: t.length, insert: to(t) }];

const steps: [string, Step][] = [
  ["edit A1", (s, sh) => s.edit(sh, "A1", "Head")],
  ["edit B2", (s, sh) => s.edit(sh, "B2", "42")],
  ["clear C7", (s, sh) => s.edit(sh, "C7", "")],
  ["bold A1:D1", (s, sh) => s.setStyle(sh, { top: 1, left: 1, bottom: 1, right: 4 }, { bold: true })],
  ["percent B2:C3", (s, sh) => s.setStyle(sh, { top: 2, left: 2, bottom: 3, right: 3 }, { format: "percent" })],
  ["fill down B2:B6", (s, sh) => s.fill(sh, { top: 2, left: 2, bottom: 6, right: 2 }, "down")],
  ["insert row 3", (s, sh) => s.structural({ axis: "row", sheet: sh, at: 3, count: 1, delete: false })],
  ["delete col 2", (s, sh) => s.structural({ axis: "col", sheet: sh, at: 2, count: 1, delete: true })],
  ["add a sheet", (s) => s.sheetAction({ kind: "add" })],
  ["rename the first sheet", (s, sh) => s.sheetAction({ kind: "rename", sheet: sh, to: sh + " r" })],
  ["move the last sheet first", async (s) => { const n = await s.sheetNames(); return s.sheetAction({ kind: "move", sheet: n[n.length - 1]!, to: 0 }); }],
  ["edit B2 of the new first sheet", (s, sh) => s.edit(sh, "B2", "7")],
  ["delete the last sheet", async (s) => { const n = await s.sheetNames(); return s.sheetAction({ kind: "delete", sheet: n[n.length - 1]! }); }],
];
for (const fx of ["xlsx-012-prefixed.xlsx", "xlsx-012-indented.xlsx"])
  test(`review 6 findings 1 and 4: ordinary edits on ${fx} pass`, async () => {
    const out = await run(read(REPO_FIXTURES + fx), steps.map(([, s]) => s));
    for (const [k, { orig, r }] of out.entries()) assert.deepEqual(await fails(orig, r), [], `${steps[k]![0]}: ${r.editSet.map(formatEdit).join(" ")}`);
  });

test("review 6 finding 1: keys read through any prefix (x:c is a cell, ns0:Relationship a relationship)", async () => {
  const { r } = (await run(read(REPO_FIXTURES + "xlsx-012-prefixed.xlsx"), [(s, sh) => s.edit(sh, "C7", "842")]))[0]!;
  assert.ok(r.editSet.some((e: { changed?: string[] }) => e.changed?.includes("cell:C7")), r.editSet.map(formatEdit).join(" "));
});

test("review 6 finding 2: a new sheet's relationship prefix is declared; an undeclared one FAILs L5", async () => {
  const { orig, r } = (await run(read(REPO_FIXTURES + "xlsx-012-prefixed.xlsx"), [(s) => s.sheetAction({ kind: "add" })]))[0]!;
  const wb = await (await openPackage(r.bytes)).readText("xl/workbook.xml");
  assert.match(wb, /<x:sheet name="Sheet2" sheetId="2" r:id="rId\d+" xmlns:r="http:\/\/schemas.openxmlformats.org\/officeDocument\/2006\/relationships"\/>/);
  assert.deepEqual(await fails(orig, r), []);
  // The a14 editor wrote r:id with no xmlns:r in scope.
  const bad = await mutate(r.bytes, "xl/workbook.xml", (t) => [{ start: 0, end: t.length, insert: t.replace(/(<x:sheet name="Sheet2"[^>]*?) xmlns:r="[^"]*"/, "$1") }]);
  assert.ok((await fails(orig, r, bad)).some((f) => /^L5 .*undeclared namespace prefix r/.test(f)));
});

test("review 6 finding 7: no styles part, or one with no cellXfs: typing works; formatting adds the part, or is a clear refusal", async () => {
  // xlsx-012 with styles.xml gone (its relationship and content type stay, as in POI 59021).
  const pkg = await openPackage(read(REPO_FIXTURES + "xlsx-012-formulas-names.xlsx"));
  const { addRemoveEntries } = await import("../src/package-io.js");
  const noStyles = await addRemoveEntries(await pkg.save(), [], ["xl/styles.xml"]);
  const noXfs = await mutate(read(REPO_FIXTURES + "xlsx-012-formulas-names.xlsx"), "xl/styles.xml", whole((t) => t.replace(/<cellXfs\b[\s\S]*?<\/cellXfs>/, "")));
  for (const b of [noStyles, noXfs]) {
    const { orig, r } = (await run(b, [(s, sh) => s.edit(sh, "B20", "typed")]))[0]!;
    assert.deepEqual(await fails(orig, r), []);
  }
  // p-xlsx: no styles part: the first format adds one where the relationship points (styles-part.ts).
  const { orig, r } = (await run(noStyles, [(s, sh) => s.setStyle(sh, { top: 1, left: 1, bottom: 1, right: 1 }, { bold: true })]))[0]!;
  assert.deepEqual(r.addedParts, ["xl/styles.xml"]);
  assert.deepEqual(await fails(orig, r), []);
  // No cellXfs (POI 47889, which POI marks broken): still a clear refusal.
  await assert.rejects(run(noXfs, [(s, sh) => s.setStyle(sh, { top: 1, left: 1, bottom: 1, right: 1 }, { bold: true })]), (e: unknown) => e instanceof RefusedEdit && /cell formats/.test((e as Error).message));
});

// The review's XLSX samples (evidence/fa6): the original and the op that made the false alarm.
const FA6 = process.env.OOXML_R6_EVIDENCE ?? new URL("../../../../../ooxml-review-main-6/evidence", import.meta.url).pathname;
const OPS: Record<string, Step> = {
  "edit-a1": (s, sh) => s.edit(sh, "A1", "Head"),
  "insert-2-rows-at-1": (s, sh) => s.structural({ axis: "row", sheet: sh, at: 1, count: 2, delete: false }),
  "sheet-move-last": async (s) => { const n = await s.sheetNames(); return s.sheetAction({ kind: "move", sheet: n[0]!, to: n.length - 1 }); },
  "sheet-add": (s) => s.sheetAction({ kind: "add" }),
  "r6-fill-down": (s, sh) => s.fill(sh, { top: 2, left: 2, bottom: 6, right: 2 }, "down"),
};
const samples = fs.existsSync(FA6 + "/fa6") ? fs.readdirSync(FA6 + "/fa6").filter((f) => f.endsWith(".before.xlsx")) : [];
for (const f of samples) {
  const op = Object.keys(OPS).find((k) => f.includes(`.xlsx-${k}.`));
  test(`review 6 false alarm: ${f.replace(".before.xlsx", "")}: the editor's op passes`, { skip: !op }, async () => {
    const { orig, r } = (await run(new Uint8Array(fs.readFileSync(`${FA6}/fa6/${f}`)), [OPS[op!]!]))[0]!;
    assert.deepEqual(await fails(orig, r), []);
  });
}
test("review 6 false alarms: the evidence folder is there", { skip: samples.length > 0 ? false : "review 6 evidence not found (OOXML_R6_EVIDENCE)" }, () => {
  assert.ok(samples.length >= 8);
});

test("review 6 sweep: an empty row pushed past row 1048576 by an insert is dropped; a row with cells is refused", async () => {
  const orig = await mutate(read(REPO_FIXTURES + "xlsx-012-formulas-names.xlsx"), "xl/worksheets/sheet1.xml", whole((t) => t.replace("</sheetData>", '<row r="1048576" ht="20" customHeight="1"/></sheetData>')));
  const { r } = (await run(orig, [(s, sh) => s.structural({ axis: "row", sheet: sh, at: 3, count: 1, delete: false })]))[0]!;
  const ws = await (await openPackage(r.bytes)).readText("xl/worksheets/sheet1.xml");
  assert.doesNotMatch(ws, /r="104857[67]"/);
  assert.deepEqual(await fails(orig, r), []);
  const withCell = await mutate(read(REPO_FIXTURES + "xlsx-012-formulas-names.xlsx"), "xl/worksheets/sheet1.xml", whole((t) => t.replace("</sheetData>", '<row r="1048576"><c r="A1048576"><v>1</v></c></row></sheetData>')));
  await assert.rejects(run(withCell, [(s, sh) => s.structural({ axis: "row", sheet: sh, at: 3, count: 1, delete: false })]));
});

test("review 6 sweep: deleting a sheet removes the Override of its .rels too (POI 59775)", async () => {
  const base = read(REPO_FIXTURES + "xlsx-014-sheets-tabs.xlsx");
  const { addRemoveEntries } = await import("../src/package-io.js");
  const pkg = await openPackage(base);
  const names = (await pkg.readText("xl/workbook.xml")).match(/<sheet [^>]*>/g)!;
  // give the last sheet a .rels with an Override, as POI 59775 has
  const relsXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>';
  const wr = await pkg.readText("xl/_rels/workbook.xml.rels");
  const lastId = /r:id="(rId\d+)"/.exec(names[names.length - 1]!)![1]!;
  const target = new RegExp(`Id="${lastId}"[^>]*Target="([^"]+)"`).exec(wr)?.[1] ?? new RegExp(`Target="([^"]+)"[^>]*Id="${lastId}"`).exec(wr)![1]!;
  const sheetPart = "xl/" + target.replace(/^\/xl\//, "");
  const relsPart = sheetPart.replace(/([^/]+)$/, "_rels/$1.rels");
  const withRels = await mutate(await addRemoveEntries(base, [{ name: relsPart, text: relsXml }], []), "[Content_Types].xml", whole((t) => t.replace("</Types>", `<Override PartName="/${relsPart}" ContentType="application/vnd.openxmlformats-package.relationships+xml"/></Types>`)));
  const { orig, r } = (await run(withRels, [async (s) => { const n = await s.sheetNames(); return s.sheetAction({ kind: "delete", sheet: n[n.length - 1]! }); }]))[0]!;
  const ct = await (await openPackage(r.bytes)).readText("[Content_Types].xml");
  assert.ok(!ct.includes(relsPart), ct);
  assert.deepEqual(await fails(orig, r), []);
});
