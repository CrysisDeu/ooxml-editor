// The XLSX cases of the fourth independent review (docs/reviews/r4.md): the
// editor's own save, then mutated as evidence/new-bad-4.mjs does, checked with
// the editor's own declaration. Bad saves and controls must FAIL; the editor's
// save (X8) and the row/column ops the review found false alarms on must PASS.
import { test } from "node:test";
import assert from "node:assert/strict";
import { openPackage, type TextEdit } from "@ooxml-editor/opc-patch";
import { checkRoundtrip, formatEdit, parseEdit } from "@ooxml-editor/roundtrip-harness/dist/src/check.js";
import { XlsxEditSession, type EditResult } from "../src/session.js";
import { InProcessEngine, REPO_FIXTURES, read } from "./helpers.js";

const S1 = "xl/worksheets/sheet1.xml";
const rep = (t: string, from: string, to: string): TextEdit => {
  const i = t.indexOf(from);
  if (i < 0) throw new Error("not found: " + from.slice(0, 80));
  return { start: i, end: i + from.length, insert: to };
};
async function sess(bytes: Uint8Array, step: (s: XlsxEditSession, sh: string) => Promise<EditResult>) {
  const s = await XlsxEditSession.open(bytes, new InProcessEngine());
  const r = await step(s, (await s.sheetNames())[0]!);
  s.dispose();
  return r;
}
async function mutate(bytes: Uint8Array, part: string, fn: (t: string) => TextEdit[]): Promise<Uint8Array> {
  const pkg = await openPackage(bytes);
  await pkg.editPart(part, fn(await pkg.readText(part)));
  return pkg.save();
}
async function fails(orig: Uint8Array, saved: Uint8Array, r: EditResult): Promise<string[]> {
  const rows = await checkRoundtrip(orig, saved, { edits: r.editSet.map(formatEdit).map(parseEdit), added: r.addedParts ?? [], removed: r.removedParts ?? [], reopen: false });
  return rows.filter((x) => x.status === "FAIL").map((x) => `${x.id}: ${x.detail.slice(0, 240)}`);
}
const moveBefore = (t: string, what: string, before: string): TextEdit[] => {
  const i = t.indexOf(what);
  const u = t.slice(0, i) + t.slice(i + what.length);
  const j = u.indexOf(before);
  return [{ start: 0, end: t.length, insert: u.slice(0, j) + what + u.slice(j) }];
};
const x12 = () => read(REPO_FIXTURES + "xlsx-012-formulas-names.xlsx");
const edit = (ref: string, v: string) => (s: XlsxEditSession, sh: string) => s.edit(sh, ref, v);

const cases: { id: string; kind: "bad" | "control"; orig: () => Promise<Uint8Array> | Uint8Array; step: (s: XlsxEditSession, sh: string) => Promise<EditResult>; bad: (t: string) => TextEdit[] }[] = [
  { id: "X1 new cell written out of column order", kind: "bad", orig: x12, step: edit("E7", "5"), bad: (t) => moveBefore(t, /<c r="E7"[^>]*>(?:<v>[^<]*<\/v>)?<\/c>|<c r="E7"[^>]*\/>/.exec(t)![0], '<c r="C7"') },
  { id: "X2 new row written out of order", kind: "bad", orig: x12, step: edit("B20", "5"), bad: (t) => moveBefore(t, /<row r="20"[\s\S]*?<\/row>/.exec(t)![0], '<row r="2"') },
  { id: "X3 row insert, a moved cell's value corrupted", kind: "bad", orig: x12, step: (s, sh) => s.structural({ axis: "row", sheet: sh, at: 8, count: 1, delete: false }), bad: (t) => [rep(t, '<c r="C10"><v>420</v></c>', '<c r="C10"><v>999</v></c>')] },
  { id: "X4 control: an r-less cell slipped in", kind: "control", orig: x12, step: edit("E7", "5"), bad: (t) => [rep(t, '<c r="F7"', '<c><v>1</v></c><c r="F7"')] },
  { id: "X5 row hidden with a new cell", kind: "bad", orig: x12, step: edit("E7", "5"), bad: (t) => [rep(t, '<row r="7"', '<row r="7" hidden="1"')] },
  { id: "X6 row height changed with a new cell", kind: "bad", orig: x12, step: edit("E7", "5"), bad: (t) => [rep(t, '<row r="7"', '<row r="7" ht="60" customHeight="1"')] },
  { id: "X7 control: a stray cell edit", kind: "control", orig: x12, step: edit("C7", "842"), bad: (t) => [rep(t, '<c r="D7"><v>1189</v></c>', '<c r="D7"><v>1190</v></c>')] },
];
const shared = () =>
  mutate(x12(), S1, (t) => [
    rep(t, '<c r="G7" s="5"><f>SQRT(2)</f><v>1.4142135623730951</v></c>', '<c r="G7" s="5"><f t="shared" ref="G7:G8" si="0">C7*2</f><v>1682</v></c>'),
    rep(t, '<c r="G8" s="5"><f>PI()</f><v>3.141592653589793</v></c>', '<c r="G8" s="5"><f t="shared" si="0"/><v>1188</v></c>'),
  ]);
cases.push({ id: "X8b shared formula master dropped", kind: "bad", orig: shared, step: edit("C7", "842"), bad: (t) => [rep(t, '<f t="shared" ref="G7:G8" si="0">C7*2</f>', "")] });

for (const c of cases)
  test(`review 4 ${c.kind} ${c.id}: FAILs`, async () => {
    const orig = await c.orig();
    const r = await sess(orig, c.step);
    assert.deepEqual(await fails(orig, r.bytes, r), [], "the editor's own save passes");
    const f = await fails(orig, await mutate(r.bytes, S1, c.bad), r);
    assert.ok(f.length > 0, `${r.editSet.map(formatEdit).join(" ")}: every rule passed`);
  });

test("review 4 X8: overwriting a shared formula's master (the editor's own save) passes", async () => {
  const orig = await shared();
  const r = await sess(orig, edit("G7", "5"));
  assert.deepEqual(await fails(orig, r.bytes, r), []);
});

// Review 4, findings 2 and 3: row/column ops the review found false alarms on.
for (const [f, axis, at, del] of [
  ["xlsx-012-formulas-names.xlsx", "row", 3, true],
  ["xlsx-012-formulas-names.xlsx", "row", 8, true],
  ["xlsx-002-cell-borders.xlsx", "row", 3, true],
  ["xlsx-002-cell-borders.xlsx", "row", 3, false],
  ["xlsx-005-fills-font-colour.xlsx", "row", 4, true],
  ["xlsx-021-conditional-formatting-formulas.xlsx", "row", 3, false],
  ["xlsx-021-conditional-formatting-formulas.xlsx", "col", 2, false],
] as const)
  test(`review 4 false alarm: ${del ? "delete" : "insert"} ${axis} ${at} on ${f} passes`, async () => {
    const orig = read(REPO_FIXTURES + f);
    const r = await sess(orig, (s, sh) => s.structural({ axis, sheet: sh, at, count: 1, delete: del }));
    assert.ok(r.editSet.some((e) => e.changed?.some((k) => k.startsWith("shift:"))), "the op is declared");
    assert.deepEqual(await fails(orig, r.bytes, r), []);
  });
