// f2: every harness allowance this round added (docs/handover/f2.md, "Allowances"), each
// attacked twice: the same change WITHOUT its declaration FAILs, and a change beyond the
// declaration (another target, an extra change) FAILs.
import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import { openPackage } from "@ooxml-editor/opc-patch";
import { checkRoundtrip } from "@ooxml-editor/roundtrip-harness/dist/src/check.js";
import { XlsxEditSession, type EditResult } from "../src/session.js";
import { InProcessEngine, CORPUS, POI, read, exists } from "./helpers.js";

const F012 = `${CORPUS}/xlsx-012-formulas-names.xlsx`;
const PC = `${POI}/comments.xlsx`;
const SH = "xlsx-012";
const SHEET = "xl/worksheets/sheet1.xml";
type Decl = Pick<EditResult, "editSet" | "addedParts" | "removedParts">;

async function rows(before: Uint8Array, after: Uint8Array, r: Decl, reopen = false) {
  let viewer;
  if (reopen) viewer = await (await import("@ooxml-editor/roundtrip-harness/dist/src/viewer.js")).openViewer();
  const scratch = fs.mkdtempSync((process.env.TMPDIR ?? "/tmp") + "/f2a-");
  try {
    return await checkRoundtrip(before, after, { edits: r.editSet, added: r.addedParts ?? [], removed: r.removedParts ?? [], reopen, viewer, soffice: process.env.OOXML_SOFFICE ?? "/usr/local/bin/soffice", scratch });
  } finally {
    await viewer?.close();
    fs.rmSync(scratch, { recursive: true, force: true });
  }
}
const status = async (before: Uint8Array, after: Uint8Array, r: Decl, id: string, reopen = false) => (await rows(before, after, r, reopen)).find((x) => x.id.startsWith(id))?.status;
const failed = async (before: Uint8Array, after: Uint8Array, r: Decl) => (await rows(before, after, r)).filter((x) => x.status === "FAIL").map((x) => x.id.split(" ")[0]);

/** The save with `find` replaced by `replace` in `part`. */
async function mutate(bytes: Uint8Array, part: string, find: string | RegExp, replace: string): Promise<Uint8Array> {
  const pkg = await openPackage(bytes);
  const t = await pkg.readText(part);
  const m = typeof find === "string" ? { index: t.indexOf(find), 0: find } : find.exec(t);
  assert.ok(m && m.index! >= 0, `${String(find)} not in ${part}`);
  await pkg.editPart(part, [{ start: m.index!, end: m.index! + m[0].length, insert: replace }]);
  return pkg.save();
}
/** The declaration without `key` on `part`. */
const without = (r: Decl, part: string, key: string): Decl => ({ ...r, editSet: r.editSet.map((e) => (e.part === part ? { ...e, changed: e.changed?.filter((k) => k !== key) } : e)) });

const session = async (f: string) => {
  const orig = read(f);
  return { orig, s: await XlsxEditSession.open(orig, new InProcessEngine()) };
};

test("allowance N0 (EDITOR_NAMES, f2 rows): a name outside the table still FAILs L5 in the same place", { skip: !exists(F012) }, async () => {
  const { orig, s } = await session(F012);
  const fill = await s.setStyle(SH, { top: 7, left: 2, bottom: 7, right: 2 }, { fill: "#FFFF00" });
  assert.equal(await status(orig, fill.bytes, fill, "L5"), "PASS");
  assert.equal(await status(orig, await mutate(fill.bytes, "xl/styles.xml", '<fgColor rgb="FFFFFF00"/>', '<fgColor rgb="FFFFFF00" tint="0.5"/>'), fill, "L5"), "FAIL", "x:fgColor@tint is not in the table");
  const pane = await s.freeze(SH, 1, 1);
  assert.equal(await status(fill.bytes, pane.bytes, pane, "L5"), "PASS");
  assert.equal(await status(fill.bytes, await mutate(pane.bytes, SHEET, 'state="frozen"', 'state="frozen" zoomScale="2"'), pane, "L5"), "FAIL", "x:pane@zoomScale is not in the table");
  const dv = await s.addValidation(SH, { top: 7, left: 8, bottom: 8, right: 8 }, "a,b");
  assert.equal(await status(pane.bytes, await mutate(dv.bytes, SHEET, 'showErrorMessage="1"', 'showErrorMessage="1" errorTitle="x"'), dv, "L5"), "FAIL", "x:dataValidation@errorTitle is not in the table");
  // The same changes undeclared FAIL whatever the names table says.
  for (const [a, r] of [[orig, fill], [fill.bytes, pane], [pane.bytes, dv]] as const) assert.ok((await failed(a, r.bytes, { editSet: [] })).length > 0);
});

test("allowance N1 (key comment:<ref>): an edited note needs its key; another note's change FAILs", { skip: !exists(PC) }, async () => {
  const { orig, s } = await session(PC);
  const r = await s.note("Sheet1", { kind: "edit", ref: "A3", text: "new" });
  assert.deepEqual(await failed(orig, r.bytes, r), []);
  // An edit replaces the note's text only: the declared element is that text (text-only, declared
  // whole, as before f2), so the key is not what frees it; undeclared, it FAILs.
  assert.ok((await failed(orig, r.bytes, { editSet: [] })).length > 0, "undeclared");
  const also = await mutate(r.bytes, "xl/comments1.xml", "comment top row4 (index3)", "comment top row4 CHANGED");
  // The declared element is the edited note's <t>; a change in another note lies outside it.
  assert.ok((await failed(orig, also, r)).length > 0, "a second note changed");
  const add = await s.note("Sheet1", { kind: "add", ref: "C6", text: "x", author: "Sven Nissel" });
  const other = await mutate(add.bytes, "xl/comments1.xml", "comment top row1 (index0)", "comment top row1 CHANGED");
  assert.ok((await failed(r.bytes, other, add)).includes("L11"), "declaring comment:C6 does not free comment:A1");
});

test("allowance N2 (key author:<n>): a new author needs its key; renaming an old one FAILs", { skip: !exists(PC) }, async () => {
  const { orig, s } = await session(PC);
  const r = await s.note("Sheet1", { kind: "add", ref: "C6", text: "x", author: "New Person" });
  assert.deepEqual(r.editSet.find((e) => e.part === "xl/comments1.xml")?.changed, ["author:1", "comment:C6", "note:C6/New%20Person/x"]);
  assert.deepEqual(await failed(orig, r.bytes, r), []);
  assert.ok((await failed(orig, r.bytes, without(r, "xl/comments1.xml", "author:1"))).includes("L11"), "undeclared");
  const renamed = await mutate(r.bytes, "xl/comments1.xml", "<author>Sven Nissel</author>", "<author>Someone Else</author>");
  assert.ok((await failed(orig, renamed, r)).includes("L11"), "author:1 does not free author:0");
});

test("allowance N3 (key legacyDrawing): the first note's link needs its key; another sheet change FAILs", { skip: !exists(F012) }, async () => {
  const { orig, s } = await session(F012);
  const r = await s.note(SH, { kind: "add", ref: "H5", text: "x", author: "A" });
  assert.deepEqual(r.editSet.find((e) => e.part === SHEET)?.changed, ["legacyDrawing", "note:H5/A/x"]);
  assert.deepEqual(await failed(orig, r.bytes, r), []);
  assert.ok((await failed(orig, r.bytes, without(r, SHEET, "legacyDrawing"))).includes("L11"), "undeclared");
  const extra = await mutate(r.bytes, SHEET, 'defaultRowHeight="12"', 'defaultRowHeight="13"');
  assert.ok((await failed(orig, extra, r)).includes("L11"), "legacyDrawing does not free sheetFormatPr");
  const two = await mutate(r.bytes, SHEET, /<legacyDrawing r:id="rId1"\/>/, '<legacyDrawing r:id="rId1"/><legacyDrawingHF r:id="rId1"/>');
  assert.ok((await failed(orig, two, r)).length > 0, "a second drawing link is not the declared one");
});

test("allowance N4 (key vshape:<id>): a deleted note shape needs its key; deleting another shape FAILs", { skip: !exists(PC) }, async () => {
  const { orig, s } = await session(PC);
  const r = await s.note("Sheet1", { kind: "delete", ref: "A3" });
  const vml = r.editSet.find((e) => e.part === "xl/drawings/vmlDrawing1.vml")!;
  assert.deepEqual(vml.changed, ["vshape:_x0000_s1026"]);
  assert.deepEqual(await failed(orig, r.bytes, r), []);
  assert.ok((await failed(orig, r.bytes, without(r, vml.part, "vshape:_x0000_s1026"))).includes("L11"), "undeclared");
  // The comment of A3 deleted but the shape of A1 removed instead.
  const pkg = await openPackage(orig);
  const t = await pkg.readText(vml.part);
  const a1 = /<v:shape id="_x0000_s1025"[\s\S]*?<\/v:shape>/.exec(t)!;
  await pkg.editPart(vml.part, [{ start: a1.index, end: a1.index + a1[0].length, insert: "" }]);
  const ct = await pkg.readText("xl/comments1.xml");
  const c3 = /<comment ref="A3"[\s\S]*?<\/comment>/.exec(ct)!;
  await pkg.editPart("xl/comments1.xml", [{ start: c3.index, end: c3.index + c3[0].length, insert: "" }]);
  assert.ok((await failed(orig, await pkg.save(), r)).includes("L11"), "vshape:_x0000_s1026 does not free _x0000_s1025");
});

const viewerSkip = !process.env.OOXML_CHROMIUM || !exists(F012) ? "needs OOXML_CHROMIUM (viewer) and the fixtures" : false;

test("allowance N5 (L10 masks declared note cells): without the keys, or with another cell, L10 FAILs", { skip: viewerSkip }, async () => {
  const { orig, s } = await session(F012);
  const first = await s.note(SH, { kind: "add", ref: "C3", text: "x", author: "A" });
  assert.equal(await status(orig, first.bytes, first, "L10", true), "PASS", "the first note (added comments part) is masked");
  const r = await s.note(SH, { kind: "add", ref: "H5", text: "y", author: "A" });
  assert.equal(await status(first.bytes, r.bytes, r, "L10", true), "PASS");
  // Without the comment key the sheet is compared whole and the new red mark at H5 differs.
  assert.equal(await status(first.bytes, r.bytes, without(r, "xl/comments1.xml", "comment:H5"), "L10", true), "FAIL");
  // A key for another cell does not mask H5.
  const wrong: Decl = { ...r, editSet: r.editSet.map((e) => (e.part === "xl/comments1.xml" ? { ...e, changed: (e.changed ?? []).map((k) => (k === "comment:H5" ? "comment:B12" : k)) } : e)) };
  assert.equal(await status(first.bytes, r.bytes, wrong, "L10", true), "FAIL");
});
