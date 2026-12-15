// p-xlsx: every Apache POI test-data workbook opens or says why; the edits the POI sweep makes save and PASS.
// Each allowance added for it is tested both ways: the declared change PASSes, the undeclared one FAILs.
import { test } from "node:test";
import assert from "node:assert/strict";
import { Uint8ArrayReader, Uint8ArrayWriter, ZipReader, ZipWriter, type FileEntry } from "@zip.js/zip.js";
import { openPackage, readEntryData } from "@ooxml-editor/opc-patch";
import { checkRoundtrip, formatEdit } from "@ooxml-editor/roundtrip-harness/dist/src/check.js";
import { XlsxEditSession, type EditResult } from "../src/session.js";
import { bytesProblem, openProblem } from "../src/open-problem.js";
import { InProcessEngine, CORPUS, POI, read, exists } from "./helpers.js";

const F012 = `${CORPUS}/xlsx-012-formulas-names.xlsx`;
const skip = !exists(F012);

async function fails(before: Uint8Array, after: Uint8Array, r: Pick<EditResult, "editSet" | "addedParts" | "removedParts">): Promise<string[]> {
  const rows = await checkRoundtrip(before, after, { edits: r.editSet, added: r.addedParts ?? [], removed: r.removedParts ?? [], reopen: false });
  return rows.filter((x) => x.status === "FAIL").map((x) => `${x.id}: ${x.detail.slice(0, 300)}`);
}
const openS = async (bytes: Uint8Array) => XlsxEditSession.open(bytes, new InProcessEngine());
/** Opening fails, and openProblem (what the page shows) says `re`. */
async function refusesOpen(bytes: Uint8Array, re: RegExp, label = ""): Promise<void> {
  const e = await openS(bytes).then(
    (s) => (s.dispose(), null),
    (x: unknown) => x,
  );
  assert.ok(e, `${label} opened`);
  assert.match(openProblem(bytes, e) ?? String(e), re, label);
}

/** Rewrite a package's entries: names through `rename`, flag bits of central records through `flags`. */
async function rezip(bytes: Uint8Array, rename: (n: string) => string): Promise<Uint8Array> {
  const w = new ZipWriter(new Uint8ArrayWriter(), { zip64: false, dataDescriptor: false, extendedTimestamp: false });
  for (const e of await new ZipReader(new Uint8ArrayReader(bytes)).getEntries()) {
    if (e.directory) continue;
    await w.add(rename(e.filename), new Uint8ArrayReader(await readEntryData(e as FileEntry, { checkCrc32: true })), { level: 6 });
  }
  return w.close();
}
/** Set `bits` in the general purpose flags of every central directory record (PK\1\2, flags at +8). */
function setCentralFlags(bytes: Uint8Array, bits: number): Uint8Array {
  const b = bytes.slice();
  for (let i = 0; i + 10 < b.length; i++)
    if (b[i] === 0x50 && b[i + 1] === 0x4b && b[i + 2] === 0x01 && b[i + 3] === 0x02) {
      const f = b[i + 8]! | (b[i + 9]! << 8) | bits;
      b[i + 8] = f & 0xff;
      b[i + 9] = f >> 8;
    }
  return b;
}

test("p-xlsx open problems: encrypted, legacy, not a ZIP, damaged, XML bomb, duplicate parts say so", { skip }, async () => {
  const ole = new Uint8Array(4096);
  ole.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
  assert.match(bytesProblem(ole)!, /old binary Excel file/);
  const name = "EncryptionInfo";
  for (let k = 0; k < name.length; k++) ole[600 + 2 * k] = name.charCodeAt(k);
  assert.match(bytesProblem(ole)!, /encrypted \(password-protected\)/);
  assert.match(bytesProblem(new TextEncoder().encode("hello"))!, /not an \.xlsx file/);
  assert.match(bytesProblem(new Uint8Array())!, /empty/);
  const good = read(F012);
  assert.equal(bytesProblem(good), null);
  // A failed open, put in words by openProblem as the page does.
  await refusesOpen(ole, /encrypted/);
  await refusesOpen(good.slice(0, good.length - 200), /The file is damaged: its ZIP structure is broken/);
  assert.match(openProblem(good, new Error("11:115: undefined entity."))!, /XML bomb/);
  assert.match(openProblem(good, new Error("2:9: text data outside of root node."))!, /not well-formed XML/);
  assert.equal(openProblem(good, new Error("something else")), null);
  // Two entries whose names differ only in case are two names for one part (OPC): refused, as POI refuses
  // duplicate-filename-case-insensitive.xlsx.
  const dup = await rezip(good, (n) => (n === "xl/styles.xml" ? "xl/Styles.xml" : n));
  const w = new ZipWriter(new Uint8ArrayWriter());
  for (const e of await new ZipReader(new Uint8ArrayReader(dup)).getEntries()) await w.add(e.filename, new Uint8ArrayReader(await readEntryData(e as FileEntry, {})));
  await w.add("xl/styles.xml", new Uint8ArrayReader(new TextEncoder().encode("<styleSheet/>")));
  await refusesOpen(await w.close(), /two parts named xl\/styles\.xml/);
});

test("p-xlsx the POI files POI marks broken or encrypted say why; the two it opens open", { skip: !exists(`${POI}/58616.xlsx`) }, async () => {
  for (const [f, why] of [
    ["58616.xlsx", /encrypted/],
    ["protected_passtika.xlsx", /encrypted/],
    ["poc-xmlbomb.xlsx", /XML bomb/],
    ["54764.xlsx", /XML bomb/],
    ["xlsx-corrupted.xlsx", /not well-formed XML/],
    ["duplicate-filename.xlsx", /two parts named/],
    ["deep-data.xlsx", /ZIP structure is broken/],
  ] as const)
    await refusesOpen(read(`${POI}/${f}`), why, f);
  for (const f of ["49609.xlsx", "56957.xlsx"]) (await openS(read(`${POI}/${f}`))).dispose();
});

test("p-xlsx a local header that leaves out only the UTF-8 name flag is read; any other mismatch is not", { skip }, async () => {
  const good = read(F012);
  // Central records say "UTF-8 names" (bit 11), local headers do not (POI 56957.xlsx): same names, same data.
  const lang = setCentralFlags(good, 0x800);
  const s = await openS(lang);
  const r = await s.edit((await s.sheetNames())[0]!, "A1", "x");
  assert.deepEqual(await fails(lang, r.bytes, r), [], r.editSet.map(formatEdit).join(" "));
  // A data-descriptor bit set only in the central records is a real ambiguity: still refused.
  await refusesOpen(setCentralFlags(good, 0x8), /damaged|Ambiguous/);
});

test("p-xlsx ZIP names with backslashes and a lower-case [content_types].xml (POI 49609) edit and add a sheet", { skip }, async () => {
  const orig = await rezip(read(F012), (n) => (n === "[Content_Types].xml" ? "[content_types].xml" : n.replace(/\//g, "\\")));
  const s = await openS(orig);
  const sh = (await s.sheetNames())[0]!;
  const r1 = await s.edit(sh, "A1", "x");
  assert.ok(r1.editSet.every((e) => e.part.includes("\\")), r1.editSet.map(formatEdit).join(" "));
  assert.deepEqual(await fails(orig, r1.bytes, r1), []);
  const r2 = await s.sheetAction({ kind: "add" });
  assert.deepEqual(await fails(r1.bytes, r2.bytes, r2), [], r2.editSet.map(formatEdit).join(" "));
  // L12 still sees the package as OPC does: the new sheet without its relationship FAILs (an orphan part).
  const relsPart = r2.editSet.find((e) => e.part.endsWith("workbook.xml.rels"))!.part;
  assert.ok(relsPart.includes("\\"), relsPart);
  const pkg = await openPackage(r2.bytes);
  const t = await pkg.readText(relsPart);
  const at = t.lastIndexOf("<Relationship ");
  await pkg.editPart(relsPart, [{ start: at, end: t.indexOf("/>", at) + 2, insert: "" }]);
  assert.ok((await fails(r1.bytes, await pkg.save(), r2)).some((x) => x.startsWith("L12")), "the relationship removed still passes");
});

test("p-xlsx deleting the last formula of the workbook takes the calcChain out", { skip: !exists(`${POI}/63934.xlsx`) }, async () => {
  const orig = read(`${POI}/63934.xlsx`);
  const s = await openS(orig);
  const r = await s.fill((await s.sheetNames())[0]!, { top: 2, left: 1, bottom: 2, right: 4 }, "right");
  assert.deepEqual(r.removedParts, ["xl/calcChain.xml"]);
  assert.deepEqual(await fails(orig, r.bytes, r), [], r.editSet.map(formatEdit).join(" "));
  // Without the removed part, or without the relationship's key, it FAILs.
  assert.notDeepEqual(await fails(orig, r.bytes, { ...r, removedParts: [] }), []);
  const noRel = r.editSet.map((e) => (e.part.endsWith(".rels") ? { ...e, changed: [] } : e));
  assert.notDeepEqual(await fails(orig, r.bytes, { ...r, editSet: noRel }), []);
  assert.deepEqual(await s.undo(), orig);
});

test("p-xlsx a sheet goes with the parts only it reaches (drawing, notes, VML, printer settings)", { skip: !exists(`${POI}/48539.xlsx`) }, async () => {
  const orig = read(`${POI}/48539.xlsx`);
  const s = await openS(orig);
  const r = await s.sheetAction({ kind: "delete", sheet: (await s.sheetNames())[0]! });
  for (const p of ["xl/comments1.xml", "xl/drawings/vmlDrawing1.vml"]) assert.ok(r.removedParts!.includes(p), p);
  assert.deepEqual(await fails(orig, r.bytes, r), [], r.editSet.map(formatEdit).join(" "));
  // A part the sheet owned, left in the package: L12 finds it unreachable.
  assert.notDeepEqual(await fails(orig, r.bytes, { ...r, removedParts: r.removedParts!.filter((p) => p !== "xl/comments1.xml") }), []);
});

test("p-xlsx pictures follow a row or column op; the anchors key allows only that", { skip: !exists(`${POI}/picture.xlsx`) }, async () => {
  const orig = read(`${POI}/picture.xlsx`);
  const s = await openS(orig);
  const sh = (await s.sheetNames())[0]!;
  const r = await s.structural({ axis: "col", sheet: sh, at: 1, count: 1, delete: false });
  const d = r.editSet.find((e) => e.part === "xl/drawings/drawing1.xml")!;
  assert.deepEqual(d.changed, ["anchors:col:1:1"]);
  assert.deepEqual(await fails(orig, r.bytes, r), [], r.editSet.map(formatEdit).join(" "));
  // The same save with the drawing undeclared, or declared for another op, FAILs.
  assert.notDeepEqual(await fails(orig, r.bytes, { editSet: r.editSet.filter((e) => e !== d) }), []);
  assert.notDeepEqual(await fails(orig, r.bytes, { editSet: r.editSet.map((e) => (e === d ? { ...e, changed: ["anchors:col:1:2"] } : e)) }), []);
  // An anchor moved one column too far under the right key FAILs.
  const pkg = await openPackage(r.bytes);
  const t = await pkg.readText(d.part);
  const m = /<xdr:col>(\d+)<\/xdr:col>/.exec(t)!;
  await pkg.editPart(d.part, [{ start: m.index, end: m.index + m[0].length, insert: `<xdr:col>${Number(m[1]) + 1}</xdr:col>` }]);
  assert.ok((await fails(orig, await pkg.save(), r)).some((x) => /anchors the col op moves/.test(x)));
  // A picture whose rows go is squashed to the band's start (offset 0), as Excel does; the harness replays that.
  await s.undo();
  const t0 = await (await openPackage(orig)).readText(d.part);
  const row = Number(/<xdr:from>[\s\S]*?<xdr:row>(\d+)<\/xdr:row>/.exec(t0)![1]);
  const r2 = await s.structural({ axis: "row", sheet: sh, at: row + 1, count: 1, delete: true });
  assert.deepEqual(await fails(orig, r2.bytes, r2), [], r2.editSet.map(formatEdit).join(" "));
});

test("p-xlsx POI sweep fixes: row 0 dimension, a cell style past cellStyleXfs, a new row before a changed one", { skip: !exists(`${POI}/poc-shared-strings.xlsx`) }, async () => {
  {
    const orig = read(`${POI}/poc-shared-strings.xlsx`);
    const s = await openS(orig);
    const r = await s.edit((await s.sheetNames())[0]!, "D2", "=A1&\"x\"");
    assert.deepEqual(await fails(orig, r.bytes, r), []);
  }
  if (exists(`${POI}/no_drawing_patriarch.xlsx`)) {
    const orig = read(`${POI}/no_drawing_patriarch.xlsx`);
    const s = await openS(orig);
    const r = await s.setStyle((await s.sheetNames())[0]!, { top: 1, left: 1, bottom: 1, right: 4 }, { bold: true });
    assert.deepEqual(await fails(orig, r.bytes, r), []);
  }
  if (exists(`${POI}/59021.xlsx`)) {
    const orig = read(`${POI}/59021.xlsx`);
    const s = await openS(orig);
    const sh = (await s.sheetNames())[0]!;
    const r0 = await s.setRowHeight(sh, 3, 3, 30);
    const r = await s.setRowHeight(sh, 2, 3, 22);
    assert.deepEqual(await fails(r0.bytes, r.bytes, r), []);
  }
});

/** The same save with one part's declaration replaced by `changed` (or dropped when null). */
const redeclare = (r: EditResult, part: string, changed: string[] | null) => ({
  ...r,
  editSet: changed === null ? r.editSet.filter((e) => e.part !== part) : r.editSet.map((e) => (e.part === part ? { ...e, changed } : e)),
});
/** `bytes` with the first match of `re` in `part` replaced. */
async function tamper(bytes: Uint8Array, part: string, re: RegExp, to: (m: RegExpExecArray) => string): Promise<Uint8Array> {
  const pkg = await openPackage(bytes);
  const t = await pkg.readText(part);
  const m = re.exec(t)!;
  await pkg.editPart(part, [{ start: m.index, end: m.index + m[0].length, insert: to(m) }]);
  return pkg.save();
}

test("p-xlsx notes follow a row op: comment ref and VML cell move under their own keys", { skip: !exists(`${POI}/48539.xlsx`) }, async () => {
  const orig = read(`${POI}/48539.xlsx`);
  const s = await openS(orig);
  const r = await s.structural({ axis: "row", sheet: (await s.sheetNames())[0]!, at: 1, count: 2, delete: false });
  const c = r.editSet.find((e) => e.part === "xl/comments1.xml")!;
  assert.deepEqual(c.changed, ["comment:D10", "comment:D12"]);
  assert.ok(r.editSet.some((e) => e.part === "xl/drawings/vmlDrawing1.vml" && e.changed?.includes("vshape:_x0000_s1025")));
  assert.deepEqual(await fails(orig, r.bytes, r), [], r.editSet.map(formatEdit).join(" "));
  assert.notDeepEqual(await fails(orig, r.bytes, redeclare(r, "xl/comments1.xml", null)), []);
  assert.notDeepEqual(await fails(orig, r.bytes, redeclare(r, "xl/drawings/vmlDrawing1.vml", null)), []);
});

test("p-xlsx charts that read the sheet follow a row op; chartrefs replays it and allows nothing else", { skip: !exists(`${POI}/WithTwoCharts.xlsx`) }, async () => {
  const orig = read(`${POI}/WithTwoCharts.xlsx`);
  const s = await openS(orig);
  const sh = (await s.sheetNames())[0]!;
  const r = await s.structural({ axis: "row", sheet: sh, at: 1, count: 2, delete: false });
  const ch = r.editSet.find((e) => /charts\/chart\d+\.xml$/.test(e.part))!;
  assert.deepEqual(ch.changed, [`chartrefs:row:1:2:${sh}`]);
  assert.deepEqual(await fails(orig, r.bytes, r), [], r.editSet.map(formatEdit).join(" "));
  assert.notDeepEqual(await fails(orig, r.bytes, redeclare(r, ch.part, null)), [], "undeclared");
  assert.notDeepEqual(await fails(orig, r.bytes, redeclare(r, ch.part, [`chartrefs:row:1:3:${sh}`])), [], "another op");
  const off = await tamper(r.bytes, ch.part, /\$(\d+)</, (m) => `$${Number(m[1]) + 1}<`);
  assert.ok((await fails(orig, off, r)).some((x) => /chart formula .* became/.test(x)), "a reference one row off");
  const title = await tamper(r.bytes, ch.part, /<c:v>[^<]*<\/c:v>/, () => "<c:v>99</c:v>");
  assert.ok((await fails(orig, title, r)).some((x) => /outside its chart formulas/.test(x)), "a cached value changed");
  // A range the op deletes whole stays refused (Excel writes #REF! into the chart).
  await s.undo();
  await assert.rejects(s.structural({ axis: "col", sheet: sh, at: 1, count: 1, delete: true }), /#REF!/);
});

test("p-xlsx tables follow a row op and grow when it is inside them; columns inside are refused", { skip: !exists(`${POI}/56274.xlsx`) }, async () => {
  const orig = read(`${POI}/56274.xlsx`);
  const s = await openS(orig);
  const sh = (await s.sheetNames())[0]!;
  // A row inside the table, under its header: the table grows.
  const top = Number(/<table\b[^>]*\sref="[A-Z]+(\d+):/.exec(await (await openPackage(orig)).readText("xl/tables/table1.xml"))![1]);
  const r = await s.structural({ axis: "row", sheet: sh, at: top + 1, count: 1, delete: false });
  const t = r.editSet.find((e) => e.part === "xl/tables/table1.xml")!;
  assert.deepEqual(t.changed, [`tables:row:${top + 1}:1`]);
  assert.deepEqual(await fails(orig, r.bytes, r), [], r.editSet.map(formatEdit).join(" "));
  assert.notDeepEqual(await fails(orig, r.bytes, redeclare(r, t.part, null)), [], "undeclared");
  assert.notDeepEqual(await fails(orig, r.bytes, redeclare(r, t.part, [`tables:row:${top + 1}:3`])), [], "another op");
  const wrong = await tamper(r.bytes, t.part, /(<table\b[^>]*\sref=")([A-Z]+\d+:[A-Z]+)(\d+)"/, (m) => `${m[1]}${m[2]}${Number(m[3]) + 1}"`);
  assert.ok((await fails(orig, wrong, r)).some((x) => /not what the row op gives/.test(x)));
  await s.undo();
  await assert.rejects(s.structural({ axis: "col", sheet: sh, at: 2, count: 1, delete: false }), /inside a table/);
});

test("p-xlsx the first note on a sheet with no r: namespace declares it on legacyDrawing; nowhere else", { skip: !exists(`${POI}/49609.xlsx`) }, async () => {
  const orig = read(`${POI}/49609.xlsx`);
  const s = await openS(orig);
  const r = await s.note((await s.sheetNames())[0]!, { kind: "add", ref: "AD220", text: "n", author: "S" });
  const sheet = r.editSet.find((e) => e.changed?.includes("legacyDrawing"))!;
  assert.deepEqual(await fails(orig, r.bytes, r), [], r.editSet.map(formatEdit).join(" "));
  // Without the key: L5 (the namespace) and L11 (the element) FAIL.
  assert.ok((await fails(orig, r.bytes, redeclare(r, sheet.part, []))).some((x) => x.startsWith("L5")));
  // With the key, another element gaining an r:id still FAILs.
  const other = await tamper(r.bytes, sheet.part, /<pageMargins\b/, () => `<pageMargins xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId9"`);
  assert.notDeepEqual(await fails(orig, other, r), []);
});

test("p-xlsx the first format in a workbook with no styles part adds Excel's default stylesheet", { skip: !exists(`${POI}/56278.xlsx`) }, async () => {
  const orig = read(`${POI}/56278.xlsx`);
  const s = await openS(orig);
  const r = await s.setStyle((await s.sheetNames())[0]!, { top: 1, left: 1, bottom: 1, right: 4 }, { bold: true });
  assert.deepEqual(r.addedParts, ["xl/styles.xml"]);
  assert.deepEqual(await fails(orig, r.bytes, r), [], r.editSet.map(formatEdit).join(" "));
  assert.notDeepEqual(await fails(orig, r.bytes, { ...r, addedParts: [] }), [], "the part undeclared");
  assert.notDeepEqual(await fails(orig, r.bytes, { ...r, editSet: r.editSet.filter((e) => !e.part.endsWith(".rels")) }), [], "the relationship undeclared");
  assert.deepEqual(await s.undo(), orig);
});

test("p-xlsx XML-mapped cells follow a row op; a note on a deleted column goes with it", { skip: !exists(`${POI}/55926.xlsx`) }, async () => {
  {
    const orig = read(`${POI}/55926.xlsx`);
    const s = await openS(orig);
    const r = await s.structural({ axis: "row", sheet: (await s.sheetNames())[0]!, at: 1, count: 2, delete: false });
    const x = r.editSet.find((e) => e.part === "xl/tables/tableSingleCells1.xml")!;
    assert.deepEqual(x.changed, ["xmlcells:row:1:2"]);
    assert.deepEqual(await fails(orig, r.bytes, r), [], r.editSet.map(formatEdit).join(" "));
    assert.notDeepEqual(await fails(orig, r.bytes, redeclare(r, x.part, null)), [], "undeclared");
    const wrong = await tamper(r.bytes, x.part, /(<singleXmlCell\b[^>]*\sr="[A-Z]+)(\d+)"/, (m) => `${m[1]}${Number(m[2]) + 1}"`);
    assert.ok((await fails(orig, wrong, r)).some((y) => /singleXmlCell r .* became/.test(y)));
  }
  if (exists(`${POI}/55814.xlsx`)) {
    const orig = read(`${POI}/55814.xlsx`);
    const s = await openS(orig);
    const r = await s.structural({ axis: "col", sheet: (await s.sheetNames())[0]!, at: 1, count: 1, delete: true });
    const c = r.editSet.find((e) => /comments\d*\.xml$/.test(e.part))!;
    assert.ok(!(await (await openPackage(r.bytes)).readText(c.part)).includes(`ref="${c.changed![0]!.slice(8)}"`));
    assert.deepEqual(await fails(orig, r.bytes, r), [], r.editSet.map(formatEdit).join(" "));
    assert.notDeepEqual(await fails(orig, r.bytes, redeclare(r, c.part, null)), []);
  }
});

test("p-xlsx a defined name left as #REF!$A$2 by a sheet delete does not stop a later row op", { skip: !exists(`${POI}/WithVariousData.xlsx`) }, async () => {
  const orig = read(`${POI}/WithVariousData.xlsx`);
  const s = await openS(orig);
  const r1 = await s.sheetAction({ kind: "delete", sheet: "Sheet1" });
  assert.match(await (await openPackage(r1.bytes)).readText("xl/workbook.xml"), /#REF!\$A\$2:\$A\$7/);
  const r2 = await s.structural({ axis: "row", sheet: (await s.sheetNames())[0]!, at: 3, count: 1, delete: false });
  assert.deepEqual(await fails(r1.bytes, r2.bytes, r2), [], r2.editSet.map(formatEdit).join(" "));
  assert.match(await (await openPackage(r2.bytes)).readText("xl/workbook.xml"), /#REF!\$A\$2:\$A\$7/);
});

test("p-xlsx a new row on a sheet whose unwritten rows are hidden (zeroHeight) stays hidden", { skip: !exists(`${POI}/ExcelTables.xlsx`) }, async () => {
  const s = await openS(read(`${POI}/ExcelTables.xlsx`));
  const sh = (await s.sheetNames())[0]!;
  const orig = (await s.structural({ axis: "row", sheet: sh, at: 1, count: 2, delete: false })).bytes; // row 1 is now unwritten
  const r = await s.edit(sh, "A1", "Head");
  assert.match(await (await openPackage(r.bytes)).readText("xl/worksheets/sheet1.xml"), /<row r="1" hidden="1">/);
  assert.deepEqual(await fails(orig, r.bytes, r), [], r.editSet.map(formatEdit).join(" "));
});
