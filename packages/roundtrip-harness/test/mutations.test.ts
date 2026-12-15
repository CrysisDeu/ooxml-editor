// Deliberately bad saves the harness must catch, after the independent review
// of main @ 77577b0 (its evidence/mutate.mjs and mut2.mjs, M1-M13), plus good
// saves that must still pass. Public fixtures only; no browser (L1-L7, L11, L12).
import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { TextReader, Uint8ArrayReader, Uint8ArrayWriter, ZipReader, ZipWriter } from "@zip.js/zip.js";
import { indexXml, openPackage, type TextEdit, type XmlIndex } from "@ooxml-editor/opc-patch";
import { checkRoundtrip, parseEdit, type CheckOptions, type RuleResult } from "../src/check.js";

const FIX = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../../../opc-patch/test/fixtures");
const read = (f: string) => new Uint8Array(fs.readFileSync(path.join(FIX, f)));
const S1 = "ppt/slides/slide1.xml";

async function edited(file: string, part: string, fn: (t: string, idx: XmlIndex) => TextEdit[]): Promise<Uint8Array> {
  const pkg = await openPackage(read(file));
  const t = await pkg.readText(part);
  await pkg.editPart(part, fn(t, indexXml(t)));
  return pkg.save();
}
const at = (t: string, from: string, to: string): TextEdit => {
  const i = t.indexOf(from);
  if (i < 0) throw new Error(`not found: ${from}`);
  return { start: i, end: i + from.length, insert: to };
};
/** Keep every entry (compressed bytes copied) except `drop`, add `extra` at the end. */
async function addRemove(bytes: Uint8Array, extra: Record<string, string>, drop: string[]): Promise<Uint8Array> {
  const w = new ZipWriter(new Uint8ArrayWriter(), { dataDescriptor: false });
  for (const e of await new ZipReader(new Uint8ArrayReader(bytes)).getEntries()) {
    if (e.directory || drop.includes(e.filename)) continue;
    const raw = await e.getData!(new Uint8ArrayWriter(), { passThrough: true });
    await w.add(e.filename, new Uint8ArrayReader(raw), { passThrough: true, entry: e, uncompressedSize: e.uncompressedSize, crc32: e.signature });
  }
  for (const [n, t] of Object.entries(extra)) await w.add(n, new TextReader(t));
  return w.close();
}
type Opt = Omit<Partial<CheckOptions>, "edits"> & { edits?: string[] };
async function rules(file: string, saved: Uint8Array, opt: Opt = {}) {
  const rows = await checkRoundtrip(read(file), saved, { ...opt, edits: (opt.edits ?? []).map(parseEdit), reopen: false } as CheckOptions);
  return { rows, fails: rows.filter((r) => r.status === "FAIL").map((r) => r.id.split(" ")[0]!), get: (id: string) => rows.find((r) => r.id.startsWith(id + " ")) as RuleResult };
}

test("M1-M4, M10: changes outside the declaration fail (unchanged behaviour)", async () => {
  assert.ok((await rules("pptx-007-group-connectors.pptx", await addRemove(read("pptx-007-group-connectors.pptx"), {}, ["ppt/theme/theme1.xml"]))).fails.includes("L1"));
  const m2 = await edited("pptx-008-placeholders.pptx", "ppt/presentation.xml", (t, idx) => {
    const el = idx.elements.find((e) => e.name === "p:sldSz")!;
    const m = /^<p:sldSz (\S+="[^"]*") (\S+="[^"]*")(.*)$/s.exec(t.slice(el.start, el.end))!;
    return [{ start: el.start, end: el.end, insert: `<p:sldSz ${m[2]} ${m[1]}${m[3]}` }];
  });
  assert.ok((await rules("pptx-008-placeholders.pptx", m2)).fails.includes("L2"));
  const m3 = await edited("pptx-008-placeholders.pptx", "ppt/slideMasters/slideMaster1.xml", (t) => [at(t, /<a:schemeClr val="[^"]*"\/>/.exec(t)![0], '<a:srgbClr val="000000"/>')]);
  assert.ok((await rules("pptx-008-placeholders.pptx", m3)).fails.includes("L2"));
  assert.ok((await rules("pptx-008-placeholders.pptx", await addRemove(read("pptx-008-placeholders.pptx"), { "ppt/extra.xml": "<x/>" }, []))).fails.includes("L1"));
});

test("M5: a text edit that also rewrites every run's formatting fails L11", async () => {
  const m5 = await edited("pptx-007-group-connectors.pptx", S1, (t, idx) => {
    const tb = idx.elements.find((e) => e.name === "p:txBody" && t.slice(e.start, e.end).includes("<a:t>"))!;
    const body = t.slice(tb.start, tb.end);
    const nb = body.replace(/<a:t>([^<]*)<\/a:t>/, "<a:t>$1 EDIT</a:t>").replace(/<a:rPr[^>]*\/>/g, '<a:rPr><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:rPr>').replace(/<a:rPr([^>]*)>/g, "<a:rPr>");
    return [{ start: tb.start, end: tb.end, insert: nb }];
  });
  const r = await rules("pptx-007-group-connectors.pptx", m5, { edits: [`${S1}#p:txBody`] });
  assert.equal(r.get("L11").status, "FAIL", r.get("L11").detail);
  assert.match(r.get("L11").detail, /property elements not copied/);
});

test("M6: declaring p:spTree does not let other shapes move or vanish", async () => {
  const m6 = await edited("pptx-007-group-connectors.pptx", S1, (t, idx) => {
    const tree = idx.elements.find((e) => e.name === "p:spTree")!;
    const s = t.slice(tree.start, tree.end).replace(/<a:off x="(\d+)"/g, (_m, x) => `<a:off x="${+x + 500000}"`).replace(/<p:cxnSp>[\s\S]*?<\/p:cxnSp>/, "");
    return [{ start: tree.start, end: tree.end, insert: s }];
  });
  for (const d of [`${S1}#p:spTree`, `${S1}#p:spTree{shape:2}`]) {
    const r = await rules("pptx-007-group-connectors.pptx", m6, { edits: [d] });
    assert.equal(r.get("L11").status, "FAIL", `${d}: ${r.get("L11").detail}`);
  }
});

test("M7: declaring sheetData does not let an unrelated cell change", async () => {
  let other = "";
  const m7 = await edited("xlsx-012-formulas-names.xlsx", "xl/worksheets/sheet1.xml", (t) => {
    const m = /<c r="([A-Z]+\d+)"[^>]*><f>[^<]*<\/f>(<v>[^<]*<\/v>)?<\/c>/.exec(t)!;
    other = m[1]!;
    return [at(t, m[0], `<c r="${m[1]}"><v>999</v></c>`)];
  });
  for (const d of ["xl/worksheets/sheet1.xml#sheetData", "xl/worksheets/sheet1.xml#sheetData{cell:C7}"]) {
    const r = await rules("xlsx-012-formulas-names.xlsx", m7, { edits: [d] });
    assert.equal(r.get("L11").status, "FAIL", r.get("L11").detail);
    assert.match(r.get("L11").detail, new RegExp(`cell:${other}`));
  }
});

test("M8: a rewritten existing shared string fails, declared as root or as append-only", async () => {
  const m8 = await edited("xlsx-001-number-formats.xlsx", "xl/sharedStrings.xml", (t) => {
    const m = /<t[^>]*>([^<]+)<\/t>/.exec(t)!;
    return [at(t, m[0], m[0].replace(m[1]!, "WRONG"))];
  });
  for (const d of ["xl/sharedStrings.xml#sst", "xl/sharedStrings.xml#sst+"]) {
    const r = await rules("xlsx-001-number-formats.xlsx", m8, { edits: [d] });
    assert.equal(r.get("L11").status, "FAIL", `${d}: ${r.get("L11").detail}`);
  }
});

test("M9, M11, M12, M13: declared added/removed parts must leave a consistent package (L12)", async () => {
  const cases: [string, Record<string, string>, string[], Opt][] = [
    ["xlsx-014-sheets-tabs.xlsx", { "xl/worksheets/sheet9.xml": '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>' }, [], { added: ["xl/worksheets/sheet9.xml"] }],
    ["xlsx-012-formulas-names.xlsx", { "xl/media/evil.xml": "<x/>" }, [], { added: ["xl/media/evil.xml"] }],
    ["xlsx-012-formulas-names.xlsx", {}, ["xl/styles.xml"], { removed: ["xl/styles.xml"] }],
    ["pptx-008-placeholders.pptx", {}, ["ppt/theme/theme1.xml"], { removed: ["ppt/theme/theme1.xml"] }],
  ];
  for (const [f, extra, drop, opt] of cases) {
    const r = await rules(f, await addRemove(read(f), extra, drop), opt);
    assert.equal(r.get("L1").status, "PASS", `${f}: the entry list itself matches the declaration`);
    assert.equal(r.get("L12").status, "FAIL", `${f} ${JSON.stringify(opt)}: ${r.get("L12").detail}`);
  }
});

test("good saves still pass L11 and L12", async () => {
  // a text edit inside one a:t, declared as the PPTX editor declares it
  const t1 = await edited("pptx-007-group-connectors.pptx", S1, (t) => [at(t, "<a:t>Groups and connectors</a:t>", "<a:t>Groups and connectors, edited</a:t>")]);
  let r = await rules("pptx-007-group-connectors.pptx", t1, { edits: [`${S1}#p:txBody{p:1}`] });
  assert.deepEqual(r.fails, [], JSON.stringify(r.rows));
  // the same change declared through the shape tree, naming the shape's text body and paragraph
  r = await rules("pptx-007-group-connectors.pptx", t1, { edits: [`${S1}#p:spTree{shape:2/txBody,shape:2/p:1}`] });
  assert.deepEqual(r.fails, [], JSON.stringify(r.rows));
  // a text body declared without the paragraph it changed fails
  r = await rules("pptx-007-group-connectors.pptx", t1, { edits: [`${S1}#p:txBody`] });
  assert.deepEqual(r.fails, ["L11"], JSON.stringify(r.rows));
  // a move: only a:off of shape 2
  const g = await edited("pptx-007-group-connectors.pptx", S1, (t) => [at(t, '<a:off x="457200" y="457200"/>', '<a:off x="557200" y="457200"/>')]);
  for (const d of [`${S1}#p:spPr{xfrm}`, `${S1}#p:spTree{shape:2/xfrm}`, `${S1}#p:spTree{shape:2}`]) {
    r = await rules("pptx-007-group-connectors.pptx", g, { edits: [d] });
    assert.deepEqual(r.fails, [], `${d}: ${JSON.stringify(r.rows)}`);
  }
  // but the same move declared as a different shape fails
  r = await rules("pptx-007-group-connectors.pptx", g, { edits: [`${S1}#p:spTree{shape:3}`] });
  assert.deepEqual(r.fails, ["L11"]);
  // a shared string appended at the end, declared append-only (the counts follow, as the editor
  // writes them: review 11's V10 is uniqueCount left behind)
  const s = await edited("xlsx-001-number-formats.xlsx", "xl/sharedStrings.xml", (t) => [at(t, 'count="34" uniqueCount="34"', 'count="35" uniqueCount="35"'), at(t, "</sst>", "<si><t>new</t></si></sst>")]);
  r = await rules("xlsx-001-number-formats.xlsx", s, { edits: ["xl/sharedStrings.xml#sst+"] });
  assert.deepEqual(r.fails, [], JSON.stringify(r.rows));
  // one cell value, declared by its key
  const c = await edited("xlsx-012-formulas-names.xlsx", "xl/worksheets/sheet1.xml", (t) => {
    const m = /<c r="C7"[^>]*>[\s\S]*?<\/c>/.exec(t)!;
    return [at(t, m[0], m[0].replace(/<v>[^<]*<\/v>/, "<v>123</v>"))];
  });
  r = await rules("xlsx-012-formulas-names.xlsx", c, { edits: ["xl/worksheets/sheet1.xml#sheetData{cell:C7}"] });
  assert.deepEqual(r.fails, [], JSON.stringify(r.rows));
});

test("DOCX paragraphs (L11): declared paragraphs may change, the others must stay", async () => {
  const f = "docx-002-tab-stops-indents.docx", D = "word/document.xml";
  const pkg0 = await openPackage(read(f));
  const xml = await pkg0.readText(D);
  const idx = indexXml(xml);
  const paras = idx.elements.filter((e) => e.name === "w:p" && e.contentEnd > e.contentStart && xml.slice(e.start, e.end).includes("<w:t"));
  const p0 = paras[0]!, p1 = paras[1]!;
  const all = idx.elements.filter((e) => e.name === "w:p");
  const n0 = all.indexOf(p0), n1 = all.indexOf(p1);
  const tIn = (p: typeof p0) => { const t = idx.elements.find((e) => e.name === "w:t" && e.start > p.start && e.end < p.end)!; return t; };
  // one character typed into the first paragraph's text
  const typed = await edited(f, D, () => { const t = tIn(p0); return [{ start: t.contentEnd, end: t.contentEnd, insert: "X" }]; });
  for (const d of [`${D}#w:p`, `${D}#w:body{p:${n0}}`]) {
    const r = await rules(f, typed, { edits: [d] });
    assert.equal(r.get("L11").status, "PASS", `${d}: ${r.get("L11").detail}`);
  }
  let r = await rules(f, typed, { edits: [`${D}#w:body`] });
  assert.equal(r.get("L11").status, "FAIL", "a body declaration without keys is too wide");
  assert.match(r.get("L11").detail, new RegExp(`p:${n0}`));
  // Enter: a new paragraph after the first, declared with p:+1
  // (the new paragraph copies the split one's properties, as the editor does)
  const split = await edited(f, D, () => [{ start: p0.end, end: p0.end, insert: xml.slice(p0.start, p0.end) }]);
  r = await rules(f, split, { edits: [`${D}#w:body{p:+1}`] });
  assert.equal(r.get("L11").status, "PASS", r.get("L11").detail);
  // the same typed change, but a second (undeclared) paragraph also rewritten
  const both = await edited(f, D, () => { const a = tIn(p0), b = tIn(p1); return [{ start: a.contentEnd, end: a.contentEnd, insert: "X" }, { start: b.contentStart, end: b.contentEnd, insert: "WRONG" }]; });
  r = await rules(f, both, { edits: [`${D}#w:body{p:${n0}}`] });
  assert.equal(r.get("L11").status, "FAIL");
  assert.match(r.get("L11").detail, new RegExp(`p:${n1}`));
  void n1;
});

test("H1: column widths are keyed by col@min; an undeclared col change fails", async () => {
  const f = "xlsx-012-formulas-names.xlsx", S = "xl/worksheets/sheet1.xml";
  const wider = await edited(f, S, (t) => [at(t, '<col min="2" max="2" width="12"', '<col min="2" max="2" width="20"')]);
  let r = await rules(f, wider, { edits: [`${S}#cols{col:2}`] });
  assert.equal(r.get("L11").status, "PASS", r.get("L11").detail);
  r = await rules(f, wider, { edits: [`${S}#worksheet{col:2}`] });
  assert.equal(r.get("L11").status, "PASS", r.get("L11").detail);
  r = await rules(f, wider, { edits: [`${S}#worksheet{col:3}`] });
  assert.equal(r.get("L11").status, "FAIL");
  assert.match(r.get("L11").detail, /col:2/);
});

test("H2: a new font and xf need their keys and their list counts; the list keys are shallow", async () => {
  const f = "xlsx-012-formulas-names.xlsx", S = "xl/styles.xml";
  const styled = await edited(f, S, (t) => [
    at(t, "</fonts>", "<font><b/><sz val=\"11\"/></font></fonts>"),
    at(t, '<fonts count="4">', '<fonts count="5">'),
    at(t, "</cellXfs>", '<xf numFmtId="0" fontId="4" fillId="0" borderId="0" applyFont="1"/></cellXfs>'),
    at(t, '<cellXfs count="7">', '<cellXfs count="8">'),
  ].sort((a, b) => b.start - a.start).reverse());
  let r = await rules(f, styled, { edits: [`${S}#styleSheet{fonts,font:4,cellXfs,xf:7}`] });
  assert.equal(r.get("L11").status, "PASS", r.get("L11").detail);
  for (const d of [`${S}#styleSheet`, `${S}#styleSheet{font:4,xf:7}`, `${S}#styleSheet{fonts,cellXfs}`]) {
    r = await rules(f, styled, { edits: [d] });
    assert.equal(r.get("L11").status, "FAIL", `${d}: ${r.get("L11").detail}`);
  }
  // an existing font rewritten under the same declaration still fails
  const worse = await edited(f, S, (t) => {
    const i = t.indexOf("<font>") >= 0 ? t.indexOf("<font>") : t.indexOf("<font ");
    return [{ start: i, end: i, insert: "<font><i/></font>" }, at(t, '<fonts count="4">', '<fonts count="5">')].sort((a, b) => a.start - b.start);
  });
  r = await rules(f, worse, { edits: [`${S}#styleSheet{fonts,font:4}`] });
  assert.equal(r.get("L11").status, "FAIL", "inserting at the front shifts every font: font:0..3 changed");
});

test("H3: calcChain entries are keyed by cell and sheet, so the same cell on two sheets is not a duplicate", async () => {
  const f = "xlsx-014-sheets-tabs.xlsx";
  const chain = '<calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><c r="A1" i="1"/><c r="B1"/><c r="A1" i="2"/></calcChain>';
  const { inside } = await (async () => {
    const { indexXml } = await import("@ooxml-editor/opc-patch");
    const { checkInside, keyOf } = await import("../src/inside.js");
    const idx = indexXml(chain);
    return { inside: { keys: idx.elements.slice(1).map((e) => keyOf(idx, e)), checkInside, idx } };
  })();
  assert.deepEqual(inside.keys, ["cell:A1@1", "cell:B1@1", "cell:A1@2"]);
  const moved = chain.replace('<c r="B1"/>', '<c r="B2"/>');
  const { indexXml } = await import("@ooxml-editor/opc-patch");
  const si = indexXml(moved);
  assert.deepEqual(inside.checkInside(inside.idx, inside.idx.elements[0]!, si, si.elements[0]!, { part: "xl/calcChain.xml", element: "calcChain", changed: ["cell:B1@1", "cell:B2@1"] }), []);
  assert.notDeepEqual(inside.checkInside(inside.idx, inside.idx.elements[0]!, si, si.elements[0]!, { part: "xl/calcChain.xml", element: "calcChain", changed: ["cell:B1", "cell:B2"] }), []);
  void f;
});

test("H5: an insertion right after an element's end tag is not inside that element", async () => {
  const f = "xlsx-012-formulas-names.xlsx", S = "xl/worksheets/sheet1.xml";
  const added = await edited(f, S, (t) => [at(t, '<col min="7" max="7" width="12" customWidth="1"/>', '<col min="7" max="7" width="12" customWidth="1"/><col min="8" max="8" width="5" customWidth="1"/>')]);
  const r = await rules(f, added, { edits: [`${S}#cols{col:8}`] });
  assert.equal(r.get("L6").status, "PASS", r.get("L6").detail);
  assert.equal(r.get("L11").status, "PASS", r.get("L11").detail);
});

test("R6: typing in a text-box anchor paragraph needs host:<n>; its text box must stay", async () => {
  const f = "docx-066-cell-clipping.docx", D = "word/document.xml";
  const xml = await (await openPackage(read(f))).readText(D);
  const idx = indexXml(xml);
  const ps = idx.elements.filter((e) => e.name === "w:p");
  const hosts = ps.filter((p) => ps.some((q) => q !== p && q.start > p.start && q.end < p.end));
  assert.equal(hosts.length, 1);
  const host = hosts[0]!;
  const pPrEnd = xml.indexOf("</w:pPr>", host.start) + "</w:pPr>".length;
  const typed = await edited(f, D, () => [{ start: pPrEnd, end: pPrEnd, insert: "<w:r><w:t>x</w:t></w:r>" }]);
  for (const d of [`${D}#w:p{host:0}`, `${D}#w:tc{host:0}`, `${D}#w:body{host:0}`]) {
    const r = await rules(f, typed, { edits: [d] });
    assert.equal(r.get("L11").status, "PASS", `${d}: ${r.get("L11").detail}`);
  }
  for (const d of [`${D}#w:body`, `${D}#w:p`, `${D}#w:body{host:1}`, `${D}#w:body{p:0}`]) {
    const r = await rules(f, typed, { edits: [d] });
    assert.equal(r.get("L11").status, "FAIL", `${d} must not cover the anchor paragraph`);
  }
  // typing plus a changed text box (its size, or one of its lines) still fails
  const sized = await edited(f, D, (t) => [{ start: pPrEnd, end: pPrEnd, insert: "<w:r><w:t>x</w:t></w:r>" }, { start: t.indexOf("<wp:extent", host.start) + '<wp:extent cx="'.length, end: t.indexOf("<wp:extent", host.start) + '<wp:extent cx="'.length + 1, insert: "9" }]);
  let r = await rules(f, sized, { edits: [`${D}#w:body{host:0}`] });
  assert.equal(r.get("L11").status, "FAIL");
  assert.match(r.get("L11").detail, /host:0: its text box or drawing changed/);
  const line = await edited(f, D, (t) => [{ start: pPrEnd, end: pPrEnd, insert: "<w:r><w:t>x</w:t></w:r>" }, at(t, "C box line 1 of 4", "C box line ONE")]);
  r = await rules(f, line, { edits: [`${D}#w:body{host:0}`] });
  assert.equal(r.get("L11").status, "FAIL");
  assert.match(r.get("L11").detail, /undeclared paragraphs changed/);
});
