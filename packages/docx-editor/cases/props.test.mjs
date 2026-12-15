// Property tests for docs/stories/properties.md, DOCX: each PR-xx rule in its own test, over
// random edit sequences (driver.mjs: typing, Enter, delete, join, formats, page breaks, tracked
// changes, undo, redo) on the public documents. fast-check, fixed seed, at least 200 sequences
// per rule.
import assert from "node:assert/strict";
import fc from "fast-check";
import { indexXml, openPackage } from "@ooxml-editor/opc-patch";
import { graphemeBounds } from "../dist/src/para.js";
import { DocText, readStory } from "../dist/src/story.js";
import { declarationOf } from "../dist/src/declaration.js";
import { registerPackageProps, prop } from "../../opc-patch/cases/props-common.mjs";
import { drive, undoAll, redoAll, sequence, command, FILES, DOC } from "./driver.mjs";

async function run(file, cmds, o) {
  const r = await drive(file, cmds, o);
  return { ...r, undoAll: () => undoAll(r), redoAll: () => redoAll(r) };
}
registerPackageProps("docx", { sequence: sequence(), run });
const P = (name, check, arb = sequence()) => prop(name, arb, run, check);

const harness = await import(new URL("../../roundtrip-harness/dist/src/check.js", import.meta.url).href);
async function failures(o, s, edits) {
  const rules = await harness.checkRoundtrip(o, s, { edits: edits.map(harness.parseEdit), reopen: false, scratch: process.env.TMPDIR ?? "/tmp" });
  return rules.filter((x) => x.status === "FAIL").map((x) => `${x.id}: ${x.detail.slice(0, 300)}`);
}
/** The editor's own declaration for the document (DocxEditor.declaredFor). */
const decl = (r) => (r.dt.text === r.text0 ? [] : [...declarationOf({ part: DOC, root: "w:body", dt: r.dt, origText: r.text0, origSrc: r.origSrc })]);

const lossless = async (r) => assert.deepEqual(await failures(r.orig, await r.save(), decl(r)), []);
const SECTIONS = "docx-033-article-sections.docx";
P("PR-03 docx: every save is lossless outside what the editor declares (lossless.md L1-L7, L11-L13)", lossless, sequence(6, FILES.filter((f) => f !== SECTIONS)));
// B-PR03-docx: Enter in "Part two" (paragraph 11) and then in the empty paragraph before it that ends a section
// (paragraph 10, its w:pPr holds the w:sectPr) FAILs L11 ("1 paragraphs whose w:pPr/w:rPr is not the one of the
// paragraph they replace"); each Enter alone passes.
prop("PR-03 docx (section breaks): every save is lossless outside what the editor declares", sequence(6, [SECTIONS]), run, lossless, "bug B-PR03-docx: two Enters around a paragraph that ends a section FAIL L11 (docx-033-article-sections.docx: Enter at the start of paragraph 11, then in paragraph 10)");
const trackOnly = fc.record({ file: fc.constantFrom(...FILES), cmds: fc.array(fc.oneof(command.filter((c) => c.k === "trackType" || c.k === "trackDelete"), fc.constant({ k: "undo" })), { minLength: 1, maxLength: 6 }) });
P("PR-13 docx: tracked edit sequences stay lossless outside the declaration and undo to the original", async (r) => {
  const saved = await r.save();
  assert.deepEqual(await failures(r.orig, saved, decl(r)), []);
  r.undoAll();
  assert.equal(r.dt.text, r.text0);
}, trackOnly);

const ids = (t) => [...t.matchAll(/<w:(ins|del|rPrChange|pPrChange|moveFrom|moveTo)\b[^>]*\sw:id="([^"]+)"/g)].map((m) => m[2]);
P("PR-12 docx: tracked-change ids stay unique in the document", async (r) => {
  const all = ids(r.dt.text);
  const before = ids(r.text0);
  const dup = all.filter((x, i) => all.indexOf(x) !== i && !(before.filter((y) => y === x).length > 1));
  assert.deepEqual(dup, []);
});
P("PR-30 docx: the body's own w:sectPr stays its last child", async (r) => {
  const idx = indexXml(r.dt.text);
  const body = idx.elements.find((e) => e.name === "w:body");
  const kids = idx.children(body).map((e) => e.name);
  const had = indexXml(r.text0).children(indexXml(r.text0).elements.find((e) => e.name === "w:body")).some((e) => e.name === "w:sectPr");
  if (had) assert.equal(kids.at(-1), "w:sectPr", kids.slice(-3).join(","));
});
P("PR-31 docx: in every paragraph w:pPr comes first, in every run w:rPr comes first", async (r) => {
  const idx = indexXml(r.dt.text);
  for (const el of idx.elements.filter((e) => e.name === "w:p" || e.name === "w:r")) {
    const kids = idx.children(el).map((e) => e.name);
    const want = el.name === "w:p" ? "w:pPr" : "w:rPr";
    const k = kids.indexOf(want);
    assert.ok(k <= 0, `${el.name} has ${want} at ${k}: ${kids.join(",")}`);
  }
});
P("PR-32 docx: every list number (w:numId) names a w:num of the numbering part, or 0", async (r) => {
  const used = new Set([...r.dt.text.matchAll(/<w:numId w:val="(\d+)"/g)].map((m) => m[1]).filter((x) => x !== "0"));
  if (!used.size) return;
  const num = r.pkg.entries.some((e) => e.name === "word/numbering.xml") ? await r.pkg.readText("word/numbering.xml") : "";
  const have = new Set([...num.matchAll(/<w:num w:numId="(\d+)"/g)].map((m) => m[1]));
  for (const u of used) assert.ok(have.has(u), `w:numId ${u}`);
});
P("PR-33 docx: a w:t whose text starts or ends with a space keeps xml:space preserve", async (r) => {
  const bad = [...r.dt.text.matchAll(/<w:(t|delText)(\s[^>]*)?>([^<]*)<\/w:\1>/g)].filter((m) => /^\s|\s$/.test(m[3]) && !/xml:space="preserve"/.test(m[2] ?? ""));
  const was = new Set([...r.text0.matchAll(/<w:(t|delText)(\s[^>]*)?>([^<]*)<\/w:\1>/g)].filter((m) => /^\s|\s$/.test(m[3]) && !/xml:space="preserve"/.test(m[2] ?? "")).map((m) => m[0]));
  assert.deepEqual(bad.map((m) => m[0]).filter((x) => !was.has(x)), []);
});
P("PR-34 docx: deleted text sits in w:delText inside w:del, and w:ins holds no w:delText", async (r) => {
  const idx = indexXml(r.dt.text);
  const inside = (e, name) => { for (let p = e.parent; p >= 0; p = idx.elements[p].parent) if (idx.elements[p].name === name) return true; return false; };
  const tInDel = idx.elements.filter((e) => e.name === "w:t" && inside(e, "w:del")).length;
  const delInIns = idx.elements.filter((e) => e.name === "w:delText" && inside(e, "w:ins") && !inside(e, "w:del")).length;
  assert.equal(tInDel, 0, "w:t inside w:del");
  assert.equal(delInIns, 0, "w:delText inside w:ins");
});
P("PR-35 docx: bookmark and comment range starts and ends stay paired", async (r) => {
  for (const [a, b] of [["bookmarkStart", "bookmarkEnd"], ["commentRangeStart", "commentRangeEnd"]]) {
    const s = new Set([...r.dt.text.matchAll(new RegExp(`<w:${a}\\b[^>]*\\sw:id="([^"]+)"`, "g"))].map((m) => m[1]));
    const e = new Set([...r.dt.text.matchAll(new RegExp(`<w:${b}\\b[^>]*\\sw:id="([^"]+)"`, "g"))].map((m) => m[1]));
    const s0 = new Set([...r.text0.matchAll(new RegExp(`<w:${a}\\b[^>]*\\sw:id="([^"]+)"`, "g"))].map((m) => m[1]));
    const e0 = new Set([...r.text0.matchAll(new RegExp(`<w:${b}\\b[^>]*\\sw:id="([^"]+)"`, "g"))].map((m) => m[1]));
    for (const id of s) if (!e.has(id) && e0.has(id)) assert.fail(`${a} ${id} lost its ${b}`);
    for (const id of e) if (!s.has(id) && s0.has(id)) assert.fail(`${b} ${id} lost its ${a}`);
  }
});

// With a model of the expected paragraph texts (untracked text commands only).
const plain = fc.record({ file: fc.constantFrom(...FILES), cmds: fc.array(command.filter((c) => ["type", "enter", "delete", "join", "format"].includes(c.k)), { minLength: 1, maxLength: 8 }) });
const withModel = (file, cmds) => run(file, cmds, { model: true });
prop("PR-36 docx: the text read back from the saved document is the expected text", plain, withModel, async (r) => {
  const t = await (await openPackage(await r.save())).readText(DOC);
  const again = new DocText(t, readStory(indexXml(t)).paras);
  assert.deepEqual(again.paras.map((_, i) => again.para(i).text), r.model);
});
prop("PR-28 docx: the caret after every step is inside its paragraph, on a character boundary", plain, (file, cmds) => run(file, cmds, { each: ({ dt, caret }) => {
  assert.ok(caret.i >= 0 && caret.i < dt.paras.length, JSON.stringify(caret));
  const t = dt.para(caret.i).text;
  assert.ok(graphemeBounds(t).includes(caret.o), `caret ${caret.o} in ${JSON.stringify(t)}`);
} }), async () => {});
prop("PR-08 docx: an edit leaves every paragraph it did not touch byte for byte", plain, run, async (r) => {
  const touched = new Set(r.dt.ops.touched);
  r.dt.paras.forEach((p, i) => {
    if (p.origin && !touched.has(p.origin) && r.origSrc.has(p.origin)) assert.equal(r.dt.src(i), r.origSrc.get(p.origin), `paragraph ${p.origin}`);
  });
});
