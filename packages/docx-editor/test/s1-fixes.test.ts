// a23: the s1 L11 false alarms S1-1, S1-2, S1-4 and S1-5 (docs/handover/s1.md), each a legitimate
// edit sequence through the editor's own paragraph functions, declared as DocxEditor declares it.
// Each now passes; the same save without its declaration, and a change beyond it, still FAIL.
import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { indexXml, openPackage } from "@ooxml-editor/opc-patch";
import { deleteRange, insertText, mergeParas, splitAt } from "../src/para.js";
import { assignOrigins, DocText, readStory } from "../src/story.js";

const FIX = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../../../opc-patch/test/fixtures");
const DOC = "word/document.xml";
type Rule = { id: string; status: string; detail: string };
const harness = (await import(new URL("../../../roundtrip-harness/dist/src/check.js", import.meta.url).href)) as {
  checkRoundtrip(o: Uint8Array, s: Uint8Array, opt: { edits: unknown[]; reopen: boolean; scratch?: string }): Promise<Rule[]>;
  parseEdit(s: string): unknown;
};

type Step = ["type", number, number, string] | ["enter", number, number] | ["delete", number, number, number] | ["join", number];
/** Run the steps; return the original, the saved text and the editor's declaration keys. */
async function edit(file: string, steps: Step[]) {
  const orig = new Uint8Array(fs.readFileSync(path.join(FIX, file)));
  const text0 = await (await openPackage(orig)).readText(DOC);
  const idx = indexXml(text0);
  const paras = readStory(idx).paras;
  assignOrigins(idx, paras);
  const dt = new DocText(text0, paras);
  const origSrc = new Map(dt.paras.map((p, i) => [p.origin!, dt.src(i)]));
  for (const s of steps) {
    const i = s[1], para = dt.para(i);
    const o = (n: number) => Math.min(n, para.text.length);
    if (s[0] === "type") dt.replace(i, i, [insertText(para, o(s[2]), s[3])]);
    if (s[0] === "enter") dt.replace(i, i, splitAt(para, o(s[2])));
    if (s[0] === "delete") dt.replace(i, i, [deleteRange(para, o(s[2]), o(s[3]))]);
    if (s[0] === "join") dt.replace(i, i + 1, [mergeParas(para, dt.para(i + 1))]);
  }
  // DocxEditor.declaredFor for text edits.
  const cur = new Map<string, number>();
  dt.paras.forEach((p, i) => p.origin && cur.set(p.origin, i));
  const keys: string[] = [];
  for (const o of dt.ops.touched) {
    const i = cur.get(o);
    if (i != null && dt.src(i) === origSrc.get(o)) continue;
    keys.push(o);
  }
  const created = dt.paras.filter((p) => !p.origin).length;
  if (created) keys.push(`p:+${created}`);
  return { orig, text0, text: dt.text, keys };
}
async function fails(orig: Uint8Array, text0: string, text: string, keys: string[]): Promise<string[]> {
  const pkg = await openPackage(orig);
  await pkg.editPart(DOC, [{ start: 0, end: text0.length, insert: text }]);
  const rules = await harness.checkRoundtrip(orig, await pkg.save(), { edits: [harness.parseEdit(`${DOC}#w:body{${keys.join(",")}}`)], reopen: false, scratch: process.env.TMPDIR ?? "/tmp" });
  return rules.filter((r) => r.status === "FAIL").map((r) => `${r.id}: ${r.detail.slice(0, 200)}`);
}
/** The saved body's top-level paragraphs as [start, end) spans, for a change beyond the declaration. */
const paraSpans = (t: string) => indexXml(t).elements.filter((e) => e.name === "w:p").map((e) => [e.start, e.end] as const);
const editPara = (t: string, n: number, fn: (p: string) => string) => {
  const [a, b] = paraSpans(t)[n]!;
  return t.slice(0, a) + fn(t.slice(a, b)) + t.slice(b);
};
const withoutPlus = (keys: string[]) => keys.filter((k) => !k.startsWith("p:+"));
const addJc = (p: string) => (p.includes("</w:pPr>") ? p.replace("</w:pPr>", '<w:jc w:val="right"/></w:pPr>') : p.replace(/^<w:p>/, '<w:p><w:pPr><w:jc w:val="right"/></w:pPr>'));

test("S1-1: Enter at the start of a formatted paragraph, then typing on the new line", async () => {
  const e = await edit("docx-001-type-scale.docx", [["enter", 0, 0], ["type", 0, 0, "y"]]);
  assert.deepEqual(e.keys.sort(), ["p:+1", "p:0"]);
  assert.deepEqual(await fails(e.orig, e.text0, e.text, e.keys), []);
  assert.ok((await fails(e.orig, e.text0, e.text, withoutPlus(e.keys))).length, "without p:+1");
  // The typed run with a size no run or mark had: FAIL.
  const big = editPara(e.text, 0, (p) => p.replace(/<w:r>(<w:rPr>[\s\S]*?<\/w:rPr>)?<w:t([^>]*)>y</, '<w:r><w:rPr><w:sz w:val="72"/></w:rPr><w:t$2>y<'));
  assert.notEqual(big, e.text);
  assert.match((await fails(e.orig, e.text0, big, e.keys)).join("\n"), /L11/);
});

test("S1-2: join two paragraphs, then Enter at the start of the joined one", async () => {
  const e = await edit("docx-001-type-scale.docx", [["join", 0], ["enter", 0, 0]]);
  assert.deepEqual(await fails(e.orig, e.text0, e.text, e.keys), []);
  assert.ok((await fails(e.orig, e.text0, e.text, e.keys.filter((k) => k !== "p:1"))).length, "without p:1");
  // The joined paragraph given an alignment neither paragraph had: FAIL.
  assert.match((await fails(e.orig, e.text0, editPara(e.text, 1, addJc), e.keys)).join("\n"), /L11.*w:pPr/);
});

test("S1-5: Enter at the end of a paragraph, then an edit of the next one", async () => {
  const e = await edit("docx-009-headers-footers.docx", [["enter", 2, 1e9], ["type", 4, 0, "a"]]);
  assert.deepEqual(await fails(e.orig, e.text0, e.text, e.keys), []);
  assert.ok((await fails(e.orig, e.text0, e.text, withoutPlus(e.keys))).length, "without p:+1");
  // The new empty paragraph with properties of neither paragraph around it: FAIL.
  assert.match((await fails(e.orig, e.text0, editPara(e.text, 3, addJc), e.keys)).join("\n"), /L11.*w:pPr/);
});

test("a23: pairing by text does not let two edited paragraphs swap their properties", async () => {
  const e = await edit("docx-001-type-scale.docx", [["type", 0, 1, "x"], ["type", 1, 1, "y"]]);
  assert.deepEqual(await fails(e.orig, e.text0, e.text, e.keys), []);
  const pPr = (p: string) => /<w:pPr>[\s\S]*?<\/w:pPr>/.exec(p)?.[0] ?? "";
  const [a, b] = paraSpans(e.text).slice(0, 2).map(([x, y]) => e.text.slice(x, y));
  assert.notEqual(pPr(a!), pPr(b!));
  const swapped = editPara(editPara(e.text, 0, (p) => p.replace(pPr(a!), pPr(b!))), 1, (p) => p.replace(pPr(b!), pPr(a!)));
  assert.match((await fails(e.orig, e.text0, swapped, e.keys)).join("\n"), /L11.*w:pPr/);
});

test("S1-4: Enter before a picture in a table cell, then Enter in the next cell", async () => {
  const e = await edit("docx-066-cell-clipping.docx", [["enter", 11, 0], ["enter", 13, 5]]);
  assert.deepEqual(await fails(e.orig, e.text0, e.text, e.keys), []);
  assert.ok((await fails(e.orig, e.text0, e.text, withoutPlus(e.keys))).length, "without p:+2");
  // The picture moved into the next cell's paragraph: FAIL.
  const run = /<w:r>(?:(?!<\/w:r>)[\s\S])*?<w:drawing>[\s\S]*?<\/w:drawing><\/w:r>/.exec(e.text)!;
  const moved = editPara(e.text.slice(0, run.index) + e.text.slice(run.index + run[0].length), 13, (p) => p.replace("</w:pPr>", "</w:pPr>" + run[0]));
  assert.match((await fails(e.orig, e.text0, moved, e.keys)).join("\n"), /L11/);
});
