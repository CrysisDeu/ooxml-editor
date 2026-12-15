// a23: the s1 L11 false alarm S1-6 (docs/handover/s1.md) through the editor's own text-body
// functions, declared as the editor declares it. It now passes; the same save without its
// declaration, and a change beyond it, still FAIL.
import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { indexXml, openPackage } from "@ooxml-editor/opc-patch";
import { applyBody, deleteRange, findShape, parseBody, replaceText, splitParagraph } from "../src/txbody.js";

const FIX = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../../../opc-patch/test/fixtures");
const S1 = "ppt/slides/slide1.xml";
type Rule = { id: string; status: string; detail: string };
const harness = (await import(new URL("../../../roundtrip-harness/dist/src/check.js", import.meta.url).href)) as {
  checkRoundtrip(o: Uint8Array, s: Uint8Array, opt: { edits: unknown[]; reopen: boolean; scratch?: string }): Promise<Rule[]>;
  parseEdit(s: string): unknown;
};

async function edit(file: string, id: string, run: (b: ReturnType<typeof parseBody>) => void) {
  const orig = new Uint8Array(fs.readFileSync(path.join(FIX, file)));
  const text0 = await (await openPackage(orig)).readText(S1);
  const body = parseBody(indexXml(text0), findShape(indexXml(text0), id)!);
  run(body);
  const fresh = body.paras.filter((p) => p.key === null).length;
  const keys = [`shape:${id}/txBody`, ...[...body.touched].sort((x, y) => x - y).map((n) => `shape:${id}/p:${n}`), ...(fresh ? [`shape:${id}/p:+${fresh}`] : [])];
  return { orig, text0, text: applyBody(text0, body), keys };
}
async function fails(orig: Uint8Array, text0: string, text: string, keys: string[]): Promise<string[]> {
  const pkg = await openPackage(orig);
  await pkg.editPart(S1, [{ start: 0, end: text0.length, insert: text }]);
  const rules = await harness.checkRoundtrip(orig, await pkg.save(), { edits: [harness.parseEdit(`${S1}#p:spTree{${keys.join(",")}}`)], reopen: false, scratch: process.env.TMPDIR ?? "/tmp" });
  return rules.filter((r) => r.status === "FAIL").map((r) => `${r.id}: ${r.detail.slice(0, 200)}`);
}
/** Shape 2's paragraphs in the saved text, as [start, end). */
const paras = (t: string) => {
  const idx = indexXml(t);
  const sp = findShape(idx, "2")!;
  return idx.elements.filter((e) => e.name === "a:p" && e.start > sp.start && e.end < sp.end).map((e) => [e.start, e.end] as const);
};

test("S1-6: Enter at the start of a paragraph, then a delete that joins the paragraphs before it", async () => {
  const e = await edit("pptx-005-japanese-text.pptx", "2", (b) => {
    splitParagraph(b, { p: 2, o: 0 });
    deleteRange(b, { p: 0, o: 0 }, { p: 1, o: 0 });
  });
  assert.deepEqual(await fails(e.orig, e.text0, e.text, e.keys), []);
  assert.ok((await fails(e.orig, e.text0, e.text, e.keys.filter((k) => k !== "shape:2/p:0"))).length, "without p:0");
  // The new empty paragraph centred (no paragraph around it is): FAIL.
  const [a, b] = paras(e.text)[1]!;
  const p = e.text.slice(a, b);
  assert.match(p, /<a:pPr>/);
  const centred = e.text.slice(0, a) + p.replace("<a:pPr>", '<a:pPr algn="ctr">') + e.text.slice(b);
  assert.match((await fails(e.orig, e.text0, centred, e.keys)).join("\n"), /L11.*a:pPr/);
});

test("S1-6: Enter at the start of a paragraph with text, then typing on the new line", async () => {
  const e = await edit("pptx-005-japanese-text.pptx", "2", (b) => {
    splitParagraph(b, { p: 1, o: 0 });
    replaceText(b, { p: 1, o: 0 }, { p: 1, o: 0 }, "x");
  });
  assert.deepEqual(await fails(e.orig, e.text0, e.text, e.keys), []);
  assert.ok((await fails(e.orig, e.text0, e.text, e.keys.filter((k) => !k.includes("p:+")))).length, "without p:+1");
});
