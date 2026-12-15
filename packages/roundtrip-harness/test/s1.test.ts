// s1 (docs/handover/s1.md, finding S1-3): the property tests found that L11 judged a paragraph
// declared for formatting only (rpr:/ppr:) by its whole hunk, so bold in one paragraph and text
// typed into, or an Enter in, the paragraph next to it FAILed. A formatting-only paragraph is now
// judged on its own text; these cases pin both sides.
import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import { fileURLToPath } from "node:url";
import { openPackage } from "@ooxml-editor/opc-patch";
import { checkRoundtrip, parseEdit } from "../src/check.js";

const FIX = fileURLToPath(new URL("../../../opc-patch/test/fixtures/docx-001-type-scale.docx", import.meta.url));
const DOC = "word/document.xml";
const P1 = '<w:r><w:t>Type scale</w:t></w:r>';
const P2 = "<w:r><w:t>Verify: sizes 8/12, 9/12 and 24/24 pt in two</w:t>";
const BOLD = "<w:r><w:rPr><w:b/></w:rPr><w:t>Ver</w:t></w:r><w:r><w:t>ify: sizes 8/12, 9/12 and 24/24 pt in two</w:t>";
const TITLE = '<w:pPr><w:pStyle w:val="Title"/><w:ind w:right="2409"/></w:pPr>';

async function fails(edit: (t: string) => string, declared: string): Promise<string[]> {
  const orig = new Uint8Array(fs.readFileSync(FIX));
  const pkg = await openPackage(orig);
  const t = await pkg.readText(DOC);
  const next = edit(t);
  assert.notEqual(next, t, "the case changes the part");
  await pkg.editPart(DOC, [{ start: 0, end: t.length, insert: next }]);
  const rows = await checkRoundtrip(orig, await pkg.save(), { edits: [parseEdit(`${DOC}#w:body{${declared}}`)], reopen: false });
  return rows.filter((r) => r.status === "FAIL").map((r) => `${r.id}: ${r.detail}`);
}
const typed = (t: string) => t.replace(P1, "<w:r><w:t>aType scale</w:t></w:r>");
const entered = (t: string) => t.replace(P1, `<w:r><w:t>Type</w:t></w:r></w:p><w:p>${TITLE}<w:r><w:t xml:space="preserve"> scale</w:t></w:r>`);
const bolded = (t: string) => t.replace(P2, BOLD);

test("s1 S1-3: bold in a paragraph next to one with typed text or an Enter passes with rpr: on the bolded one", async () => {
  assert.deepEqual(await fails((t) => bolded(typed(t)), "p:1,rpr:p:2"), []);
  assert.deepEqual(await fails((t) => bolded(entered(t)), "p:1,p:+1,rpr:p:2"), []);
});

test("s1 S1-3: the formatting-only paragraph's own text still may not change", async () => {
  const fo = (f: string[]) => assert.ok(f.some((x) => /p:2: declared for formatting only/.test(x)), f.join(" | ") || "all PASS");
  const retyped = (t: string) => t.replace(BOLD, BOLD.replace("ify:", "ifx:"));
  fo(await fails((t) => retyped(bolded(typed(t))), "p:1,rpr:p:2"));
  fo(await fails((t) => retyped(bolded(entered(t))), "p:1,p:+1,rpr:p:2"));
  // The neighbour takes the formatting-only paragraph's text and that one gets new text: the text
  // moved one place, so it is not that paragraph's own text kept.
  const whole = "<w:r><w:t>Verify: sizes 8/12, 9/12 and 24/24 pt in two</w:t><w:br/><w:t>weights; every line on the 12 pt baseline grid.</w:t></w:r>";
  const shifted = (t: string) => t.replace(whole, "<w:r><w:rPr><w:b/></w:rPr><w:t>new text</w:t></w:r>").replace(P1, whole);
  fo(await fails(shifted, "p:1,rpr:p:2"));
});
