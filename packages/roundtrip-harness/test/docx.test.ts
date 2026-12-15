// DOCX L8-L10 (c2 R1/R2). Needs LibreOffice and Chromium (OOXML_CHROMIUM); skipped without them.
import { test, after } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { addRemoveEntries, openPackage } from "@ooxml-editor/opc-patch";
import { checkRoundtrip, parseEdit, type RuleResult } from "../src/check.js";
import { openViewer, type Viewer } from "../src/viewer.js";

const FIX = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../../../opc-patch/test/fixtures");
const F081 = new Uint8Array(fs.readFileSync(path.join(FIX, "docx-081-float-page-foot.docx")));
const DOC = "word/document.xml";
const skip = !fs.existsSync("/usr/local/bin/soffice") || !process.env.OOXML_CHROMIUM;
let viewer: Viewer | undefined;
const scratch = fs.mkdtempSync(path.join(os.tmpdir(), "harness-docx-"));
after(async () => {
  await viewer?.close();
  fs.rmSync(scratch, { recursive: true, force: true });
});

async function edit(fn: (t: string) => string): Promise<Uint8Array> {
  const pkg = await openPackage(F081);
  const t = await pkg.readText(DOC);
  const n = fn(t);
  await pkg.editPart(DOC, [{ start: 0, end: t.length, insert: n }]);
  return pkg.save();
}
async function check(saved: Uint8Array, edits: string[]) {
  viewer ??= await openViewer();
  const rows = await checkRoundtrip(F081, saved, { edits: edits.map(parseEdit), reopen: true, viewer, scratch });
  return (id: string) => rows.find((r) => r.id.startsWith(id + " ")) as RuleResult;
}

test("docx-081: a line added on the last page keeps the earlier pages pixel-equal", { skip }, async () => {
  const saved = await edit((t) => t.replace("<w:t>Page 4: paragraph after the anchor line.</w:t>", "<w:t>Page 4: paragraph after the anchor line.</w:t><w:br/><w:t>One more line.</w:t>"));
  const r = await check(saved, [`${DOC}#w:body`]);
  for (const id of ["L8", "L9", "L10"]) assert.equal(r(id).status, "PASS", `${id}: ${r(id).detail}`);
  assert.match(r("L10").detail, /^[1-9]\d*\/[1-9]\d* pages pixel-equal \(pages before page \d+/);
});

test("docx-081: a declared edit that changes the page count beyond its budget fails L8", { skip }, async () => {
  // Only run properties change (no paragraph, no text): budget 1 page. Huge type makes many more pages.
  const saved = await edit((t) => t.replace(/<w:r>/g, '<w:r><w:rPr><w:sz w:val="144"/></w:rPr>'));
  const r = await check(saved, [`${DOC}#w:body`]);
  assert.equal(r("L8").status, "FAIL", r("L8").detail);
  assert.match(r("L8").detail, /budget 1 /);
});

test("docx-081: Enter at the end of a paragraph next to a float, then typing, passes L10 (review 4, finding 14)", { skip }, async () => {
  const at = "<w:t>Page 2: paragraph after the anchor line.</w:t></w:r></w:p>";
  const saved = await edit((t) => t.replace(at, at + '<w:p><w:r><w:t xml:space="preserve">next</w:t></w:r></w:p>'));
  const r = await check(saved, [`${DOC}#w:body{p:+1}`]);
  for (const id of ["L8", "L9", "L10", "L11"]) assert.equal(r(id).status, "PASS", `${id}: ${r(id).detail}`);
});

/** docx-081 with a picture whose bytes are a PDF (no browser decodes it) in the paragraphs holding `at`. */
async function withPdfPicture(base: Uint8Array, at: string[]): Promise<Uint8Array> {
  const pkg = await openPackage(base);
  const pic = '<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="914400" cy="914400"/><wp:docPr id="99" name="P"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="99" name="P"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="rIdPdf"/></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
  const t = await pkg.readText(DOC);
  let n = t;
  for (const a of at) n = n.replace(`<w:t>${a}</w:t></w:r>`, `<w:t>${a}</w:t></w:r>${pic}`);
  await pkg.editPart(DOC, [{ start: 0, end: t.length, insert: n }]);
  if (base === F081) {
    const rels = "word/_rels/document.xml.rels", rt = await pkg.readText(rels);
    await pkg.editPart(rels, [{ start: rt.indexOf("</Relationships>"), end: rt.indexOf("</Relationships>"), insert: '<Relationship Id="rIdPdf" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.pdf"/>' }]);
    const ct = "[Content_Types].xml", ctt = await pkg.readText(ct);
    await pkg.editPart(ct, [{ start: ctt.indexOf("<Default"), end: ctt.indexOf("<Default"), insert: '<Default Extension="pdf" ContentType="application/pdf"/>' }]);
    return addRemoveEntries(await pkg.save(), [{ name: "word/media/image1.pdf", data: "%PDF-1.3\n% not a picture a browser decodes\n" }], []);
  }
  return pkg.save();
}

test("p-docx: a page the original cannot draw either (a PDF picture, POI Bug51170) is not the save's error; one more such page is", { skip }, async () => {
  viewer ??= await openViewer();
  const orig = await withPdfPicture(F081, ["Page 4: paragraph after the anchor line."]);
  const edit1 = async (b: Uint8Array) => {
    const pkg = await openPackage(b);
    const t = await pkg.readText(DOC);
    const i = t.indexOf("<w:t>Page 1 line 12</w:t>");
    await pkg.editPart(DOC, [{ start: i, end: i + "<w:t>Page 1 line 12</w:t>".length, insert: "<w:t>Page 1 line 12 typed</w:t>" }]);
    return pkg.save();
  };
  const rows = await checkRoundtrip(orig, await edit1(orig), { edits: [parseEdit(`${DOC}#w:body`)], reopen: true, viewer, scratch });
  const r = (id: string) => rows.find((x) => x.id.startsWith(id + " ")) as RuleResult;
  assert.equal(r("L9").status, "PASS", r("L9").detail);
  assert.match(r("L9").detail, /render errors 1 \(1 the original has too\)/);
  // Control: the save draws the same picture on one more page: that page's error is new.
  const more = await withPdfPicture(await edit1(orig), ["Page 2: paragraph after the anchor line."]);
  const rows2 = await checkRoundtrip(orig, more, { edits: [parseEdit(`${DOC}#w:body`)], reopen: true, viewer, scratch });
  const l9 = rows2.find((x) => x.id.startsWith("L9 "))!;
  assert.equal(l9.status, "FAIL", l9.detail);
});

test("p-docx: a properties-only save with LibreOffice's page count unchanged frees only the viewer's count; text keys or a LibreOffice change do not", async () => {
  const { viewerPagesFree } = await import("../src/docx-rules.js");
  const e = (...changed: string[]) => [{ part: DOC, changed }];
  assert.equal(viewerPagesFree(e("ppr:p:218"), 124, 124), true, "POI stress004: list off on one paragraph");
  assert.equal(viewerPagesFree(e("rpr:p:4", "pp:jc:p:3", "rp:sz:+1"), 10, 10), true);
  // The same change declared with a text key, LibreOffice moving, or another part: held to the budget.
  assert.equal(viewerPagesFree(e("ppr:p:218", "p:218"), 124, 124), false);
  assert.equal(viewerPagesFree(e("ppr:p:218"), 124, 125), false);
  assert.equal(viewerPagesFree(e("ppr:p:218"), null, null), false);
  assert.equal(viewerPagesFree([...e("ppr:p:1"), { part: "word/numbering.xml", changed: ["num:9"] }], 3, 3), false);
  assert.equal(viewerPagesFree([{ part: DOC }], 3, 3), false, "no keys");
});

test("p-docx: an added numbering part makes the page budget layout-wide; a body-only save stays bounded", async () => {
  const { docxBudget } = await import("../src/docx-rules.js");
  // docxBudget gets the added layout-wide parts with the edited ones (check.ts); a body-only set stays bounded.
  const pair = () => ({ o: new TextEncoder().encode("<w:document><w:body><w:p/></w:body></w:document>"), s: new TextEncoder().encode("<w:document><w:body><w:p/></w:body></w:document>") });
  assert.equal(docxBudget(new Set([DOC, "word/numbering.xml"]), pair).kind, "global");
  assert.equal(docxBudget(new Set([DOC]), pair).kind, "bounded");
});
