// E2E for p-docx (every Apache POI test-data .docx/.docm): files that cannot open say why,
// renderer workarounds (docx-view-fallback.ts) keep a file open and editable, and a list in a
// file with no numbering part adds one. Same env as docx.e2e.mjs (OOXML_CHROMIUM, OOXML_E2E_OUT,
// OOXML_SCRATCH). The synthetic files are built here from a repo fixture; OOXML_POI_DOCUMENT (Apache
// POI test-data/document, Apache-2.0, never copied into the repo) adds the POI files themselves,
// skipped when unset.
import { test, before, after } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { chromium } from "playwright-core";
import { configure, TextReader, TextWriter, Uint8ArrayReader, Uint8ArrayWriter, ZipReader, ZipWriter } from "@zip.js/zip.js";
import { checkRoundtrip, parseEdit } from "../../../packages/roundtrip-harness/dist/src/check.js";
import { openViewer } from "../../../packages/roundtrip-harness/dist/src/viewer.js";
import { startServer } from "../server.mjs";
import { rb } from "./ribbon.mjs";
// The input log rides with the declaration (input-recorder; roundtrip-harness input-ops.ts): keys are compared without it.
const noOps = (d) => d.filter((x) => !/^\[(ops|input)\]#/.test(x));

configure({ useWebWorkers: false });
const here = path.dirname(fileURLToPath(import.meta.url));
const repo = path.resolve(here, "../../..");
const F001 = path.join(repo, "packages/opc-patch/test/fixtures/docx-001-type-scale.docx");
const POI = process.env.OOXML_POI_DOCUMENT;
const hasPoi = !!POI && fs.existsSync(path.join(POI, "Bug51170.docx"));
const OUT = process.env.OOXML_E2E_OUT ?? fs.mkdtempSync(path.join(os.tmpdir(), "ooxml-docx-poi-"));
if (path.resolve(OUT).startsWith(repo + path.sep)) throw new Error("OOXML_E2E_OUT must be outside the repository");
fs.mkdirSync(OUT, { recursive: true });

let server, browser, base, harnessViewer;
before(async () => {
  server = await startServer(0);
  base = `http://127.0.0.1:${server.address().port}/`;
  browser = await chromium.launch({ executablePath: process.env.OOXML_CHROMIUM });
  harnessViewer = await openViewer();
});
after(async () => {
  await harnessViewer?.close();
  await browser?.close();
  server?.close();
});

/** docx-001 with word/document.xml passed through `fix`, written to OUT/name. */
async function variant(name, fix) {
  const entries = await new ZipReader(new Uint8ArrayReader(new Uint8Array(fs.readFileSync(F001)))).getEntries();
  const w = new ZipWriter(new Uint8ArrayWriter());
  for (const e of entries) {
    const data = await e.getData(new Uint8ArrayWriter());
    if (e.filename === "word/document.xml") await w.add(e.filename, new TextReader(fix(new TextDecoder().decode(data))));
    else await w.add(e.filename, new Uint8ArrayReader(data));
  }
  const out = path.join(OUT, name);
  fs.writeFileSync(out, await w.close());
  return out;
}
/** Insert `xml` as the first body paragraph. */
const firstPara = (xml) => (t) => t.replace(/<w:body>/, `<w:body>${xml}`);

/** Open a file; resolves with the status line once the editor is up or the page says why not. */
async function open(file) {
  const page = await browser.newPage({ viewport: { width: 1100, height: 1000 } });
  const errors = [];
  page.on("pageerror", (e) => errors.push(String(e)));
  await page.goto(base);
  await page.setInputFiles("#pick", file);
  const h = await page.waitForFunction(() => {
    if (window.__docx.doc && window.__docx.editor) return "ok";
    const st = document.getElementById("status");
    return st && /\b(error|warn)\b/.test(st.className) ? st.className : null;
  }, null, { timeout: 180_000 });
  const state = await h.jsonValue();
  const status = await page.locator("#status").textContent();
  return { page, state, status, errors };
}
const ed = (page, fn, arg) => page.evaluate(([src, a]) => new Function("e", "a", `return (${src})(e, a)`)(window.__docx.editor, a), [fn.toString(), arg]);
const idle = (page) => ed(page, (e) => e.idle());
const find = (page, needle) => ed(page, (e, n) => { for (let i = 0; i < e.paraCount; i++) if (e.paraText(i).includes(n)) return i; return -1; }, needle);

async function saveAndCheck(page, name, original) {
  const declared = await ed(page, (e) => e.declaredEdits());
  const added = await ed(page, (e) => e.addedParts());
  const [dl] = await Promise.all([page.waitForEvent("download"), rb(page).click("#save")]);
  const out = path.join(OUT, name);
  await dl.saveAs(out);
  const rows = await checkRoundtrip(new Uint8Array(fs.readFileSync(original)), new Uint8Array(fs.readFileSync(out)), { edits: declared.map(parseEdit), added, reopen: true, viewer: harnessViewer, scratch: process.env.OOXML_SCRATCH ?? os.tmpdir() });
  const failed = rows.filter((r) => r.status === "FAIL");
  assert.deepEqual(failed, [], `${name}: ${failed.map((r) => `${r.id} ${r.detail}`).join("; ")}`);
  return { declared, added, out };
}

test("a damaged ZIP and a DTD say why in the status line, never a blank page or a crash", async () => {
  const bytes = fs.readFileSync(F001);
  const cut = path.join(OUT, "cut-short.docx");
  fs.writeFileSync(cut, bytes.subarray(0, bytes.length - 200));
  const a = await open(cut);
  assert.equal(a.state, "error");
  assert.match(a.status, /could not be opened: it is damaged: its ZIP container cannot be read/);
  assert.deepEqual(a.errors, []);
  await a.page.close();

  const dtd = await variant("dtd.docx", (t) => t.replace(/^(<\?xml[^>]*\?>)/, '$1<!DOCTYPE w:document [<!ENTITY poi SYSTEM "https://poi.apache.org/">]>').replace(/<w:body>/, "<w:body><w:p><w:r><w:t>site: &poi;</w:t></w:r></w:p>"));
  const b = await open(dtd);
  assert.equal(b.state, "warn", "the pages are shown, view only");
  assert.match(b.status, /view only: the file declares its own XML entities \(a DTD\)/);
  assert.ok((await b.page.locator(".page canvas").count()) > 0, "pages are drawn");
  await b.page.close();
});

test("a framed paragraph with a VML drawing opens (the renderer threw), and its text stays editable", async () => {
  // POI integration/stress010.docx: a v:line in a w:framePr paragraph.
  const line = '<w:p><w:pPr><w:framePr w:w="9792" w:h="432" w:wrap="around" w:hAnchor="page" w:x="1196" w:yAlign="bottom"/></w:pPr><w:r><w:pict><v:line xmlns:v="urn:schemas-microsoft-com:vml" id="_x0000_s2109" style="position:absolute;left:0;text-align:left;z-index:6" from="396pt,3.85pt" to="468pt,3.85pt"/></w:pict></w:r></w:p>';
  const f = await variant("framed-vml.docx", firstPara(line));
  const { page, state, status } = await open(f);
  assert.equal(state, "ok", status);
  assert.match(status, /1 object\(s\) the viewer cannot draw are not shown \(the file keeps them\)/);
  const i = await find(page, "This paragraph is set in 9 point");
  assert.ok(i >= 0 && (await ed(page, (e, i) => e.editable(i), i)));
  await ed(page, (e, i) => e.setCaret({ i, o: 0 }), i);
  await page.keyboard.type("Go ");
  await idle(page);
  const { out } = await saveAndCheck(page, "framed-vml.edited.docx", f);
  const saved = await new ZipReader(new Uint8ArrayReader(new Uint8Array(fs.readFileSync(out)))).getEntries();
  const doc = await saved.find((e) => e.filename === "word/document.xml").getData(new TextWriter());
  assert.ok(doc.includes("<v:line"), "the save keeps the drawing the pages leave out");
  await page.close();
});

test("text inside w:dir / w:bdo is drawn and editable; the save keeps the wrapper", async () => {
  // POI integration/stress006.docx, stress011.docx: the renderer drew no text inside these.
  const f = await variant("bidi.docx", firstPara('<w:p><w:bdo w:val="ltr"><w:r><w:t>(315) 857-5019</w:t></w:r></w:bdo></w:p><w:p><w:dir w:val="rtl"><w:r><w:t>embedded text</w:t></w:r></w:dir></w:p>'));
  const { page, state, status } = await open(f);
  assert.equal(state, "ok", status);
  for (const needle of ["(315) 857-5019", "embedded text"]) {
    const i = await find(page, needle);
    assert.ok(await ed(page, (e, i) => e.editable(i), i), `${needle} is editable`);
  }
  const i = await find(page, "embedded text");
  await ed(page, (e, i) => e.setCaret({ i, o: 8 }), i);
  await page.keyboard.type("X");
  await idle(page);
  assert.equal(await ed(page, (e, i) => e.paraText(i), i), "embeddedX text");
  const { out } = await saveAndCheck(page, "bidi.edited.docx", f);
  const saved = await new ZipReader(new Uint8ArrayReader(new Uint8Array(fs.readFileSync(out)))).getEntries();
  const doc = await saved.find((e) => e.filename === "word/document.xml").getData(new TextWriter());
  assert.ok(doc.includes('<w:dir w:val="rtl"><w:r><w:t>embeddedX text</w:t></w:r></w:dir>'), "the wrapper is kept in the file");
  await page.close();
});

test("a bullet list in a file with no numbering part adds word/numbering.xml; undo takes it out", async () => {
  // 21 POI files have no numbering part (the sweep's toggle-list was refused on them).
  const { page, state, status } = await open(F001);
  assert.equal(state, "ok", status);
  const i = await find(page, "This paragraph is set in 9 point");
  await ed(page, (e, i) => e.setCaret({ i, o: 1 }), i);
  await ed(page, (e) => e.toggleList());
  await idle(page);
  assert.equal(await ed(page, (e) => e.state.notice), "");
  assert.deepEqual(await ed(page, (e) => e.addedParts()), ["word/numbering.xml"]);
  const { declared } = await saveAndCheck(page, "list-new-numbering.docx", F001);
  assert.ok(declared.some((d) => d.startsWith("word/_rels/document.xml.rels#") && d.includes("rel:")), declared.join(" "));
  assert.ok(declared.some((d) => d.startsWith("[Content_Types].xml#") && d.includes("override:/word/numbering.xml")), declared.join(" "));
  // Undo takes the part out, redo brings it back with its relationship (the p-docx sweep lost it).
  await ed(page, (e) => e.undo());
  await idle(page);
  assert.deepEqual(await ed(page, (e) => e.addedParts()), []);
  await ed(page, (e) => e.redo());
  await idle(page);
  assert.deepEqual(await ed(page, (e) => e.addedParts()), ["word/numbering.xml"]);
  await saveAndCheck(page, "list-new-numbering-redo.docx", F001);
  // A second list reuses the part's definition.
  const j = await find(page, "Bold is the second and last weight");
  if (j >= 0) {
    await ed(page, (e, j) => e.setCaret({ i: j, o: 1 }), j);
    await ed(page, (e) => e.toggleList());
    await idle(page);
    assert.deepEqual(await ed(page, (e) => e.addedParts()), ["word/numbering.xml"]);
    await ed(page, (e) => e.undo());
    await idle(page);
  }
  await ed(page, (e) => e.undo());
  await idle(page);
  assert.deepEqual(await ed(page, (e) => e.addedParts()), [], "undo takes the part back out");
  assert.deepEqual(await ed(page, (e) => e.declaredPartEdits()), []);
  await page.close();
});

test("POI files: encrypted, damaged and refused ones say why; the renderer workarounds open the rest", { skip: !hasPoi && "OOXML_POI_DOCUMENT is not set" }, async () => {
  const say = {
    "bug53475-password-is-pass.docx": /is password-protected \(encrypted\)/,
    "truncated62886.docx": /is damaged: its ZIP container cannot be read/,
    "clusterfuzz-testcase-minimized-POIXWPFFuzzer-5166796835258368.docx": /is damaged: its ZIP container cannot be read/,
    "deep-table-cell.docx": /nests its content more than 256 levels deep/,
    "cpansearch.perl.org_src_tobyink_acme-rundoc-0.001_word-lib_hello_world.docm": /is an old binary Word file/,
  };
  for (const [name, re] of Object.entries(say)) {
    const { page, state, status, errors } = await open(path.join(POI, name));
    assert.equal(state, "error", name);
    assert.match(status, re, name);
    assert.deepEqual(errors, [], name);
    await page.close();
  }
  const u = await open(path.join(POI, "unicode-path.docx"));
  assert.equal(u.state, "warn");
  assert.match(u.status, /view only: the file is damaged: two ZIP entries have the same name/);
  await u.page.close();
  // Bug51170: a PDF picture in the header; bug57031: a page break the renderer gives to the paragraph before.
  for (const name of ["Bug51170.docx", "bug57031.docx", "SimpleMacro.docm"]) {
    const { page, state, status } = await open(path.join(POI, name));
    assert.equal(state, "ok", `${name}: ${status}`);
    const bad = await ed(page, (e) => Array.from({ length: e.paraCount }, (_, i) => i).filter((i) => e.paraText(i).length && !e.editable(i)).length);
    assert.equal(bad, 0, `${name}: every paragraph with text is editable`);
    await page.close();
  }
});
