// s1: tests for user stories in docs/stories/ that the editor supports and no other test checked.
// Each test is named by its story id. Same env as docx-c3.e2e.mjs (OOXML_CHROMIUM, OOXML_E2E_OUT,
// OOXML_SCRATCH); public repo fixtures only. Every save is checked with the harness (L1-L13, reopen).
import { test, before, after } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { chromium } from "playwright-core";
import { checkRoundtrip, parseEdit } from "../../../packages/roundtrip-harness/dist/src/check.js";
import { openViewer } from "../../../packages/roundtrip-harness/dist/src/viewer.js";
import { startServer } from "../server.mjs";
import { rb } from "./ribbon.mjs";
// The input log rides with the declaration (input-recorder; roundtrip-harness input-ops.ts): keys are compared without it.
const noOps = (d) => d.filter((x) => !/^\[(ops|input)\]#/.test(x));

const here = path.dirname(fileURLToPath(import.meta.url));
const repo = path.resolve(here, "../../..");
const F001 = path.join(repo, "packages/opc-patch/test/fixtures/docx-001-type-scale.docx");
const OUT = process.env.OOXML_E2E_OUT ?? fs.mkdtempSync(path.join(os.tmpdir(), "ooxml-stories-"));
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

async function open(file) {
  const ctx = await browser.newContext({ viewport: { width: 1100, height: 1000 }, permissions: ["clipboard-read", "clipboard-write"] });
  const page = await ctx.newPage();
  await page.goto(base);
  await page.setInputFiles("#pick", file);
  await page.waitForFunction(() => window.__docx.editor, null, { timeout: 120_000 });
  return page;
}
const ed = (page, fn, arg) => page.evaluate(([src, a]) => new Function("e", "a", `return (${src})(e, a)`)(window.__docx.editor, a), [fn.toString(), arg]);
const idle = (page) => page.evaluate(() => window.__docx.editor.idle());
const find = (page, needle) => ed(page, (e, n) => { for (let i = 0; i < e.paraCount; i++) if (e.paraText(i).includes(n)) return i; return -1; }, needle);
const text = (page, i) => ed(page, (e, i) => e.paraText(i), i);

async function saveAndCheck(page, name, original) {
  const declared = await ed(page, (e) => e.declaredEdits());
  const [dl] = await Promise.all([page.waitForEvent("download"), rb(page).click("#save")]);
  const out = path.join(OUT, name);
  await dl.saveAs(out);
  const rows = await checkRoundtrip(new Uint8Array(fs.readFileSync(original)), new Uint8Array(fs.readFileSync(out)), { edits: declared.map(parseEdit), reopen: true, viewer: harnessViewer, scratch: process.env.OOXML_SCRATCH ?? os.tmpdir() });
  const failed = rows.filter((r) => r.status === "FAIL");
  assert.deepEqual(failed, [], `${name}: ${failed.map((r) => `${r.id} ${r.detail}`).join("; ")}`);
  return declared;
}

test("D-08 cut: Ctrl+X removes the selection as one undo step and Ctrl+V puts it back", async () => {
  const page = await open(F001);
  const i = await find(page, "Captions are 8 point");
  const t0 = await text(page, i);
  const steps = await ed(page, (e) => e.done.length);
  await ed(page, (e, i) => e.setCaret({ i, o: 9 }, { i, o: 0 }), i);
  await page.keyboard.press("Control+x");
  await idle(page);
  assert.equal(await page.evaluate(() => navigator.clipboard.readText()), t0.slice(0, 9), "the cut text is on the clipboard");
  assert.equal(await text(page, i), t0.slice(9), "the cut text left the paragraph");
  assert.equal(await ed(page, (e) => e.done.length), steps + 1, "one undo step");
  // Paste it at the end of the same paragraph.
  await ed(page, (e, p) => e.setCaret({ i: p.i, o: p.o }), { i, o: t0.length - 9 });
  await page.keyboard.press("Control+v");
  await idle(page);
  assert.equal(await text(page, i), t0.slice(9) + t0.slice(0, 9));
  assert.deepEqual(noOps(await saveAndCheck(page, "s1-d08-cut.docx", F001)), [`word/document.xml#w:body{p:${i}}`]);
  // Undo both: the paragraph is as it was.
  await page.keyboard.press("Control+z");
  await page.keyboard.press("Control+z");
  await idle(page);
  assert.equal(await text(page, i), t0);
  await page.context().close();
});

test("D-28 show changes off: tracking goes on and typing is still a w:ins", async () => {
  const page = await open(F001);
  const i = await find(page, "This paragraph is set in 9 point");
  await rb(page).fill("#dx-author", "Tess Tester");
  await rb(page).check("#dx-track");
  await idle(page);
  assert.equal(await ed(page, (e) => e.state.track.showChanges), true, "Track changes draws the markup");
  await rb(page).uncheck("#dx-show");
  await idle(page);
  assert.deepEqual(await ed(page, (e) => e.state.track), { on: true, author: "Tess Tester", showChanges: false });
  await ed(page, (e, i) => e.setCaret({ i, o: 5 }), i);
  await page.keyboard.type("new ");
  await idle(page);
  const src = await ed(page, (e, i) => e.dt.src(i), i);
  assert.match(src, /<w:ins w:id="\d+" w:author="Tess Tester" w:date="[^"]+"><w:r><w:t xml:space="preserve">new <\/w:t><\/w:r><\/w:ins>/, "still tracked");
  assert.ok((await text(page, i)).startsWith("This new paragraph"));
  const declared = await saveAndCheck(page, "s1-d28-hidden-markup.docx", F001);
  assert.ok(declared.some((d) => /rev:\d+/.test(d)), declared.join(" "));
  await page.context().close();
});
