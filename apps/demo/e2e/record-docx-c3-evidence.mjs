// Screenshots and a recording at human speed for the c3 actions, from PUBLIC
// fixtures only: docx-001 (in this repo) and the upstream public specimens
// docx-003 and docx-008 (read in place from OOXML_DOCX_CORPUS). Never point
// this at a private file: docs/evidence/c3 is in git.
//
//   npm run build && node apps/demo/e2e/record-docx-c3-evidence.mjs
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { chromium } from "playwright-core";
import { startServer } from "../server.mjs";

const here = path.dirname(fileURLToPath(import.meta.url));
const repo = path.resolve(here, "../../..");
const F001 = path.join(repo, "packages/opc-patch/test/fixtures/docx-001-type-scale.docx");
const CORPUS = process.env.OOXML_DOCX_CORPUS ?? path.resolve(repo, "../ooxml-edit-estimate/src/packages/docx/public/corpus");
const F003 = path.join(CORPUS, "docx-003-table-iso-216.docx");
const F008 = path.join(CORPUS, "docx-008-numbering.docx");
const OUT = path.join(repo, "docs/evidence/c3");
fs.rmSync(OUT, { recursive: true, force: true });
fs.mkdirSync(OUT, { recursive: true });
const tmp = fs.mkdtempSync(path.join(os.tmpdir(), "ooxml-docx-c3-ev-"));

const server = await startServer(0);
const base = `http://127.0.0.1:${server.address().port}/`;
const browser = await chromium.launch({ executablePath: process.env.OOXML_CHROMIUM });
const size = { width: 1100, height: 760 };
const context = await browser.newContext({ viewport: size, recordVideo: { dir: tmp, size }, permissions: ["clipboard-read", "clipboard-write"] });
await context.addInitScript(() => {
  addEventListener("DOMContentLoaded", () => {
    const dot = document.createElement("div");
    Object.assign(dot.style, { position: "fixed", left: "0", top: "0", width: "18px", height: "18px", marginLeft: "-9px", marginTop: "-9px", borderRadius: "50%", background: "rgba(220,38,38,.55)", border: "2px solid #fff", boxShadow: "0 0 2px #000", pointerEvents: "none", zIndex: "99999", transition: "transform .08s" });
    document.body.appendChild(dot);
    addEventListener("mousemove", (e) => { dot.style.left = e.clientX + "px"; dot.style.top = e.clientY + "px"; }, true);
    addEventListener("mousedown", () => (dot.style.transform = "scale(.6)"), true);
    addEventListener("mouseup", () => (dot.style.transform = ""), true);
  });
});
const page = await context.newPage();
const pause = (ms) => page.waitForTimeout(ms);
const idle = () => page.evaluate(() => window.__docx.editor.idle());
const ed = (fn, arg) => page.evaluate(([src, a]) => new Function("e", "a", `return (${src})(e, a)`)(window.__docx.editor, a), [fn.toString(), arg]);
let n = 0;
const shot = async (name) => page.screenshot({ path: path.join(OUT, `${String(++n).padStart(2, "0")}-${name}.png`) });
const moveTo = async (sel) => {
  const b = await page.locator(sel).boundingBox();
  await page.mouse.move(b.x + b.width / 2, b.y + b.height / 2, { steps: 20 });
};
const openFile = async (f) => {
  await page.goto(base);
  await page.mouse.move(400, 300);
  await moveTo("label.file");
  await page.setInputFiles("#pick", f);
  await page.waitForFunction(() => window.__docx.editor);
  await pause(1000);
};
/** Move the mouse to the caret spot of (i, o) and click there. */
const clickAt = async (i, o) => {
  const g = await ed((e, p) => e.setCaret(p).then(() => e.caretGeometry()), { i, o });
  const b = await page.locator(`.page[data-page="${g.page}"]`).boundingBox();
  await page.mouse.move(b.x + g.x + 1, b.y + g.y + g.h / 2, { steps: 25 });
  await pause(300);
  await page.mouse.down();
  await page.mouse.up();
  await idle();
};
const find = (needle) => ed((e, s) => { for (let i = 0; i < e.paraCount; i++) if (e.paraText(i).includes(s)) return i; return -1; }, needle);

// 1. Bold, italic, underline.
await openFile(F001);
const p = await find("This paragraph is set in 9 point");
await clickAt(p, 5);
for (let k = 0; k < 9; k++) {
  await page.keyboard.press("Shift+ArrowRight");
  await pause(90);
}
await pause(700);
await shot("selection");
await moveTo("#bold");
await pause(400);
await page.click("#bold");
await idle();
await pause(1200);
await shot("bold");
await page.keyboard.press("Control+i");
await page.keyboard.press("Control+u");
await idle();
await pause(1200);
await shot("bold-italic-underline");

// 2. Copy two paragraphs' worth of text and paste it elsewhere: one undo step.
const c = await find("Captions are 8 point");
await clickAt(c, 9);
// Shift+click in the next paragraph: the selection spans two paragraphs.
{
  const g = await ed((e, i) => { const r = e.toRendered(i); const q = e.positionsOf(r).find((x) => x.o === 9); return q && { page: q.page, x: q.x, y: q.y, h: q.h }; }, c + 1);
  const b = await page.locator(`.page[data-page="${g.page}"]`).boundingBox();
  await page.mouse.move(b.x + g.x + 1, b.y + g.y + g.h / 2, { steps: 25 });
  await page.keyboard.down("Shift");
  await page.mouse.down();
  await page.mouse.up();
  await page.keyboard.up("Shift");
}
await idle();
await pause(800);
await shot("copy-selection");
await page.keyboard.press("Control+c");
const d = await find("Space before 0 pt");
await clickAt(d, 0);
await pause(500);
await page.keyboard.press("Control+v");
await idle();
await pause(1500);
await shot("pasted");
await moveTo("#undo");
await page.keyboard.press("Control+z");
await idle();
await pause(1500);
await shot("paste-undone");

// 3. Exact caret in an empty paragraph.
const t2 = await ed((e) => e.paraText(2).length);
await clickAt(2, t2);
await page.keyboard.press("Enter");
await page.keyboard.press("Enter");
await idle();
await page.keyboard.press("ArrowUp");
await idle();
await pause(1500);
await shot("empty-paragraph-caret");

// 4. Lists.
await openFile(F008);
const li = await find("The count continues from item to item");
await clickAt(li, await ed((e, i) => e.paraText(i).length, li));
await pause(400);
await page.keyboard.press("Enter");
await page.keyboard.type("New item", { delay: 120 });
await idle();
await pause(1200);
await shot("list-enter-continues");
await page.keyboard.press("Tab");
await idle();
await pause(1200);
await shot("list-tab-level-2");
await page.keyboard.press("Shift+Tab");
await idle();
await page.keyboard.press("Enter");
await page.keyboard.press("Enter");
await idle();
await pause(1200);
await shot("list-enter-on-empty-ends");
await page.keyboard.type("Now a bullet", { delay: 120 });
await moveTo("#list");
await pause(400);
await page.click("#list");
await idle();
await pause(1500);
await shot("bullet-list-reused-definition");

// 5. Table cells.
await openFile(F003);
const cell = await ed((e) => { for (let i = 0; i < e.paraCount; i++) if (e.inCell(i) && e.editable(i) && e.paraText(i) === "841") return i; return -1; });
await clickAt(cell, 3);
await page.keyboard.type(".5", { delay: 160 });
await idle();
await pause(1000);
await shot("table-cell-typed");
await page.keyboard.press("Tab");
await pause(1000);
await shot("table-tab-selects-next-cell");
await page.keyboard.type("1190", { delay: 160 });
await idle();
await pause(1200);
await shot("table-next-cell-replaced");

// 6. View-only: no editor, no format buttons.
await page.goto(base + "?mode=view");
await page.setInputFiles("#pick", F001);
await page.waitForFunction(() => window.__docx.doc);
await pause(1200);
await shot("view-only-mode");

const video = page.video();
await context.close();
fs.copyFileSync(await video.path(), path.join(OUT, "format-paste-lists-table.webm"));
await browser.close();
server.close();
fs.rmSync(tmp, { recursive: true, force: true });
console.log(`wrote ${n} screenshots and format-paste-lists-table.webm to ${path.relative(repo, OUT)}`);
