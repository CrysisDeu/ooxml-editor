// Screenshots and a screen recording at human speed for the DOCX editor, from
// the PUBLIC upstream fixture docx-001 only (docs/evidence/c2 is in git; never
// point this at a private file).
//
//   npm run build && node apps/demo/e2e/record-docx-evidence.mjs
//
// Headless Chromium draws no mouse pointer, so the page gets a visible dot
// that follows it. Chinese goes through CDP Input.imeSetComposition (no real
// IME in headless): the preedit "xin duan luo" shows underlined, then 新段落 is
// committed, as a real IME would.
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { chromium } from "playwright-core";
import { startServer } from "../server.mjs";

const here = path.dirname(fileURLToPath(import.meta.url));
const repo = path.resolve(here, "../../..");
const FILE = path.join(repo, "packages/opc-patch/test/fixtures/docx-001-type-scale.docx");
const OUT = path.join(repo, "docs/evidence/c2");
fs.rmSync(OUT, { recursive: true, force: true });
fs.mkdirSync(OUT, { recursive: true });
const tmp = fs.mkdtempSync(path.join(os.tmpdir(), "ooxml-docx-ev-"));

const server = await startServer(0);
const base = `http://127.0.0.1:${server.address().port}/`;
const browser = await chromium.launch({ executablePath: process.env.OOXML_CHROMIUM });
const size = { width: 1100, height: 760 };
const context = await browser.newContext({ viewport: size, recordVideo: { dir: tmp, size }, acceptDownloads: true });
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
let n = 0;
const shot = async (name) => page.screenshot({ path: path.join(OUT, `${String(++n).padStart(2, "0")}-${name}.png`) });
const moveTo = async (sel) => {
  const b = await page.locator(sel).boundingBox();
  await page.mouse.move(b.x + b.width / 2, b.y + b.height / 2, { steps: 25 });
};
/** Client point of a character in the first body run whose text starts with `head`. */
const charPoint = async (head, k) => {
  const r = await page.evaluate(async ({ head, k }) => {
    const d = window.__docx.doc;
    const runs = await d.collectPageRuns(0, { width: Math.round(d.pageSize(0).widthPt * 96 / 72) });
    const r = runs.find((x) => x.text.startsWith(head));
    const cb = r.clusterBoxes.find((c) => c.start === k);
    return { x: r.x + cb.x + 1, y: r.y + r.h / 2 };
  }, { head, k });
  const b = await page.locator('.page[data-page="0"]').boundingBox();
  return { x: b.x + r.x, y: b.y + r.y };
};

await page.goto(base);
await page.mouse.move(400, 300);
await pause(800);
await moveTo("label.file");
await pause(500);
await page.setInputFiles("#pick", FILE);
await page.waitForFunction(() => window.__docx.editor);
await pause(1500);
await shot("opened");

// Click between "Twenty-" and "four", then select "four" with Shift+Ctrl+Right.
const p = await charPoint("Twenty-four", 7);
await page.mouse.move(p.x, p.y, { steps: 30 });
await pause(500);
await page.mouse.down();
await page.mouse.up();
await idle();
await pause(1000);
await shot("caret-placed");
await page.keyboard.press("Shift+Control+ArrowRight");
await pause(1200);
await shot("selection");
await page.keyboard.type("five", { delay: 160 });
await shot("typing-preview");
await idle();
await pause(1200);
await shot("redrawn-after-pause");

// Enter at the end of the line, then Chinese through the IME.
await page.keyboard.press("End");
await pause(500);
await page.keyboard.press("Enter");
await idle();
await pause(700);
const cdp = await context.newCDPSession(page);
for (const s of ["x", "xi", "xin", "xin d", "xin du", "xin dua", "xin duan", "xin duan l", "xin duan lu", "xin duan luo"]) {
  await cdp.send("Input.imeSetComposition", { text: s, selectionStart: s.length, selectionEnd: s.length });
  await pause(150);
}
await pause(900);
await shot("ime-composing");
await cdp.send("Input.insertText", { text: "新段落" });
await idle();
await pause(1500);
await shot("ime-committed");
await moveTo("#undo");
await pause(500);
await page.keyboard.press("Control+z");
await idle();
await pause(1500);
await shot("after-undo");
await page.keyboard.press("Control+Shift+z");
await idle();
await pause(1500);
await shot("after-redo");

// An empty paragraph gets a caret: Enter twice, then ArrowUp into the empty one.
await page.keyboard.press("Enter");
await page.keyboard.press("Enter");
await idle();
await page.keyboard.press("ArrowUp");
await idle();
await pause(1500);
await shot("empty-paragraph-caret");
await page.keyboard.type("in the empty paragraph", { delay: 120 });
await idle();
await pause(1500);
await shot("typed-into-empty-paragraph");

await moveTo("#save");
await pause(600);
const [download] = await Promise.all([page.waitForEvent("download"), page.click("#save")]);
const saved = path.join(tmp, "docx-001-type-scale.edited.docx");
await download.saveAs(saved);
await pause(1200);
await moveTo("label.file");
await pause(500);
await page.setInputFiles("#pick", saved);
await page.waitForFunction(() => document.getElementById("status").textContent.includes(".edited.docx:"));
await pause(2000);
await shot("reopened-saved-file");

// View-only mode (the recording ends here).
await page.goto(base + "?mode=view");
await page.setInputFiles("#pick", FILE);
await page.waitForFunction(() => window.__docx.doc);
await pause(800);
await page.mouse.move(500, 300, { steps: 20 });
await page.mouse.down();
await page.mouse.up();
await pause(1000);
await shot("view-only-mode");

const video = page.video();
await context.close();
fs.copyFileSync(await video.path(), path.join(OUT, "type-ime-undo-save-reopen.webm"));
await browser.close();
server.close();
fs.rmSync(tmp, { recursive: true, force: true });
console.log(`wrote ${n} screenshots and type-ime-undo-save-reopen.webm to ${path.relative(repo, OUT)}`);
