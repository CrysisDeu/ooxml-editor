// Screenshots and a screen recording at human speed, from a PUBLIC upstream
// fixture only (docs/evidence/a2 is in git; never point this at a private deck).
//
//   npm run build && node apps/demo/e2e/record-evidence.mjs
//
// Headless Chromium draws no mouse pointer, so the page gets a visible dot
// that follows the pointer. Chinese goes through CDP Input.imeSetComposition
// (no real IME in headless): the preedit "zhong wen" shows underlined, then
// "中文" is committed, as a real IME would.
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { chromium } from "playwright-core";
import { startServer } from "../server.mjs";

const here = path.dirname(fileURLToPath(import.meta.url));
const repo = path.resolve(here, "../../..");
const DECK = path.join(repo, "packages/opc-patch/test/fixtures/pptx-008-placeholders.pptx");
const OUT = path.join(repo, "docs/evidence/a2");
fs.mkdirSync(OUT, { recursive: true });
const tmp = fs.mkdtempSync(path.join(os.tmpdir(), "ooxml-ev-"));

const server = await startServer(0);
const base = `http://127.0.0.1:${server.address().port}/`;
const browser = await chromium.launch({ executablePath: process.env.OOXML_CHROMIUM });
const size = { width: 1100, height: 700 };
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
let n = 0;
const shot = async (name) => page.screenshot({ path: path.join(OUT, `${String(++n).padStart(2, "0")}-${name}.png`) });
const moveTo = async (sel) => {
  const b = await page.locator(sel).boundingBox();
  await page.mouse.move(b.x + b.width / 2, b.y + b.height / 2, { steps: 25 });
};

await page.goto(base);
await page.mouse.move(400, 300);
await pause(800);
await moveTo("label.file");
await pause(500);
await page.setInputFiles("#pick", DECK);
await page.waitForFunction(() => window.__demo.editor);
await pause(1500);
await shot("opened");

// Click into the title placeholder's text
const t = await page.evaluate(async () => {
  const runs = await window.__demo.pres.collectSlideRuns(0, 960);
  const r = runs.find((r) => r.text.startsWith("Title placeholder"));
  return { x: r.shapeX + r.inShapeX + r.w, y: r.shapeY + r.inShapeY + r.h / 2 };
});
const cb = await page.locator("#canvas").boundingBox();
await page.mouse.move(cb.x + t.x - 4, cb.y + t.y, { steps: 30 });
await pause(600);
await page.mouse.down();
await page.mouse.up();
await page.waitForSelector(".ooxml-edit-box");
await pause(1200);
await shot("editing-title");
await page.keyboard.press("End");
await page.keyboard.type(" — edited", { delay: 140 });
await pause(600);
await page.keyboard.press("Enter");
await page.keyboard.type("Added line ", { delay: 140 });
await pause(800);
const cdp = await context.newCDPSession(page);
for (const s of ["z", "zh", "zho", "zhon", "zhong", "zhong w", "zhong we", "zhong wen"]) {
  await cdp.send("Input.imeSetComposition", { text: s, selectionStart: s.length, selectionEnd: s.length });
  await pause(150);
}
await pause(900);
await shot("ime-composing");
await cdp.send("Input.insertText", { text: "中文" });
await pause(1500);
await shot("ime-committed");
await moveTo("#undo");
await pause(500);
await page.keyboard.press("Control+z");
await pause(1500);
await shot("after-undo");
await page.keyboard.press("Control+Shift+z");
await pause(1500);
await shot("after-redo");
await page.keyboard.press("Escape");
await pause(1500);
await shot("rendered-after-edit");
await moveTo("#save");
await pause(600);
const [download] = await Promise.all([page.waitForEvent("download"), page.click("#save")]);
const saved = path.join(tmp, "pptx-008-placeholders.edited.pptx");
await download.saveAs(saved);
await pause(1200);
await moveTo("label.file");
await pause(500);
await page.setInputFiles("#pick", saved);
await page.waitForFunction(() => window.__demo.pres);
await pause(2000);
await shot("reopened-saved-file");

// View-only mode (the recording ends here)
await page.goto(base + "?mode=view");
await page.setInputFiles("#pick", DECK);
await page.waitForFunction(() => window.__demo.pres);
await pause(800);
await shot("view-only-mode");

const video = page.video();
await context.close();
fs.copyFileSync(await video.path(), path.join(OUT, "edit-undo-save-reopen.webm"));
await browser.close();
server.close();
fs.rmSync(tmp, { recursive: true, force: true });
console.log(`wrote ${n} screenshots and edit-undo-save-reopen.webm to ${path.relative(repo, OUT)}`);
