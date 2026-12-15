// a3 evidence: select, move, resize, nudge, add a text box, delete, undo, save,
// reopen. PUBLIC fixtures only (docs/evidence/a3 is in git).
//
//   npm run build && node apps/demo/e2e/record-evidence-a3.mjs
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { chromium } from "playwright-core";
import { startServer } from "../server.mjs";

const here = path.dirname(fileURLToPath(import.meta.url));
const repo = path.resolve(here, "../../..");
const FIX = path.join(repo, "packages/opc-patch/test/fixtures");
const OUT = path.join(repo, "docs/evidence/a3");
fs.rmSync(OUT, { recursive: true, force: true });
fs.mkdirSync(OUT, { recursive: true });
const tmp = fs.mkdtempSync(path.join(os.tmpdir(), "ooxml-ev3-"));

const server = await startServer(0);
const base = `http://127.0.0.1:${server.address().port}/`;
const browser = await chromium.launch({ executablePath: process.env.OOXML_CHROMIUM });
const size = { width: 1100, height: 700 };
const context = await browser.newContext({ viewport: size, recordVideo: { dir: tmp, size }, acceptDownloads: true });
// Headless draws no pointer: a dot follows it, and shrinks while the button is down.
await context.addInitScript(() => {
  addEventListener("DOMContentLoaded", () => {
    const dot = document.createElement("div");
    Object.assign(dot.style, { position: "fixed", left: "0", top: "0", width: "18px", height: "18px", marginLeft: "-9px", marginTop: "-9px", borderRadius: "50%", background: "rgba(220,38,38,.55)", border: "2px solid #fff", boxShadow: "0 0 2px #000", pointerEvents: "none", zIndex: "99999", transition: "transform .08s" });
    document.body.appendChild(dot);
    addEventListener("pointermove", (e) => { dot.style.left = e.clientX + "px"; dot.style.top = e.clientY + "px"; }, true);
    addEventListener("pointerdown", () => (dot.style.transform = "scale(.6)"), true);
    addEventListener("pointerup", () => (dot.style.transform = ""), true);
  });
});
const page = await context.newPage();
const pause = (ms) => page.waitForTimeout(ms);
let n = 0;
const shot = async (name) => page.screenshot({ path: path.join(OUT, `${String(++n).padStart(2, "0")}-${name}.png`) });
const until = async (fn) => { for (let i = 0; i < 300; i++) { if (await fn()) return; await pause(50); } throw new Error("timeout"); };
const state = () => page.evaluate(() => window.__demo.editor.state);
const centerOf = async (sel) => { const b = await page.locator(sel).boundingBox(); return { x: b.x + b.width / 2, y: b.y + b.height / 2 }; };
const moveTo = async (sel) => { const c = await centerOf(sel); await page.mouse.move(c.x, c.y, { steps: 25 }); };
async function shapeCenter(id) {
  const b = await page.evaluate(async (id) => {
    const pres = window.__demo.pres, k = 960 / pres.slideWidth;
    const e = (await pres.collectSlideElements(0)).find((x) => x.shapeId === id);
    return { x: (e.bounds.x + e.bounds.width / 2) * k, y: (e.bounds.y + e.bounds.height / 2) * k };
  }, id);
  const c = await page.locator("#canvas").boundingBox();
  return { x: c.x + b.x, y: c.y + b.y };
}
async function slowDrag(from, dx, dy) {
  await page.mouse.move(from.x, from.y, { steps: 20 });
  await pause(400);
  await page.mouse.down();
  await page.mouse.move(from.x + dx, from.y + dy, { steps: 40 });
  await pause(300);
  await page.mouse.up();
}
const waitReselect = async (id, seq) => until(async () => { const s = (await state()).selected; return s?.shapeId === id && s.seq > seq; });

await page.goto(base);
await page.mouse.move(400, 300);
await moveTo("label.file");
await page.setInputFiles("#pick", path.join(FIX, "pptx-008-placeholders.pptx"));
await until(async () => page.evaluate(() => !!window.__demo.editor));
await pause(1200);

// Select the caption box
let c = await shapeCenter("5");
await page.mouse.move(c.x, c.y, { steps: 30 });
await pause(400);
await page.mouse.down();
await page.mouse.up();
await until(async () => (await state()).selected?.shapeId === "5");
await pause(1200);
await shot("selected");

// Move by drag
let seq = (await state()).selected.seq;
await slowDrag(await centerOf(".ooxml-selection"), -60, 60);
await waitReselect("5", seq);
await pause(1200);
await shot("moved-by-drag");

// Resize from the bottom-right handle
seq = (await state()).selected.seq;
await slowDrag(await centerOf('.ooxml-handle[data-handle="se"]'), 80, 30);
await waitReselect("5", seq);
await pause(1200);
await shot("resized");

// Nudge with arrow keys
seq = (await state()).selected.seq;
for (let i = 0; i < 4; i++) {
  await page.keyboard.press("ArrowUp");
  await pause(250);
}
await waitReselect("5", seq);
await pause(1000);
await shot("nudged-up");

// Add a text box and type
await moveTo("#textbox");
await pause(500);
await page.click("#textbox");
await page.waitForSelector(".ooxml-edit-box");
await pause(600);
await page.keyboard.type("New text box ", { delay: 120 });
const cdp = await context.newCDPSession(page);
for (const s of ["n", "ni", "nih", "niha", "nihao"]) {
  await cdp.send("Input.imeSetComposition", { text: s, selectionStart: s.length, selectionEnd: s.length });
  await pause(150);
}
await cdp.send("Input.insertText", { text: "你好" });
await pause(1000);
await shot("text-box-typing");
await page.keyboard.press("Escape");
await until(async () => (await state()).selected);
await pause(1000);
await shot("text-box-added");
await page.keyboard.press("Escape");

// Delete the body placeholder
c = await shapeCenter("4");
await page.mouse.move(c.x, c.y, { steps: 30 });
await page.mouse.down();
await page.mouse.up();
await until(async () => (await state()).selected?.shapeId === "4");
await pause(900);
await shot("body-selected");
await page.keyboard.press("Delete");
await until(async () => !(await state()).selected);
await pause(1300);
await shot("body-deleted");

// Undo the delete, then the text box typing and the text box
await moveTo("#undo");
await pause(400);
await page.keyboard.press("Control+z");
await until(async () => (await state()).selected?.shapeId === "4");
await pause(1300);
await shot("undo-delete");
await page.keyboard.press("Control+Shift+z");
await until(async () => !(await state()).selected);
await pause(1000);
await page.keyboard.press("Control+z");
await until(async () => (await state()).selected?.shapeId === "4");
await pause(800);

// Save and reopen
await moveTo("#save");
await pause(500);
const [download] = await Promise.all([page.waitForEvent("download"), page.click("#save")]);
const saved = path.join(tmp, "pptx-008-placeholders.edited.pptx");
await download.saveAs(saved);
await pause(800);
await moveTo("label.file");
await page.setInputFiles("#pick", saved);
await until(async () => page.evaluate(() => !!window.__demo.pres));
await pause(1800);
await shot("reopened-saved-file");

// pptx-007: a group child, and the refusal to delete a connected shape
await page.setInputFiles("#pick", path.join(FIX, "pptx-007-group-connectors.pptx"));
await pause(1200);
const xml = await page.evaluate(() => window.__demo.editor.partText("ppt/slides/slide1.xml"));
const connected = /<a:stCxn id="(\d+)"/.exec(xml)[1];
c = await shapeCenter(connected);
await page.mouse.move(c.x, c.y, { steps: 25 });
await page.mouse.down();
await page.mouse.up();
await until(async () => (await state()).selected?.shapeId === connected);
await pause(500);
await page.keyboard.press("Delete");
await until(async () => /connector/.test((await state()).notice ?? ""));
await pause(1500);
await shot("delete-refused-connector");

const video = page.video();
await context.close();
fs.copyFileSync(await video.path(), path.join(OUT, "move-resize-add-delete-undo.webm"));
await browser.close();
server.close();
fs.rmSync(tmp, { recursive: true, force: true });
console.log(`wrote ${n} screenshots and a recording to ${path.relative(repo, OUT)}`);
