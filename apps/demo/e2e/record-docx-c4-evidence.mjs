// Screenshots and a recording at human speed for c4, from PUBLIC files only:
// upstream specimens docx-009 (header/footer), docx-033 (sections),
// docx-066 (comment) read from OOXML_DOCX_CORPUS, and the spike's generated
// word-features.docx (tracked changes) from OOXML_DOCX_GEN. docs/evidence/c4 is
// in git; never point this at a private file.
//
//   npm run build && node apps/demo/e2e/record-docx-c4-evidence.mjs
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { chromium } from "playwright-core";
import { startServer } from "../server.mjs";

const here = path.dirname(fileURLToPath(import.meta.url));
const repo = path.resolve(here, "../../..");
const CORPUS = process.env.OOXML_DOCX_CORPUS ?? path.resolve(repo, "../ooxml-edit-estimate/src/packages/docx/public/corpus");
const GEN = process.env.OOXML_DOCX_GEN ?? path.resolve(repo, "../ooxml-spikes/docx/public/gen");
const OUT = path.join(repo, "docs/evidence/c4");
fs.rmSync(OUT, { recursive: true, force: true });
fs.mkdirSync(OUT, { recursive: true });
const tmp = fs.mkdtempSync(path.join(os.tmpdir(), "ooxml-docx-c4-ev-"));

const server = await startServer(0);
const base = `http://127.0.0.1:${server.address().port}/`;
const browser = await chromium.launch({ executablePath: process.env.OOXML_CHROMIUM });
const size = { width: 1100, height: 760 };
const context = await browser.newContext({ viewport: size, recordVideo: { dir: tmp, size } });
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
const openFile = async (f, q = "") => {
  await page.goto(base + q);
  await page.mouse.move(400, 300);
  await page.setInputFiles("#pick", f);
  await page.waitForFunction(() => window.__docx.editor);
  await idle();
  await pause(900);
};
/** Move to a page point (scrolling the page into view) and click. */
const clickAt = async (pg, x, y) => {
  const el = page.locator(`.page[data-page="${pg}"]`);
  await el.evaluate((node, y) => node.ownerDocument.defaultView.scrollTo(0, node.offsetTop + y - 250), y);
  await pause(400);
  const b = await el.boundingBox();
  await page.mouse.move(b.x + x, b.y + y, { steps: 25 });
  await pause(300);
  await page.mouse.down();
  await page.mouse.up();
  await idle();
};
const runOf = (pg, kind, test) => page.evaluate(async ([pg, kind, test]) => {
  const d = window.__docx.doc;
  const runs = await d.collectPageRuns(pg, { width: Math.round(d.pageSize(pg).widthPt * 96 / 72) });
  const r = runs.find((x) => x.source?.story === kind && new RegExp(test).test(x.text));
  return r && { x: r.x, y: r.y, w: r.w, h: r.h };
}, [pg, kind, test]);

// 1. Header and footer.
await openFile(path.join(CORPUS, "docx-009-headers-footers.docx"));
await shot("opened-with-header-footer");
const h = await runOf(0, "header", "docx-009");
await clickAt(0, h.x + h.w + 1, h.y + h.h / 2);
await pause(800);
await shot("header-editing");
await page.keyboard.type(" (edited)", { delay: 130 });
const cdp = await context.newCDPSession(page);
for (const s of ["y", "ye", "ye m", "ye me", "ye mei"]) {
  await cdp.send("Input.imeSetComposition", { text: s, selectionStart: s.length, selectionEnd: s.length });
  await pause(150);
}
await pause(700);
await shot("header-ime-composing");
await cdp.send("Input.insertText", { text: "页眉" });
await idle();
await pause(1200);
await shot("header-typed-redrawn");
const p2 = await runOf(1, "header", "页眉");
if (p2) {
  await page.locator('.page[data-page="1"]').evaluate((node) => node.ownerDocument.defaultView.scrollTo(0, node.offsetTop - 40));
  await pause(1200);
  await shot("same-header-on-page-2");
}
const f = await runOf(0, "footer", ".");
await clickAt(0, f.x + 2, f.y + f.h / 2);
await page.keyboard.press("Home");
await page.keyboard.type("Footer note: ", { delay: 130 });
await idle();
await pause(1200);
await shot("footer-typed");

// 2. Sections: each page's header is its own part.
await openFile(path.join(CORPUS, "docx-033-article-sections.docx"));
const s1 = await runOf(1, "header", "Head");
await clickAt(1, s1.x + 2, s1.y + s1.h / 2);
await pause(1000);
await shot("section-3-header-is-header3");

// 3. A comment range: typing at its start and Enter inside keep the markers.
await openFile(path.join(CORPUS, "docx-066-cell-clipping.docx"));
const ci = await ed((e) => { for (let i = 0; i < e.paraCount; i++) if (e.dt.src(i).includes("commentRangeStart")) return i; return -1; });
const at = await ed((e, i) => e.paraText(i).indexOf("A1 line 1 of 3") + 14, ci);
const g = await ed((e, p) => e.setCaret(p).then(() => e.caretGeometry()), { i: ci, o: at });
await clickAt(g.page, g.x, g.y + g.h / 2);
await page.keyboard.type(" (typed next to the comment)", { delay: 110 });
await idle();
await pause(1200);
await shot("comment-typed-next-to-range");

// 4. Tracked changes, drawn: inside the insertion is refused; next to it works.
await openFile(path.join(GEN, "word-features.docx"), "?changes=show");
const ti = await ed((e) => { for (let i = 0; i < e.paraCount; i++) if (/<w:ins /.test(e.dt.src(i))) return i; return -1; });
const ins = await ed((e, i) => e.dt.para(i).segs.find((s) => s.noType === "tracked insertion"), ti);
const gi = await ed((e, p) => e.setCaret(p).then(() => e.caretGeometry()), { i: ti, o: ins.off + 3 });
await clickAt(gi.page, gi.x, gi.y + gi.h / 2);
await page.keyboard.type("X");
await idle();
await pause(1200);
await shot("typing-inside-insertion-refused");
const dz = await ed((e) => e.r.dead[0]);
await clickAt(dz.page, dz.x + dz.w / 2, dz.y + dz.h / 2);
await page.keyboard.type("X");
await idle();
await pause(1200);
await shot("typing-inside-deletion-refused");
const gb = await ed((e, p) => e.setCaret(p).then(() => e.caretGeometry()), { i: ti, o: ins.off });
await clickAt(gb.page, gb.x - 1, gb.y + gb.h / 2);
await page.keyboard.type("[next to it] ", { delay: 110 });
await idle();
await pause(1200);
await shot("typed-next-to-insertion");

// 5. View-only.
await page.goto(base + "?mode=view");
await page.setInputFiles("#pick", path.join(CORPUS, "docx-009-headers-footers.docx"));
await page.waitForFunction(() => window.__docx.doc);
await pause(1200);
await shot("view-only-mode");

const video = page.video();
await context.close();
fs.copyFileSync(await video.path(), path.join(OUT, "header-comment-tracked.webm"));
await browser.close();
server.close();
fs.rmSync(tmp, { recursive: true, force: true });
console.log(`wrote ${n} screenshots and header-comment-tracked.webm to ${path.relative(repo, OUT)}`);
