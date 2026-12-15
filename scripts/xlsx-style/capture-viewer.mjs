// Render each sheet of each .xlsx in our demo's view-only mode and save: canvas PNG + per-cell rect + displayText.
// usage: node capture-viewer.mjs <repo-wt> <outdir> <file.xlsx>...   (env MAXR, MAXC, SHEETS)
import fs from "node:fs";
import path from "node:path";
const [WT, OUT, ...FILES] = process.argv.slice(2);
const { chromium } = await import(path.join(WT, "node_modules/playwright-core/index.mjs"));
const CHROME = process.env.OOXML_CHROMIUM;
const MAXR = +(process.env.MAXR ?? 60), MAXC = +(process.env.MAXC ?? 20), SHEETS = +(process.env.SHEETS ?? 3);
const { startServer } = await import(path.join(WT, "apps/demo/server.mjs"));
const server = await startServer(0);
const BASE = `http://127.0.0.1:${server.address().port}/`;
const browser = await chromium.launch({ executablePath: CHROME });
fs.mkdirSync(OUT, { recursive: true });
const colName = (c) => { let s = ""; for (c++; c; c = Math.floor((c - 1) / 26)) s = String.fromCharCode(65 + ((c - 1) % 26)) + s; return s; };
for (const file of FILES) {
  const base = path.basename(file).replace(/\.xls[xm]$/i, "");
  const ctx = await browser.newContext({ viewport: { width: +(process.env.VW ?? 1800), height: +(process.env.VH ?? 4200) }, deviceScaleFactor: 1 });
  await ctx.route("**/__fx/**", (r) => r.fulfill({ body: fs.readFileSync(file), contentType: "application/octet-stream" }));
  const page = await ctx.newPage();
  const errors = [];
  page.on("pageerror", (e) => errors.push(String(e)));
  try {
    await page.goto(`${BASE}?file=${encodeURIComponent("/__fx/" + path.basename(file))}&mode=view`);
    await page.evaluate(() => window.xlsxDemo.ready);
    const n = await page.evaluate(() => window.xlsxDemo.viewer.sheetCount);
    const meta = { file, sheets: [], errors };
    for (let s = 0; s < Math.min(n, SHEETS); s++) {
      const info = await page.evaluate(async ({ s, MAXR, MAXC }) => {
        const v = window.xlsxDemo.viewer;
        if (v.sheetIndex !== s) await v.goToSheet(s);
        v.setScale(1);
        await v.setViewportOffset({ x: 0, y: 0 });
        await v.relayout();
        for (let i = 0; i < 6; i++) await new Promise((r) => requestAnimationFrame(r));
        await new Promise((r) => setTimeout(r, 400));
        const c = v.canvasElement.getBoundingClientRect();
        const cells = [];
        const col = (c) => { let x = ""; for (c++; c; c = Math.floor((c - 1) / 26)) x = String.fromCharCode(65 + ((c - 1) % 26)) + x; return x; };
        for (let r = 0; r < MAXR; r++) for (let cc = 0; cc < MAXC; cc++) {
          const ref = col(cc) + (r + 1);
          const rect = v.getCellViewportRect(ref);
          cells.push({ ref, r, c: cc, rect });
        }
        let texts = {};
        try {
          v.setSelection(`A1:${col(MAXC - 1)}${MAXR}`);
          const ctxt = v.getSelectionContext({ maxCells: 10000 });
          for (const cell of ctxt?.cells ?? []) texts[col(cell.address.col - 1) + cell.address.row] = { t: cell.displayText, a: cell.address };
          v.setSelection("XFD1048576");
        } catch (e) { texts = { error: String(e) }; }
        // the viewport origin inside the canvas: A1's rect is relative to it
        const host = document.getElementById("viewer").getBoundingClientRect();
        return { name: v.sheetNames[s], canvas: { x: c.left, y: c.top, w: c.width, h: c.height }, host: { x: host.left, y: host.top, w: host.width, h: host.height }, cells, texts };
      }, { s, MAXR, MAXC });
      await page.evaluate(() => new Promise((r) => setTimeout(r, 300)));
      const png = path.join(OUT, `${base}__s${s}.viewer.png`);
      await page.locator("#viewer").screenshot({ path: png });
      info.png = png;
      // frozen panes: where A1 is after scrolling right and down (unchanged when it is frozen)
      info.scrolled = await page.evaluate(async () => {
        const v = window.xlsxDemo.viewer;
        await v.setViewportOffset({ x: 300, y: 600 });
        await v.relayout();
        for (let i = 0; i < 4; i++) await new Promise((r) => requestAnimationFrame(r));
        const a1 = v.getCellViewportRect("A1");
        await v.setViewportOffset({ x: 0, y: 0 });
        const b30 = v.getCellViewportRect("B30");
        await v.setViewportOffset({ x: 0, y: 0 });
        return { A1: a1, B30: b30 };
      });
      meta.sheets.push(info);
    }
    fs.writeFileSync(path.join(OUT, `${base}.viewer.json`), JSON.stringify(meta));
    console.log("ok", base, meta.sheets.length, errors.length ? "errors:" + errors.length : "");
  } catch (e) {
    console.log("fail", base, String(e).slice(0, 200));
  }
  await ctx.close();
}
await browser.close();
server.close();
