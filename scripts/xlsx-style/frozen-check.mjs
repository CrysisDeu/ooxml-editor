import fs from "node:fs"; import path from "node:path";
// Frozen panes: scroll a 900x600 viewer and read where A1 and B30 are. usage: node frozen-check.mjs <wt> <probes.xlsx> <out.json>
const [WT, FILE, OUT] = process.argv.slice(2);
const { chromium } = await import(path.join(WT, "node_modules/playwright-core/index.mjs"));
const { startServer } = await import(path.join(WT, "apps/demo/server.mjs"));
const server = await startServer(0); const BASE = `http://127.0.0.1:${server.address().port}/`;
const browser = await chromium.launch({ executablePath: process.env.OOXML_CHROMIUM });
const ctx = await browser.newContext({ viewport: { width: 900, height: 600 } });
await ctx.route("**/__fx/**", (r) => r.fulfill({ body: fs.readFileSync(FILE) }));
const page = await ctx.newPage();
await page.goto(`${BASE}?file=${encodeURIComponent("/__fx/probes.xlsx")}&mode=view`); await page.evaluate(() => window.xlsxDemo.ready);
const r = await page.evaluate(async () => { const v = window.xlsxDemo.viewer; const i = v.sheetNames.indexOf("frozen"); await v.goToSheet(i);
  const a = [v.getCellViewportRect("A1"), v.getCellViewportRect("B30"), v.getViewportOffset()];
  await v.setViewportOffset({ x: 200, y: 400 }); await new Promise(r => setTimeout(r, 500));
  return [...a, v.getCellViewportRect("A1"), v.getCellViewportRect("B30"), v.getViewportOffset()]; });
fs.writeFileSync(OUT, JSON.stringify({ before: { A1: r[0], B30: r[1] }, after: { A1: r[3], B30: r[4] } }));
console.log(JSON.stringify(r));
await browser.close(); server.close();
