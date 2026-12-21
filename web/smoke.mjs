// Exercise the exact Pages output at a project subpath, with no vendor aliases.
import { chromium } from "playwright-core";
import { checkDrive } from "./drive-smoke.mjs";
import assert from "node:assert/strict";
import fs from "node:fs";
import http from "node:http";
import path from "node:path";
const root = path.resolve("dist/pages");
const prefix = "/ooxml-editor/";
const types = { ".html": "text/html", ".css": "text/css", ".js": "text/javascript", ".mjs": "text/javascript",
  ".wasm": "application/wasm", ".svg": "image/svg+xml", ".png": "image/png", ".woff2": "font/woff2", ".json": "application/json" };
const server = http.createServer((req, res) => {
  const url = new URL(req.url, "http://localhost");
  const file = path.resolve(root, url.pathname.slice(prefix.length) || "index.html");
  if (!url.pathname.startsWith(prefix) || !file.startsWith(root + path.sep) || !fs.statSync(file, { throwIfNoEntry: false })?.isFile()) {
    res.writeHead(404).end();
    return;
  }
  res.setHeader("content-type", types[path.extname(file)] ?? "application/octet-stream");
  fs.createReadStream(file).pipe(res);
});
await new Promise(resolve => server.listen(0, "127.0.0.1", resolve));
const origin = "http://127.0.0.1:" + server.address().port;
let browser;
try {
  browser = await chromium.launch({ executablePath: process.env.OOXML_CHROMIUM });
  const page = await browser.newPage();
  const failures = [];
  page.on("pageerror", e => failures.push(e.message));
  page.on("response", r => { if (r.status() >= 400 && !r.url().endsWith("favicon.ico")) failures.push(r.url()); });
  await page.route("**/*", route => {
    const url = route.request().url();
    if (url.startsWith("http") && !url.startsWith(origin + "/")) {
      failures.push("External request: " + url);
      return route.abort();
    }
    return route.continue();
  });
  for (const width of [390, 1366]) {
    await page.setViewportSize({ width, height: 840 });
    await page.goto(origin + prefix);
    assert.ok(await page.evaluate(() => document.documentElement.scrollWidth <= innerWidth));
  }
  const canonical = await page.locator('link[rel="canonical"]').getAttribute("href");
  assert.equal(canonical, "https://crysisdeu.github.io/ooxml-editor/");
  assert.ok(fs.readFileSync(path.join(root, "sitemap.xml"), "utf8").includes("<loc>" + canonical + "</loc>"));
  const metadata = JSON.parse(await page.locator('script[type="application/ld+json"]').textContent());
  assert.equal(metadata.url, canonical);
  assert.equal(metadata.codeRepository, "https://github.com/CrysisDeu/ooxml-editor");
  const links = await page.locator("#formats a").evaluateAll(items => items.map(item => item.href));
  assert.equal(new Set(links).size, 6);
  for (const href of links) {
    const sample = new URL(href).searchParams.get("file");
    assert.ok(fs.existsSync(path.join(root, "viewer", sample)));
  }
  for (const format of ["docx", "xlsx", "pptx"]) {
    for (const mode of ["view", "edit"]) {
      await page.goto(origin + prefix);
      await page.click('[data-key="' + format + '"]');
      assert.ok(await page.locator("#shot").evaluate(async img => { await img.decode(); return img.naturalWidth > 0; }));
      await page.click("#" + mode);
      await page.waitForFunction(() => !!window.xlsxDemo);
      await page.evaluate(() => window.xlsxDemo.ready);
      const result = await page.evaluate(fmt => {
        const app = fmt === "docx" ? window.__docx : fmt === "pptx" ? window.__demo : window.xlsxDemo;
        return { loaded: !!(app.doc || app.pres || app.viewer), editing: !!app.editor, status: document.querySelector("#status").textContent };
      }, format);
      assert.ok(result.loaded, result.status);
      assert.equal(result.editing, mode === "edit", result.status);
      console.log(format, mode, result.status);
    }
  }
  await page.goto(origin + prefix);
  await page.setInputFiles("#local", path.join(root, "viewer/samples/slides.pptx"));
  const frame = page.frameLocator("#preview iframe");
  await frame.locator("#save:enabled").waitFor();
  await page.click("#close");
  await page.locator("#preview iframe").waitFor({ state: "detached" });
  await checkDrive(page);
  assert.deepEqual(failures, []);
} finally {
  await browser?.close();
  server.closeAllConnections();
  server.close();
}
