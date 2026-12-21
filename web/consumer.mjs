// Install only the packed release into a fresh app. Deliberately no public/
// directory, static copy, plugins, aliases, server routes, or CDN fallbacks.
import { chromium } from "playwright-core";
import { execFileSync } from "node:child_process";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { pathToFileURL } from "node:url";
import assert from "node:assert/strict";
const tmp = fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), "office-consumer-")));
const pack = path.resolve("dist/pages/ooxml-editor.tgz");
const sample = file => path.resolve("dist/pages/viewer/samples", file);
const run = (...args) => execFileSync("npm", args, {cwd:tmp, stdio:"inherit"});
let browser;
async function verify(url, label) {
  const page = await browser.newPage();
  page.setDefaultTimeout(20000);
  const failures = [];
  page.on("pageerror", err => { failures.push(err.message); console.error(err); });
  page.on("console", m => { if (m.type() === "error") console.error(m.text().slice(0,800)); });
  page.on("response", res => { if (res.status() >= 400 && !res.url().endsWith("favicon.ico")) failures.push(res.url()); });
  await page.route("**/*", route => {
    const target = new URL(route.request().url());
    if (/^https?:/.test(target.protocol) && target.origin !== new URL(url).origin) {
      failures.push(target.href);
      return route.abort();
    }
    return route.continue();
  });
  try {
    await page.goto(url);
    const input = page.getByLabel("Choose document");
    const editor = page.frameLocator("iframe");
    await page.getByLabel("View only").check();
    await input.setInputFiles(sample("article.docx"));
    await page.waitForFunction(() => document.querySelector("iframe")?.contentWindow.__docx?.doc?.pageCount > 0);
    assert.ok(await editor.locator("body").evaluate(() => !window.__docx.editor));
    const resources = await page.evaluate(() => performance.getEntriesByType("resource").map(r => r.name));
    if (label === "Vite production") {
      assert.ok(!resources.some(url => /\/(?:edit-|xlsx-|pptx-)/.test(url)), "read-only DOCX loaded unrelated chunks");
      console.log("Production DOCX resources", resources.map(url => url.split("/").at(-1)));
    }
    console.log(label, "read-only DOCX loaded");
    await page.reload();
    for (const file of ["chart.xlsx", "article.docx", "slides.pptx"]) {
      await input.setInputFiles(sample(file));
      await page.waitForFunction(name => {
        const w = document.querySelector("iframe")?.contentWindow;
        return w?.document.getElementById("file")?.textContent === name &&
          !!(w.__demo?.editor || w.__docx?.editor || w.xlsxDemo?.editor);
      }, file);
      console.log(label, file, "ready");
    }
    const first = await page.locator("iframe").elementHandle();
    await editor.locator("#dupslide").click();
    await page.waitForFunction(() => document.querySelector("iframe").contentWindow.__demo.pres?.slideCount === 2);
    await editor.locator("#save").click();
    await page.getByText("Saved in this tab", { exact: true }).waitFor();
    assert.ok(await first.evaluate(el => el.isConnected), "React re-render remounted editor");
    await page.getByRole("button", {name:"Reopen saved copy"}).click();
    await page.waitForFunction(old => !old.isConnected && document.querySelector("iframe")?.contentWindow.__demo?.pres?.slideCount === 2, first);
    assert.deepEqual(failures, []);
    console.log(label, "React saved and reopened two slides without copying assets");
  } catch (err) {
    console.error(label, failures, await page.locator("output").textContent({timeout:1000}).catch(() => ""));
    for (const frame of page.frames()) console.error(frame.url().slice(0,120), await frame.locator("#status").textContent({timeout:1000}).catch(() => ""));
    throw err;
  } finally { await page.close(); }
}
try {
  fs.cpSync("examples/react", tmp, { recursive: true, filter: p => !/(^|\/)(node_modules|dist)$/.test(p) });
  const pkg = JSON.parse(fs.readFileSync(tmp + "/package.json", "utf8"));
  pkg.dependencies["@crysisdeu/ooxml-editor"] = "file:" + pack;
  fs.writeFileSync(tmp + "/package.json", JSON.stringify(pkg));
  run("install", "--no-audit", "--no-fund");
  const { createServer, build, preview } = await import(pathToFileURL(tmp + "/node_modules/vite/dist/node/index.js"));
  const options = { root: tmp, base: "/tools/", logLevel:"error", configFile:false };
  browser = await chromium.launch({executablePath:process.env.OOXML_CHROMIUM});
  const dev = await createServer(options);
  try { await dev.listen(); await verify(dev.resolvedUrls.local[0], "Vite dev"); }
  finally { await dev.close(); }
  await build(options);
  const prod = await preview(options);
  try { await verify(prod.resolvedUrls.local[0], "Vite production"); }
  finally { await prod.close(); }
  // Keep the compiled consumer outside the public Pages output for desktop CI.
  fs.cpSync(tmp + "/dist", "dist/react-check/tools", {recursive:true});
} finally {
  await browser?.close();
  fs.rmSync(tmp, { recursive:true, force:true });
}
