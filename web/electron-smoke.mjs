import { _electron as electron } from "playwright-core";
import { checkDrive } from "./drive-smoke.mjs";
import path from "node:path";
import fs from "node:fs";
import assert from "node:assert/strict";
const desktop = await electron.launch({
  executablePath: process.env.ELECTRON_PATH,
  args: [path.resolve("web/electron.cjs")],
  timeout: 45000,
});
try {
  const page = await desktop.firstWindow();
  page.on("pageerror", e => console.error(e));
  page.on("console", m => { if (m.type() === "error") console.error(m.text()); });
  page.on("requestfailed", r => console.error(r.url(), r.failure()));
  console.log("Electron", await desktop.evaluate(() => process.versions.electron));
  await page.waitForURL("app://office/index.html");
  await checkDrive(page);
  for (const key of ["docx", "xlsx"]) {
    await page.click('[data-drive="' + key + '"]');
    const editor = page.frameLocator("#preview iframe");
    await editor.locator("#status").waitFor({ state: "attached" });
    await page.waitForFunction(() => !!document.querySelector("#preview iframe").contentWindow.xlsxDemo);
    await editor.locator("body").evaluate(async () => {
      await window.xlsxDemo.ready;
      if (!(window.__docx.editor || window.xlsxDemo.editor)) throw new Error(document.querySelector("#status").textContent);
    });
    console.log("Electron opened " + key + " in edit mode");
    await page.click("#close");
    await page.locator("#preview iframe").waitFor({ state: "detached" });
  }
  if (fs.existsSync("dist/react-check/tools/index.html")) {
    // Serve the app compiled by Vite from the same custom scheme.
    fs.cpSync("dist/react-check/tools", "dist/pages/tools", {recursive:true});
    try {
      await page.goto("app://office/tools/index.html");
      await page.getByLabel("Choose document").setInputFiles(path.resolve("dist/pages/viewer/samples/chart.xlsx"));
      await page.waitForFunction(() => !!document.querySelector("iframe")?.contentWindow.xlsxDemo?.editor);
      assert.equal(await page.locator("iframe").getAttribute("src"), null);
      console.log("Direct React import in Electron opened XLSX with no HTTP server");
    } finally {
      fs.rmSync("dist/pages/tools", {recursive:true, force:true});
    }
  }
} finally {
  await desktop.close();
}
