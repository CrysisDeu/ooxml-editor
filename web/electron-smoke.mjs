import { _electron as electron } from "playwright-core";
import { checkDrive } from "./drive-smoke.mjs";
import path from "node:path";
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
} finally {
  await desktop.close();
}
