import assert from "node:assert/strict";

// A genuine save/reopen cycle. A successful callback alone would not prove
// that the drive retained the changed file.
export async function checkDrive(page) {
  const row = page.locator('[data-drive="pptx"]');
  const editor = page.frameLocator("#preview iframe");
  const open = async count => {
    await row.click();
    await editor.locator("#save:enabled").waitFor();
    assert.ok(await editor.locator("#pick").isDisabled());
    assert.equal(await editor.locator("body").evaluate(() => window.__demo.pres.slideCount), count);
  };
  await open(1);
  await editor.locator("#dupslide").click();
  await page.waitForFunction(() => document.querySelector("#preview iframe").contentWindow.__demo.pres?.slideCount === 2);
  await editor.locator("#save").click();
  await page.getByText("Saved in this tab", { exact: true }).waitFor();
  await page.click("#close");
  await page.locator("#preview iframe").waitFor({ state: "detached" });
  await open(2);
  await page.click("#close");
  await page.locator("#preview iframe").waitFor({ state: "detached" });
  console.log("Drive: duplicated a slide, saved to the same ID and reopened a two-slide deck");
}
