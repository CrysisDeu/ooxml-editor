// a4: the saves the b3/b4 e2e had to avoid because L8 compared printed page
// counts. With one page per sheet (and declared added/removed sheets), they
// must pass L1-L10 now. Imported by run.mjs. Upstream (public) fixtures only.
import { rb } from "../../../apps/demo/e2e/ribbon.mjs";
export async function a4(t) {
  const { run, fixture, CORPUS, newPage, open, cellCenter, saves, waitSave, harness, check } = t;
  const select = (page, ref) => page.evaluate((r) => window.xlsxDemo.viewer.setSelection(r), ref);
  const tabs = (page) => page.evaluate(() => window.xlsxDemo.viewer.sheetNames);
  const typeInto = async (page, ref, text) => {
    const p = await cellCenter(page, ref);
    await page.mouse.dblclick(p.x, p.y);
    await page.waitForSelector(".xlsx-cell-input");
    await page.fill(".xlsx-cell-input", text);
    await page.keyboard.press("Enter");
  };

  // b3 avoided this: + Column on xlsx-012 makes the printed sheet wider (was "pages 1 -> 2").
  if (run("a4-wide-column")) {
    const { ctx, page } = await newPage();
    await open(page, fixture(`${CORPUS}/xlsx-012-formulas-names.xlsx`), "&mode=edit");
    await select(page, "B3");
    await rb(page).click("#inscol");
    await waitSave(page, 1);
    const [s] = await saves(page, 0);
    const rows = await harness("a4 + Column on xlsx-012 (wider sheet)", s);
    check("a4 wide column: L8 PASS", rows.find((r) => r.id.startsWith("L8"))?.status === "PASS", rows.find((r) => r.id.startsWith("L8"))?.detail);
    await ctx.close();
  }

  // b4 avoided these: typing into a new empty sheet (was "pages 2 -> 3") and deleting a sheet with content (was "pages 3 -> 2").
  if (run("a4-sheets")) {
    const { ctx, page } = await newPage();
    page.on("dialog", (d) => d.accept());
    await open(page, fixture(`${CORPUS}/xlsx-014-sheets-tabs.xlsx`), "&mode=edit");
    const names = await tabs(page);
    await rb(page).click("#addsheet");
    await waitSave(page, 1);
    await typeInto(page, "A1", "42");
    await waitSave(page, 2);
    // Delete the first sheet, which has content.
    await page.evaluate(() => window.xlsxDemo.viewer.goToSheet(0));
    await rb(page).click("#delsheet");
    await waitSave(page, 3);
    const after = await tabs(page);
    check("a4 sheets: added one, deleted the first", after.length === names.length && !after.includes(names[0]), `${names} -> ${after}`);
    const all = await saves(page, 0);
    for (const [i, x] of all.entries()) await harness(`a4 sheets #${i + 1} ${x.action ?? ""}`.trim(), x);
    await ctx.close();
  }
}
