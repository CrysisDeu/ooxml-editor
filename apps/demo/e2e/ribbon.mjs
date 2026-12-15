// The demo's commands sit in ribbon tabs and menus (index.html): a control in a tab that is not
// shown, or in a closed menu, is hidden, so a test first clicks its tab and opens its menu, as a
// person would. rb(page).click("#x") is
// page.click("#x") after that; the same for selectOption, fill, check, uncheck and press.
// Controls outside the ribbon (the title bar, the task pane, the document) are left as they are.

/** Click the ribbon tab that holds `sel`, when that tab is not the one shown. */
export async function reveal(page, sel) {
  const tab = await page.evaluate((s) => {
    const panel = document.querySelector(s)?.closest("[role=tabpanel]");
    return panel && panel.hidden ? panel.getAttribute("aria-labelledby") : null;
  }, sel);
  if (tab) await page.click(`#${tab}`);
  // A command inside a closed ribbon menu (Excel's Insert ▾, Format ▾, Find & Select ▾; Word's Find): open it first.
  const opener = await page.evaluate((s) => {
    const menu = document.querySelector(s)?.closest(".menu");
    return menu && menu.hidden ? menu.id : null;
  }, sel);
  if (opener) await page.click(`[aria-controls="${opener}"]`);
}

export function rb(page) {
  const wrap = (m) => async (sel, ...args) => {
    await reveal(page, sel);
    return page[m](sel, ...args);
  };
  return { click: wrap("click"), selectOption: wrap("selectOption"), fill: wrap("fill"), check: wrap("check"), uncheck: wrap("uncheck"), press: wrap("press") };
}
