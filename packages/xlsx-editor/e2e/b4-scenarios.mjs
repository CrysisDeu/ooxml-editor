// b4 scenarios: sheets add/rename/delete/move, fill down/right, find and replace. Imported by run.mjs.
// Evidence goes to docs/evidence/b4 and uses upstream (public) fixtures only.
import fs from "node:fs";
import path from "node:path";
import { openPackage } from "@ooxml-editor/opc-patch";
import { rb } from "../../../apps/demo/e2e/ribbon.mjs";

export async function b4(t) {
  const { run, fixture, CORPUS, POI, newPage, open, cellCenter, saves, waitSave, harness, check, displayText, statusText, REPO, evidence } = t;
  const EV = path.join(REPO, "docs/evidence/b4");
  if (evidence) fs.mkdirSync(EV, { recursive: true });
  const shot = async (page, name) => { if (evidence) await page.screenshot({ path: path.join(EV, name), fullPage: true }); };
  const select = (page, ref) => page.evaluate((r) => window.xlsxDemo.viewer.setSelection(r), ref);
  const text = async (bytes, part) => (await openPackage(bytes)).readText(part);
  const tabs = (page) => page.evaluate(() => window.xlsxDemo.viewer.sheetNames);
  const current = (page) => page.evaluate(() => window.xlsxDemo.viewer.sheetNames[window.xlsxDemo.viewer.sheetIndex]);
  const pageHash = (page) => page.evaluate(() => { const b = window.xlsxDemo.editor.session.bytes; let h = 0; for (const x of b) h = (h * 31 + x) >>> 0; return `${b.length}:${h}`; });
  const clearStatus = (page) => page.evaluate(() => { document.querySelector("#status").textContent = ""; });
  const waitStatus = (page, re) => page.waitForFunction((src) => new RegExp(src).test(document.querySelector("#status").textContent), re.source, { timeout: 30000 });
  const undoAll = async (page, n) => {
    for (let k = 0; k < n; k++) {
      await clearStatus(page);
      await rb(page).click("#undo");
      await waitStatus(page, /^Undone/);
    }
  };

  // Sheets on xlsx-014 (3 sheets, one hidden): add, rename, move, delete.
  if (run("b4-sheets")) {
    const key = fixture(`${CORPUS}/xlsx-014-sheets-tabs.xlsx`);
    const { ctx, page, errors } = await newPage();
    page.on("dialog", (d) => (d.type() === "prompt" ? d.accept("Summary 2026") : d.accept()));
    await open(page, key, "&mode=edit");
    const orig = await pageHash(page);
    await rb(page).click("#addsheet");
    await waitSave(page, 1);
    let [s] = await saves(page, 0);
    check("b4 + Sheet: new part, tab Sheet4 shown", JSON.stringify(s.addedParts) === '["xl/worksheets/sheet4.xml"]' && (await tabs(page)).includes("Sheet4") && (await current(page)) === "Sheet4", `${JSON.stringify(s.addedParts)} ${await tabs(page)} ${await current(page)}`);
    // Typing into the empty new sheet adds a printed page, which L8 counts as a FAIL (pages 2 -> 3);
    // that case is covered by the Node test (L1-L7) and listed in docs/handover/b4.md.
    await shot(page, "01-added-sheet.png");
    await rb(page).click("#renamesheet");
    await waitSave(page, 2);
    check("b4 Rename sheet: tab is now Summary 2026", (await tabs(page)).includes("Summary 2026") && (await current(page)) === "Summary 2026", `${await tabs(page)}`);
    await rb(page).click("#sheetleft");
    await waitSave(page, 3);
    check("b4 ◀ Move: Summary 2026 is third", (await tabs(page))[2] === "Summary 2026" && (await current(page)) === "Summary 2026", `${await tabs(page)}`);
    await shot(page, "02-renamed-moved.png");
    [s] = await saves(page, 2);
    check("b4 move wrote <sheets> in the new order", /<sheet name="xlsx-014"[^>]*\/><sheet name="Tab colour"[^>]*\/><sheet name="Summary 2026"[^>]*\/><sheet name="Hidden"/.test(await text(s.after, "xl/workbook.xml")));
    // Delete the added sheet again.
    await rb(page).click("#delsheet");
    await waitSave(page, 4);
    [s] = await saves(page, 3);
    check("b4 Delete sheet: part and tab gone", JSON.stringify(s.removedParts) === '["xl/worksheets/sheet4.xml"]' && !(await tabs(page)).includes("Summary 2026"), `${JSON.stringify(s.removedParts)} ${await tabs(page)}`);
    await undoAll(page, 4);
    check("b4 sheets: undo x4 returns the original bytes", (await pageHash(page)) === orig);
    for (const [i, x] of (await saves(page, 0)).entries()) await harness(`b4 sheets #${i + 1} ${x.action}`, x);
    check("b4-sheets: no page errors", errors.length === 0, errors.join(" | "));
    await ctx.close();
  }

  // Refusal: the only sheet of xlsx-012 cannot be deleted.
  if (run("b4-refuse")) {
    const key = fixture(`${CORPUS}/xlsx-012-formulas-names.xlsx`);
    const { ctx, page } = await newPage();
    page.on("dialog", (d) => d.accept());
    await open(page, key, "&mode=edit");
    await clearStatus(page);
    await rb(page).click("#delsheet");
    await page.waitForFunction(() => document.querySelector("#status").textContent.length > 0);
    const st = await statusText(page);
    check("b4 deleting the last visible sheet is refused with a message, nothing saved", /at least one visible sheet/.test(st) && (await page.evaluate(() => window.xlsxDemo.editor.saves.length)) === 0, st);
    await shot(page, "03-refused-last-sheet.png");
    await ctx.close();
  }

  // Rename a sheet other sheets refer to (POI ForShifting): formulas, names and app.xml follow.
  if (run("b4-rename-refs") && fs.existsSync(`${POI}/ForShifting.xlsx`)) {
    const key = fixture(`${POI}/ForShifting.xlsx`);
    const { ctx, page } = await newPage();
    page.on("dialog", (d) => d.accept("Data 2026"));
    await open(page, key, "&mode=edit");
    await rb(page).click("#renamesheet");
    await waitSave(page, 1);
    const [s] = await saves(page, 0);
    check("b4 rename Sheet1: Sheet2's formula and the names use 'Data 2026'", /300\+'Data 2026'!B2/.test(await text(s.after, "xl/worksheets/sheet2.xml")) && /'Data 2026'!\$I\$1:\$I\$2/.test(await text(s.after, "xl/workbook.xml")) && /<vt:lpstr>Data 2026<\/vt:lpstr>/.test(await text(s.after, "docProps/app.xml")));
    await harness("b4 rename with references", s);
    await ctx.close();
  }

  // Fill down / right with the keyboard on xlsx-012.
  if (run("b4-fill")) {
    const key = fixture(`${CORPUS}/xlsx-012-formulas-names.xlsx`);
    const { ctx, page } = await newPage();
    await open(page, key, "&mode=edit");
    await select(page, "G11:G12");
    await page.locator("#viewer [tabindex]").first().focus();
    await page.keyboard.press("Control+D");
    await waitSave(page, 1);
    let [s] = await saves(page, 0);
    check("b4 Ctrl+D: G12 = C8*D8/10^6 = 0.499554", /<c r="G12" s="5"><f>C8\*D8\/10\^6<\/f><v>0.499554<\/v><\/c>/.test(await text(s.after, "xl/worksheets/sheet1.xml")));
    check("b4 Ctrl+D: viewer shows G12", String(await displayText(page, "G12")).includes("0.4996"), JSON.stringify(await displayText(page, "G12")));
    await select(page, "B7:D7");
    await page.locator("#viewer [tabindex]").first().focus();
    await page.keyboard.press("Control+R");
    await waitSave(page, 2);
    [s] = await saves(page, 1);
    const x = await text(s.after, "xl/worksheets/sheet1.xml");
    check("b4 Ctrl+R: C7 and D7 become the text A0", /<c r="C7" t="s"><v>8<\/v><\/c><c r="D7" t="s"><v>8<\/v><\/c>/.test(x));
    check("b4 Ctrl+R recalculates G9 and G11 (A0 is text now)", s.recalculated.includes("xlsx-012!G11"), s.recalculated.join());
    await select(page, "C7");
    await shot(page, "04-fill.png");
    await clearStatus(page);
    await rb(page).click("#undo");
    await waitStatus(page, /^Undone/);
    check("b4 fill right is one undo step", await page.evaluate(() => window.xlsxDemo.editor.session.canUndo));
    for (const [i, y] of (await saves(page, 0)).entries()) await harness(`b4 fill #${i + 1} ${y.action}`, y);
    await ctx.close();
  }

  // Find and replace on xlsx-012.
  if (run("b4-find")) {
    const key = fixture(`${CORPUS}/xlsx-012-formulas-names.xlsx`);
    const { ctx, page } = await newPage();
    await open(page, key, "&mode=edit");
    await select(page, "A1");
    await rb(page).fill("#find", "mm");
    await rb(page).click("#findnext");
    await waitStatus(page, /^Found/);
    const a = await page.evaluate(() => window.xlsxDemo.viewer.selectionState.activeCell);
    await rb(page).click("#findnext");
    await waitStatus(page, /2 of 2/);
    const b = await page.evaluate(() => window.xlsxDemo.viewer.selectionState.activeCell);
    check("b4 Find next: C6 then D6", a.row === 6 && a.col === 3 && b.row === 6 && b.col === 4, JSON.stringify([a, b]));
    await rb(page).fill("#find", "SUM");
    await rb(page).click("#findnext");
    await waitStatus(page, /1 of 1/);
    check("b4 Find in values only: the label F9, not the formula G9", JSON.stringify(await page.evaluate(() => window.xlsxDemo.viewer.selectionState.activeCell)) === '{"row":9,"col":6}');
    await rb(page).fill("#find", "mm");
    await rb(page).fill("#replace", "MM");
    await rb(page).check("#matchCase");
    await rb(page).click("#replaceall");
    await waitSave(page, 1);
    let [s] = await saves(page, 0);
    check("b4 Replace all: 2 cells, one step", /replace 2/.test(s.action) && String(await displayText(page, "C6")).includes("Width MM"), `${s.action} ${JSON.stringify(await displayText(page, "C6"))}`);
    await rb(page).fill("#find", "10^6");
    await rb(page).fill("#replace", "1000000");
    await rb(page).check("#inFormulas");
    await rb(page).click("#replaceall");
    await waitSave(page, 2);
    [s] = await saves(page, 1);
    check("b4 Replace all in formulas: G11 formula rewritten, value kept", /<f>C7\*D7\/1000000<\/f><v>0.999949<\/v>/.test(await text(s.after, "xl/worksheets/sheet1.xml")));
    // Review 14, finding 12: Escape on the Find and Select panel gives the grid the focus, so Ctrl+F works again.
    const findBtn = page.locator("[aria-controls]").filter({ hasText: /Find/ }).first();
    if ((await findBtn.getAttribute("aria-expanded")) !== "true") await findBtn.click();
    const opened = await findBtn.getAttribute("aria-expanded");
    await page.keyboard.press("Escape");
    const away = await page.evaluate(() => !document.activeElement?.closest("#chrome") && document.activeElement !== document.body);
    const where = await page.evaluate(() => `${document.activeElement?.tagName}#${document.activeElement?.id}.${document.activeElement?.className}`);
    await page.keyboard.press("Control+f");
    check("b4 Escape on Find gives the grid the focus; Ctrl+F opens Find again", away && (await page.locator("#find").isVisible()), JSON.stringify({ opened, away, where }));
    await page.keyboard.press("Escape");
    await select(page, "C6");
    await shot(page, "05-find-replace.png");
    for (const [i, y] of (await saves(page, 0)).entries()) await harness(`b4 replace #${i + 1} ${y.action}`, y);
    await ctx.close();
  }
}
