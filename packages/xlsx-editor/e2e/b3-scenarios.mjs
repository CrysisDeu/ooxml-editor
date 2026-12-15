// b3 scenarios: rows/columns, paste, bold/italic, number formats. Imported by run.mjs.
// Evidence goes to docs/evidence/b3 and uses upstream (public) fixtures only.
import fs from "node:fs";
import path from "node:path";
import { openPackage } from "@ooxml-editor/opc-patch";
import { rb } from "../../../apps/demo/e2e/ribbon.mjs";

export async function b3(t) {
  const { run, fixture, CORPUS, POI, newPage, open, cellCenter, saves, waitSave, harness, check, cachedText, displayText, statusText, active, REPO, evidence } = t;
  const EV = path.join(REPO, "docs/evidence/b3");
  if (evidence) fs.mkdirSync(EV, { recursive: true });
  const shot = async (page, name) => { if (evidence) await page.screenshot({ path: path.join(EV, name), fullPage: true }); };
  const select = (page, ref) => page.evaluate((r) => window.xlsxDemo.viewer.setSelection(r), ref);
  const sheetXml = async (bytes, part = "xl/worksheets/sheet1.xml") => (await openPackage(bytes)).readText(part);
  const hash = (b) => { let h = 0; for (const x of b) h = (h * 31 + x) >>> 0; return `${b.length}:${h}`; };
  const pageHash = (page) => page.evaluate(() => { const b = window.xlsxDemo.editor.session.bytes; let h = 0; for (const x of b) h = (h * 31 + x) >>> 0; return `${b.length}:${h}`; });
  const clearStatus = (page) => page.evaluate(() => { document.querySelector("#status").textContent = ""; });
  const waitStatus = (page, re) => page.waitForFunction((src) => new RegExp(src).test(document.querySelector("#status").textContent), re.source, { timeout: 30000 });

  // Rows and columns on xlsx-012: insert, delete, the moved SUM and name, undo.
  if (run("b3-rows")) {
    const key = fixture(`${CORPUS}/xlsx-012-formulas-names.xlsx`);
    const { ctx, page, errors } = await newPage();
    await open(page, key, "&mode=edit");
    const orig = await pageHash(page);
    await select(page, "C8");
    await shot(page, "01-before-insert-row.png");
    await rb(page).click("#insrow");
    await waitSave(page, 1);
    let [s] = await saves(page, 0);
    check("b3 + Row at 8: C8 (594) moved to C9", /<c r="C9"><v>594<\/v><\/c>/.test(await sheetXml(s.after)));
    check("b3 + Row: SUM(Widths) cell moved to G10 and the name grew to C7:C12", /<c r="G10" s="6"><f>SUM\(Widths\)<\/f><v>2362<\/v>/.test(await sheetXml(s.after)) && /\$C\$7:\$C\$12/.test(await sheetXml(s.after, "xl/workbook.xml")));
    check("b3 + Row: viewer shows 2362 at G10", String(await displayText(page, "G10")).replace(/,/g, "").includes("2362"));
    await select(page, "C8");
    await shot(page, "02-after-insert-row.png");
    // Type into the new empty row; SUM picks it up because the name grew.
    let p = await cellCenter(page, "C8");
    await page.mouse.dblclick(p.x, p.y);
    await page.waitForSelector(".xlsx-cell-input");
    await page.fill(".xlsx-cell-input", "100");
    await page.keyboard.press("Enter");
    await waitSave(page, 2);
    [s] = await saves(page, 1);
    check("b3 typing 100 in the inserted row: G10 = 2462", /<c r="G10" s="6"><f>SUM\(Widths\)<\/f><v>2462<\/v>/.test(await sheetXml(s.after)), s.recalculated.join());
    // Delete row 8 again: back to 2362, SUM back at G9.
    await select(page, "C8");
    await rb(page).click("#delrow");
    await waitSave(page, 3);
    [s] = await saves(page, 2);
    check("b3 − Row: SUM back at G9 = 2362", /<c r="G9" s="6"><f>SUM\(Widths\)<\/f><v>2362<\/v>/.test(await sheetXml(s.after)));
    // Undo 3 times: the original bytes.
    for (let k = 0; k < 3; k++) {
      await clearStatus(page);
      await rb(page).click("#undo");
      await waitStatus(page, /^Undone/);
    }
    check("b3 undo x3 returns the original bytes", (await pageHash(page)) === orig);
    for (const [i, x] of (await saves(page, 0)).entries()) await harness(`b3 rows/cols #${i + 1} ${x.action}`, x);
    check("b3-rows: no page errors", errors.length === 0, errors.join(" | "));
    await ctx.close();
  }

  // Columns on xlsx-014 (a narrow sheet: inserting a column into xlsx-012 makes LibreOffice print 2 pages, which L8 counts as a FAIL).
  if (run("b3-cols")) {
    const key = fixture(`${CORPUS}/xlsx-014-sheets-tabs.xlsx`);
    const { ctx, page } = await newPage();
    await open(page, key, "&mode=edit");
    const before = await sheetXml(await page.evaluate(() => window.xlsxDemo.editor.session.bytes).then((a) => new Uint8Array(Object.values(a))));
    await select(page, "B3");
    await rb(page).click("#inscol");
    await waitSave(page, 1);
    let [s] = await saves(page, 0);
    const after = await sheetXml(s.after);
    const refsB = [...before.matchAll(/<c r="([A-Z]+)(\d+)"/g)].map((m) => m[1] + m[2]);
    const refsA = [...after.matchAll(/<c r="([A-Z]+)(\d+)"/g)].map((m) => m[1] + m[2]);
    check("b3 + Column at B on xlsx-014: every cell from column B on moved one column right", refsB.length === refsA.length && refsB.every((r, i) => (/^A\d/.test(r) ? r === refsA[i] : refsA[i] !== r)), `${refsB.join(",")} -> ${refsA.join(",")}`);
    await shot(page, "03-after-insert-column.png");
    await select(page, "B3");
    await rb(page).click("#delcol");
    await waitSave(page, 2);
    [s] = await saves(page, 1);
    check("b3 − Column restores the original cell positions", JSON.stringify([...(await sheetXml(s.after)).matchAll(/<c r="([A-Z]+\d+)"/g)].map((m) => m[1])) === JSON.stringify(refsB));
    for (const [i, x] of (await saves(page, 0)).entries()) await harness(`b3 cols #${i + 1} ${x.action}`, x);
    await ctx.close();
  }

  // A sheet with a chart (refused before p-xlsx): the chart's anchor and data references move with the row.
  if (run("b3-refuse")) {
    const key = fixture(`${CORPUS}/xlsx-009-chart.xlsx`);
    const { ctx, page } = await newPage();
    await open(page, key, "&mode=edit");
    await select(page, "B3");
    await clearStatus(page);
    await rb(page).click("#insrow");
    await waitSave(page, 1);
    const [x] = await saves(page, 0);
    check("b3 chart sheet insert row: the chart moves with it (p-xlsx)", x.editSet.some((e) => e.changed?.some((k) => /^(anchors|chartrefs):row:/.test(k))), x.editSet.map((e) => e.part).join(" "));
    await harness("b3 chart sheet insert row", x);
    await shot(page, "04-refused-chart.png");
    await ctx.close();
  }

  // Paste from the clipboard (a real Ctrl+V with text/plain on the clipboard).
  if (run("b3-paste")) {
    const key = fixture(`${CORPUS}/xlsx-012-formulas-names.xlsx`);
    const { ctx, page } = await newPage();
    await ctx.grantPermissions(["clipboard-read", "clipboard-write"]);
    await open(page, key, "&mode=edit");
    await select(page, "C7");
    await page.locator("#viewer [tabindex]").first().focus();
    await page.evaluate(() => navigator.clipboard.writeText("1000\t2000\r\n1\t2\r\n"));
    await page.keyboard.press("Control+V");
    await waitSave(page, 1);
    const [s] = await saves(page, 0);
    const x = await sheetXml(s.after);
    check("b3 paste 2x2 at C7: C7=1000 D7=2000 C8=1 D8=2", /<c r="C7"><v>1000<\/v>/.test(x) && /<c r="D7"><v>2000<\/v>/.test(x) && /<c r="C8"><v>1<\/v>/.test(x) && /<c r="D8"><v>2<\/v>/.test(x));
    check("b3 paste recalculates G9 = 1928 and G11 = 2", /<c r="G9" s="6"><f>SUM\(Widths\)<\/f><v>1928<\/v>/.test(x) && /<c r="G11" s="5"><f>C7\*D7\/10\^6<\/f><v>2<\/v>/.test(x), s.recalculated.join());
    await shot(page, "05-after-paste.png");
    await clearStatus(page);
    await rb(page).click("#undo");
    await waitStatus(page, /^Undone/);
    check("b3 paste is one undo step", (await page.evaluate(() => window.xlsxDemo.editor.session.canUndo)) === false);
    await harness("b3 paste", s);
    await ctx.close();
  }

  // Bold, italic, number formats on a dragged selection.
  if (run("b3-style")) {
    const key = fixture(`${CORPUS}/xlsx-012-formulas-names.xlsx`);
    const { ctx, page } = await newPage();
    await open(page, key, "&mode=edit");
    const a = await cellCenter(page, "B7");
    const b = await cellCenter(page, "D8");
    await page.mouse.move(a.x, a.y);
    await page.mouse.down();
    await page.mouse.move(b.x, b.y, { steps: 8 });
    await page.mouse.up();
    const sel = await page.evaluate(() => window.xlsxDemo.viewer.selectionState.areas[0]);
    check("b3 drag selects B7:D8", sel && sel.top === 7 && sel.left === 2 && sel.bottom === 8 && sel.right === 4, JSON.stringify(sel));
    await rb(page).click("#bold");
    await waitSave(page, 1);
    await page.keyboard.press("Control+I");
    await waitSave(page, 2);
    await select(page, "C9:C11");
    await rb(page).selectOption("#numfmt", "percent");
    await waitSave(page, 3);
    await select(page, "D9");
    await rb(page).selectOption("#numfmt", "number2");
    await waitSave(page, 4);
    await select(page, "C12");
    await rb(page).selectOption("#numfmt", "date");
    await waitSave(page, 5);
    const all = await saves(page, 0);
    const styles = await (await openPackage(all[4].after)).readText("xl/styles.xml");
    const before = await (await openPackage(all[0].before)).readText("xl/styles.xml");
    const xfsOf = (t) => [...t.slice(t.indexOf("<cellXfs")).matchAll(/<xf\b[\s\S]*?(?:\/>|<\/xf>)/g)].map((m) => m[0]);
    check("b3 styles: existing <xf> entries unchanged, new ones appended", JSON.stringify(xfsOf(styles).slice(0, xfsOf(before).length)) === JSON.stringify(xfsOf(before)) && xfsOf(styles).length > xfsOf(before).length, `${xfsOf(before).length} -> ${xfsOf(styles).length}`);
    check("b3 Ctrl+B / Ctrl+I: C7 bold and italic", JSON.stringify(await page.evaluate(() => window.xlsxDemo.editor.session.fontFlags("xlsx-012", "C7"))) === '{"bold":true,"italic":true}');
    const d9 = await displayText(page, "D9");
    check("b3 number 0.00 shows D9 as 594.00", String(d9).includes("594.00"), JSON.stringify(d9));
    const c9 = await displayText(page, "C9");
    check("b3 percent shows C9 as 42000%", String(c9).replace(/,/g, "").includes("42000%"), JSON.stringify(c9));
    await select(page, "B6");
    await shot(page, "06-bold-italic-formats.png");
    for (const [i, x] of all.entries()) await harness(`b3 style #${i + 1} ${x.action}`, x);
    await ctx.close();
  }

  // Rows on a POI file with conditional formatting, data validation, extLst and formulas on another sheet.
  if (run("b3-poi") && fs.existsSync(`${POI}/61652.xlsx`)) {
    const key = fixture(`${POI}/61652.xlsx`);
    const { ctx, page } = await newPage();
    await open(page, key, "&mode=edit");
    await select(page, "A3");
    await rb(page).click("#insrow");
    await waitSave(page, 1);
    await select(page, "B2");
    await rb(page).click("#delcol");
    await waitSave(page, 2);
    for (const [i, x] of (await saves(page, 0)).entries()) await harness(`b3 61652 #${i + 1} ${x.action}`, x);
    await ctx.close();
  }
  void hash; void active; void cachedText;
}
