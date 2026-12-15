// p-xlsx scenarios: a workbook that cannot open says why in the status bar (never a crash or a blank
// page), and a macro-enabled workbook (.xlsm) opens, edits and saves as .xlsm. Imported by run.mjs.
// The broken files are made here from a repo fixture; POI's own broken and encrypted files are used
// when OOXML_POI is there.
import fs from "node:fs";
import path from "node:path";
import os from "node:os";
import { rb } from "../../../apps/demo/e2e/ribbon.mjs";

export async function pxlsx(t) {
  const { run, fixture, CORPUS, POI, newPage, open, saves, waitSave, harness, check, cellCenter } = t;
  const F012 = `${CORPUS}/xlsx-012-formulas-names.xlsx`;

  if (run("p-xlsx-open")) {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), "p-xlsx-open-"));
    const good = fs.readFileSync(F012);
    const ole = Buffer.alloc(4096);
    ole.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
    Buffer.from("EncryptionInfo", "utf16le").copy(ole, 600);
    const made = {
      "encrypted.xlsx": [ole, /encrypted \(password-protected\)/],
      "not-a-zip.xlsx": [Buffer.from("this is text, not a workbook"), /not an \.xlsx file/],
      "cut-off.xlsx": [good.subarray(0, good.length - 300), /damaged: its ZIP structure is broken/],
    };
    const cases = Object.entries(made).map(([name, [bytes, re]]) => {
      fs.writeFileSync(path.join(dir, name), bytes);
      return [path.join(dir, name), re];
    });
    // [file, message, message in view mode (null: the viewer shows the sheets; editing says why)]
    for (const [f, re, view] of [
      ["58616.xlsx", /encrypted/],
      ["xlsx-corrupted.xlsx", /not well-formed XML/, null],
      ["poc-xmlbomb.xlsx", /XML bomb/],
      ["duplicate-filename.xlsx", /two parts named/],
    ])
      if (fs.existsSync(`${POI}/${f}`)) cases.push([`${POI}/${f}`, re, view]);
    for (const [file, re, view] of cases) {
      for (const query of ["", "&mode=edit"]) {
        const { ctx, page, errors } = await newPage();
        // As open() does, without waiting for an editor that must not start.
        await page.goto(`${t.BASE}?file=${encodeURIComponent(fixture(file))}${query}`);
        await page.evaluate(() => window.xlsxDemo.ready);
        const st = await page.locator("#status").textContent();
        const cls = await page.locator("#status").getAttribute("class");
        if (!query && view === null) {
          const shown = await page.evaluate(() => window.xlsxDemo.viewer?.sheetCount ?? 0);
          check(`p-xlsx open ${path.basename(file)}: the viewer shows its sheets`, shown > 0, `${shown} sheets; ${cls}: ${st}`);
        } else check(`p-xlsx open ${path.basename(file)}${query}: the status bar says why`, (cls === "error" || cls === "warn") && re.test(st ?? ""), `${cls}: ${st}`);
        check(`p-xlsx open ${path.basename(file)}${query}: no page error, no editor`, errors.length === 0 && !(await page.evaluate(() => !!window.xlsxDemo.editor)), errors.join(" | "));
        await ctx.close();
      }
    }
    fs.rmSync(dir, { recursive: true, force: true });
  }

  // A macro-enabled workbook: edit a cell, the save keeps the macro part and is offered as .xlsm.
  const XLSM = `${POI}/62629_target.xlsm`;
  if (run("p-xlsx-xlsm") && fs.existsSync(XLSM)) {
    const { ctx, page, errors } = await newPage();
    await open(page, fixture(XLSM), "&mode=edit");
    const p = await cellCenter(page, "A1");
    await page.mouse.dblclick(p.x, p.y);
    await page.waitForSelector(".xlsx-cell-input");
    await page.fill(".xlsx-cell-input", "p-xlsx");
    await page.keyboard.press("Enter");
    await waitSave(page, 1);
    const [s] = await saves(page, 0);
    await harness("p-xlsx-xlsm", s);
    const [dl] = await Promise.all([page.waitForEvent("download"), rb(page).click("#download")]);
    check("p-xlsx .xlsm edit: saved as .xlsm", /\.edited\.xlsm$/.test(dl.suggestedFilename()), dl.suggestedFilename());
    check("p-xlsx .xlsm edit: no page errors", errors.length === 0, errors.join(" | "));
    await ctx.close();
  }
}
