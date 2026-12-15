// f2 scenarios: cell formatting, format painter, column widths and row heights (dialog,
// auto-fit, drag), hide/unhide, merge, freeze, sort, filter, dropdown lists, notes. Imported
// by run.mjs. Every save goes through the harness (L1-L13 with reopen), and each scenario
// undoes back to the original bytes. Public fixtures only (repo fixtures and POI).
import fs from "node:fs";
import path from "node:path";
import { openPackage } from "@ooxml-editor/opc-patch";
import { rb } from "../../../apps/demo/e2e/ribbon.mjs";

export async function f2(t) {
  const { run, fixture, CORPUS, POI, newPage, open, saves, waitSave, harness, check, REPO, evidence } = t;
  const EV = path.join(REPO, "docs/evidence/f2");
  if (evidence) fs.mkdirSync(EV, { recursive: true });
  const shot = async (page, name) => { if (evidence) await page.screenshot({ path: path.join(EV, name), fullPage: true }); };
  const text = async (bytes, part) => (await openPackage(bytes)).readText(part);
  const SHEET = "xl/worksheets/sheet1.xml";
  const pageHash = (page) => page.evaluate(() => { const b = window.xlsxDemo.editor.session.bytes; let h = 0; for (const x of b) h = (h * 31 + x) >>> 0; return `${b.length}:${h}`; });
  const count = (page) => page.evaluate(() => window.xlsxDemo.editor.saves.length);
  /** Select a block with the active cell at (row, col). */
  const select = (page, top, left, bottom = top, right = left, active = { row: top, col: left }) =>
    page.evaluate(([a, b, c, d, e]) => window.xlsxDemo.viewer.setSelection({ areas: [{ kind: "cells", top: a, left: b, bottom: c, right: d }], activeAreaIndex: 0, activeCell: e, extensionAnchor: e }), [top, left, bottom, right, active]);
  /** Do one UI action and wait for its save; returns the save record. */
  const step = async (page, act) => {
    const n = await count(page);
    await act();
    await waitSave(page, n + 1);
    return (await saves(page, n))[0];
  };
  /** The action is refused: a status warning and no save. */
  const refused = async (page, act, re) => {
    const n = await count(page);
    await page.evaluate(() => { document.querySelector("#status").textContent = ""; });
    await act();
    await page.waitForFunction(() => document.querySelector("#status").textContent !== "", null, { timeout: 30000 });
    const st = await page.locator("#status").textContent();
    return { ok: (await count(page)) === n && re.test(st ?? ""), st };
  };
  const undoAll = async (page) => {
    while (await page.evaluate(() => window.xlsxDemo.editor.session.canUndo)) {
      await page.evaluate(() => { document.querySelector("#status").textContent = ""; });
      await rb(page).click("#undo");
      await page.waitForFunction(() => /^Undone/.test(document.querySelector("#status").textContent), null, { timeout: 30000 });
    }
  };
  const answers = [];
  const onDialog = (d) => (d.type() === "prompt" ? d.accept(answers.shift() ?? "") : d.accept());
  const fmt = (page, ref) => page.evaluate((r) => window.xlsxDemo.editor.session.cellFormat("xlsx-012", r), ref);
  const F012 = `${CORPUS}/xlsx-012-formulas-names.xlsx`;

  // Formatting through the toolbar on xlsx-012 B7:D9.
  if (run("f2-format")) {
    const { ctx, page, errors } = await newPage();
    page.on("dialog", onDialog);
    await open(page, fixture(F012), "&mode=edit");
    const orig = await pageHash(page);
    await select(page, 7, 2, 9, 4);
    await step(page, () => rb(page).selectOption("#xfont", "Arial"));
    await step(page, () => rb(page).selectOption("#xsize", "14"));
    await step(page, () => rb(page).click("#xunderline"));
    await step(page, () => rb(page).fill("#xcolor", "#c00000"));
    let f = await fmt(page, "C8");
    check("f2 font name, size, underline, colour on C8", f?.font.name === "Arial" && f.font.size === 14 && f.font.underline && f.font.color === "FFC00000", JSON.stringify(f));
    await step(page, () => rb(page).fill("#xfill", "#ffff00"));
    check("f2 fill colour on D9", (await fmt(page, "D9"))?.fill === "FFFFFF00");
    await step(page, () => rb(page).click("#xnofill"));
    check("f2 no fill", (await fmt(page, "D9"))?.fill === null);
    await rb(page).selectOption("#xbstyle", "medium");
    await rb(page).fill("#xbcolor", "#0000ff");
    let s = await step(page, () => rb(page).selectOption("#xborder", "all"));
    check("f2 all borders: medium blue sides written", /<border><left style="medium"><color rgb="FF0000FF"\/><\/left><right style="medium"/.test(await text(s.after, "xl/styles.xml")));
    s = await step(page, () => rb(page).selectOption("#xborder", "none"));
    await rb(page).selectOption("#xbstyle", "thick");
    s = await step(page, () => rb(page).selectOption("#xborder", "outer"));
    check("f2 outside borders leave the middle cell C8", !s.editSet.some((e) => e.changed?.includes("cell:C8")), s.editSet.map((e) => e.changed).join(" "));
    await step(page, () => rb(page).click("#xhalign-center"));
    await step(page, () => rb(page).click("#xvalign-top"));
    await step(page, () => rb(page).click("#xwrap"));
    f = await fmt(page, "B7");
    check("f2 centre, top, wrap on B7", f?.align.horizontal === "center" && f.align.vertical === "top" && f.align.wrap, JSON.stringify(f?.align));
    await step(page, () => rb(page).click("#xindent"));
    await step(page, () => rb(page).click("#xindent"));
    await step(page, () => rb(page).click("#xoutdent"));
    f = await fmt(page, "B7");
    check("f2 indent twice, outdent once: indent 1, left", f?.align.indent === 1 && f.align.horizontal === "left", JSON.stringify(f?.align));
    await shot(page, "01-formatting.png");
    // Format painter: B7 onto C13:D14.
    await select(page, 7, 2);
    await rb(page).click("#xpainter");
    await select(page, 13, 3, 14, 4);
    s = await step(page, () => rb(page).click("#xpainter"));
    const wbc = await page.evaluate(async () => { const s = window.xlsxDemo.editor.session; return [await s.cellFormat("xlsx-012", "B7"), await s.cellFormat("xlsx-012", "D14")]; });
    check("f2 format painter: D14 has B7's format", JSON.stringify(wbc[0]) === JSON.stringify(wbc[1]), JSON.stringify(wbc));
    const all = await saves(page, 0);
    await undoAll(page);
    check("f2-format: undo returns the original bytes", (await pageHash(page)) === orig);
    for (const [i, x] of all.entries()) await harness(`f2 format #${i + 1} ${x.input}`, x);
    check("f2-format: no page errors", errors.length === 0, errors.join(" | "));
    await ctx.close();
  }

  // Column widths and row heights: dialog, auto-fit, drag, hide and unhide.
  if (run("f2-layout")) {
    const { ctx, page, errors } = await newPage();
    page.on("dialog", onDialog);
    await open(page, fixture(F012), "&mode=edit");
    const orig = await pageHash(page);
    await select(page, 7, 3, 7, 4);
    answers.push("20");
    let s = await step(page, () => rb(page).click("#xcolwidth"));
    check("f2 column width 20 on C:D", /<col min="3" max="3" width="20" customWidth="1"\/><col min="4" max="4" width="20" customWidth="1"\/>/.test(await text(s.after, SHEET)));
    await select(page, 7, 2);
    s = await step(page, () => rb(page).click("#xcolfit"));
    check("f2 auto-fit column B (bestFit)", /<col min="2" max="2" width="\d+" bestFit="1" customWidth="1"\/>/.test(await text(s.after, SHEET)));
    await select(page, 7, 2, 8, 2);
    answers.push("30");
    s = await step(page, () => rb(page).click("#xrowheight"));
    check("f2 row height 30 on rows 7:8", /<row r="7" ht="30" customHeight="1">/.test(await text(s.after, SHEET)));
    s = await step(page, () => rb(page).click("#xrowfit"));
    check("f2 auto-fit rows 7:8 drops the height", /<row r="7">/.test(await text(s.after, SHEET)));
    // Drag the right edge of column D's header, then the bottom edge of row 9's header.
    await page.evaluate(() => window.xlsxDemo.viewer.setViewportOffset({ x: 0, y: 0 }));
    const geo = await page.evaluate(() => {
      const v = window.xlsxDemo.viewer, c = v.canvasElement.getBoundingClientRect();
      const d = v.getCellViewportRect("D1"), a = v.getCellViewportRect("A9");
      return { colX: c.left + d.x + d.width, headY: c.top + d.y - 8, rowY: c.top + a.y + a.height, headX: c.left + a.x - 10, w: d.width, h: a.height };
    });
    s = await step(page, async () => {
      await page.mouse.move(geo.colX, geo.headY);
      await page.mouse.down();
      await page.mouse.move(geo.colX + 30, geo.headY, { steps: 4 });
      await page.mouse.up();
    });
    const dw = /<col min="4" max="4" width="([\d.]+)" customWidth="1"\/>/.exec(await text(s.after, SHEET));
    check("f2 drag column D's edge 30 px wider", !!dw && Number(dw[1]) > 20, `${s.action} ${dw?.[1]} (was 20, ${geo.w} px)`);
    s = await step(page, async () => {
      await page.mouse.move(geo.headX, geo.rowY);
      await page.mouse.down();
      await page.mouse.move(geo.headX, geo.rowY + 20, { steps: 4 });
      await page.mouse.up();
    });
    const dh = /<row r="9" ht="([\d.]+)" customHeight="1">/.exec(await text(s.after, SHEET));
    check("f2 drag row 9's edge 20 px taller", !!dh && Number(dh[1]) > geo.h * 0.75, `${s.action} ${dh?.[1]} (${geo.h} px)`);
    await select(page, 10, 2, 11, 2);
    s = await step(page, () => rb(page).selectOption("#xhide", "hide-row"));
    check("f2 hide rows 10:11", /<row r="10" hidden="1">/.test(await text(s.after, SHEET)));
    await select(page, 9, 2, 12, 2);
    s = await step(page, () => rb(page).selectOption("#xhide", "unhide-row"));
    check("f2 unhide rows", !/hidden="1"/.test(await text(s.after, SHEET)));
    await select(page, 7, 5);
    s = await step(page, () => rb(page).selectOption("#xhide", "hide-col"));
    check("f2 hide column E", /<col min="5" max="5" width="2" hidden="1" customWidth="1"\/>/.test(await text(s.after, SHEET)));
    await select(page, 7, 4, 7, 6);
    s = await step(page, () => rb(page).selectOption("#xhide", "unhide-col"));
    check("f2 unhide column E", !/hidden="1"/.test(await text(s.after, SHEET)));
    const r = await refused(page, async () => { answers.push("300"); await rb(page).click("#xcolwidth"); }, /at most 255/);
    check("f2 width 300 refused", r.ok, r.st);
    await shot(page, "02-layout.png");
    const all = await saves(page, 0);
    await undoAll(page);
    check("f2-layout: undo returns the original bytes", (await pageHash(page)) === orig);
    for (const [i, x] of all.entries()) await harness(`f2 layout #${i + 1} ${x.input}`, x);
    check("f2-layout: no page errors", errors.length === 0, errors.join(" | "));
    await ctx.close();
  }

  // Merge, unmerge (and a row insert that moves the merge), freeze panes.
  if (run("f2-merge-freeze")) {
    const { ctx, page, errors } = await newPage();
    await open(page, fixture(F012), "&mode=edit");
    const orig = await pageHash(page);
    await select(page, 20, 8, 22, 10);
    let s = await step(page, () => rb(page).click("#xmerge"));
    check("f2 merge H20:J22", /<mergeCell ref="H20:J22"\/>/.test(await text(s.after, SHEET)));
    const at = await t.cellCenter(page, "I21");
    await page.mouse.dblclick(at.x, at.y);
    await page.waitForSelector(".xlsx-cell-input");
    await page.keyboard.type("in merge");
    await page.keyboard.press("Enter");
    await waitSave(page, 2);
    [s] = await saves(page, 1);
    check("f2 typing in a covered cell writes the anchor H20", s.cell.ref === "H20", s.cell.ref);
    await select(page, 15, 1);
    s = await step(page, () => rb(page).click("#insrow"));
    check("f2 a row inserted above moves the merge to H21:J23", /<mergeCell ref="H21:J23"\/>/.test(await text(s.after, SHEET)));
    let r = await refused(page, async () => { await select(page, 7, 2, 7, 3); await rb(page).click("#xmerge"); }, /keeps only the top-left value/);
    check("f2 merge over two values refused", r.ok, r.st);
    await select(page, 22, 9);
    s = await step(page, () => rb(page).click("#xunmerge"));
    check("f2 unmerge", !/mergeCell/.test(await text(s.after, SHEET)));
    await select(page, 3, 3);
    s = await step(page, () => rb(page).selectOption("#xfreeze", "panes"));
    check("f2 freeze panes at C3: 2 rows, 2 columns", /<pane xSplit="2" ySplit="2" topLeftCell="C3" activePane="bottomRight" state="frozen"\/>/.test(await text(s.after, SHEET)));
    await shot(page, "03-frozen.png");
    s = await step(page, () => rb(page).selectOption("#xfreeze", "row"));
    check("f2 freeze top row", /<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"\/>/.test(await text(s.after, SHEET)));
    s = await step(page, () => rb(page).selectOption("#xfreeze", "col"));
    check("f2 freeze first column", /<pane xSplit="1" topLeftCell="B1" activePane="topRight" state="frozen"\/>/.test(await text(s.after, SHEET)));
    s = await step(page, () => rb(page).selectOption("#xfreeze", "none"));
    check("f2 unfreeze", !/<pane/.test(await text(s.after, SHEET)));
    const all = await saves(page, 0);
    await undoAll(page);
    check("f2-merge-freeze: undo returns the original bytes", (await pageHash(page)) === orig);
    for (const [i, x] of all.entries()) await harness(`f2 merge-freeze #${i + 1} ${x.input}`, x);
    check("f2-merge-freeze: no page errors", errors.length === 0, errors.join(" | "));
    await ctx.close();
  }

  // Sort and filter on xlsx-012's table B6:D11 (header row 6).
  if (run("f2-sort-filter")) {
    const { ctx, page, errors } = await newPage();
    page.on("dialog", onDialog);
    await open(page, fixture(F012), "&mode=edit");
    const orig = await pageHash(page);
    let r = await refused(page, async () => { await select(page, 6, 2, 11, 7, { row: 6, col: 3 }); await rb(page).click("#xsortasc"); }, /G11 has a relative reference to another row/);
    check("f2 sort over G11 (=C7*D7) refused", r.ok, r.st);
    await select(page, 6, 2, 11, 4, { row: 7, col: 3 });
    let s = await step(page, () => rb(page).click("#xsortasc"));
    const val = (ref) => page.evaluate((x) => { window.xlsxDemo.viewer.setSelection(x); return window.xlsxDemo.viewer.getSelectionContext()?.cells?.[0]?.displayText; }, ref);
    check("f2 sort B6:D11 by C, A to Z: A4 first, header stays", (await val("B7")) === "A4" && (await val("B11")) === "A0" && (await val("B6")) === "ISO 216", `${await val("B7")} ${await val("B11")}`);
    check("f2 sort recalculated G11 (=C7*D7)", s.recalculated.includes("xlsx-012!G11") && (await val("G11")) !== "0.999949", `${s.recalculated} ${await val("G11")}`);
    await select(page, 7, 3);
    s = await step(page, () => rb(page).click("#xsortdesc"));
    check("f2 sort the region of C7, Z to A: A0 first again", (await val("B7")) === "A0", await val("B7"));
    await select(page, 6, 2, 11, 4);
    s = await step(page, () => rb(page).click("#xfilter"));
    check("f2 filter on B6:D11", /<autoFilter ref="B6:D11"\/>/.test(await text(s.after, SHEET)));
    await select(page, 7, 2);
    answers.push("A0, A2");
    s = await step(page, () => rb(page).click("#xfilterby"));
    const hidden = [...(await text(s.after, SHEET)).matchAll(/<row r="(\d+)"[^>]*hidden="1"/g)].map((m) => m[1]).join(",");
    check("f2 filter B by A0, A2 hides rows 8, 10, 11", hidden === "8,10,11", hidden);
    await shot(page, "04-filtered.png");
    s = await step(page, () => rb(page).click("#xfilterclear"));
    check("f2 clear filter shows every row", !/hidden="1"/.test(await text(s.after, SHEET)));
    s = await step(page, () => rb(page).click("#xfilter"));
    check("f2 filter off", !/autoFilter/.test(await text(s.after, SHEET)));
    const all = await saves(page, 0);
    await undoAll(page);
    check("f2-sort-filter: undo returns the original bytes", (await pageHash(page)) === orig);
    for (const [i, x] of all.entries()) await harness(`f2 sort-filter #${i + 1} ${x.input}`, x);
    check("f2-sort-filter: no page errors", errors.length === 0, errors.join(" | "));
    await ctx.close();
  }

  // Dropdown lists and notes (xlsx-012 has neither; POI comments.xlsx has notes).
  if (run("f2-dv-notes")) {
    const { ctx, page, errors } = await newPage();
    page.on("dialog", onDialog);
    await open(page, fixture(F012), "&mode=edit");
    const orig = await pageHash(page);
    await select(page, 7, 8, 10, 8);
    answers.push("Yes, No, Maybe");
    let s = await step(page, () => rb(page).click("#xdropdown"));
    check("f2 dropdown list on H7:H10", /<dataValidation type="list"[^>]*sqref="H7:H10"><formula1>"Yes,No,Maybe"<\/formula1>/.test(await text(s.after, SHEET)));
    await select(page, 9, 8);
    answers.push("Red,Green");
    s = await step(page, () => rb(page).click("#xdropdown"));
    check("f2 edit the dropdown from H9", /sqref="H7:H10"><formula1>"Red,Green"<\/formula1>/.test(await text(s.after, SHEET)));
    answers.push("");
    s = await step(page, () => rb(page).click("#xdropdown"));
    check("f2 empty text removes the dropdown", !/dataValidation/.test(await text(s.after, SHEET)));
    await select(page, 5, 8);
    answers.push("First note");
    s = await step(page, () => rb(page).click("#xnote"));
    check("f2 first note: comments and VML parts added", JSON.stringify(s.addedParts) === '["xl/worksheets/_rels/sheet1.xml.rels","xl/comments1.xml","xl/drawings/vmlDrawing1.vml"]' && /<legacyDrawing r:id="rId1"\/>/.test(await text(s.after, SHEET)), JSON.stringify(s.addedParts));
    const shown = await page.evaluate(() => window.xlsxDemo.viewer.getComments().map((c) => `${c.cellRef}`));
    check("f2 the viewer shows the note on H5", JSON.stringify(shown).includes("H5"), JSON.stringify(shown));
    await shot(page, "05-note.png");
    answers.push("Changed");
    s = await step(page, () => rb(page).click("#xnote"));
    check("f2 edit the note", /<comment ref="H5" authorId="0"><text><t>Changed<\/t><\/text><\/comment>/.test(await text(s.after, "xl/comments1.xml")));
    await select(page, 9, 3);
    answers.push("Second");
    s = await step(page, () => rb(page).click("#xnote"));
    check("f2 second note appended", /<comment ref="C9" authorId="0">/.test(await text(s.after, "xl/comments1.xml")) && /<x:Row>8<\/x:Row><x:Column>2<\/x:Column>/.test(await text(s.after, "xl/drawings/vmlDrawing1.vml")));
    answers.push("");
    s = await step(page, () => rb(page).click("#xnote"));
    check("f2 empty text deletes the note", !/C9/.test(await text(s.after, "xl/comments1.xml")));
    const all = await saves(page, 0);
    await undoAll(page);
    check("f2-dv-notes: undo returns the original bytes", (await pageHash(page)) === orig);
    for (const [i, x] of all.entries()) await harness(`f2 dv-notes #${i + 1} ${x.input}`, x);
    check("f2-dv-notes: no page errors", errors.length === 0, errors.join(" | "));
    await ctx.close();
  }

  if (run("f2-poi-notes") && fs.existsSync(`${POI}/comments.xlsx`)) {
    const { ctx, page, errors } = await newPage();
    page.on("dialog", onDialog);
    await open(page, fixture(`${POI}/comments.xlsx`, "poi-comments.xlsx"), "&mode=edit");
    const orig = await pageHash(page);
    await select(page, 6, 3);
    answers.push("Added by f2");
    let s = await step(page, () => rb(page).click("#xnote"));
    check("f2 POI comments.xlsx: note appended to the existing parts", /<comment ref="C6" authorId="1">/.test(await text(s.after, "xl/comments1.xml")) && !(s.addedParts ?? []).length);
    await select(page, 3, 1);
    answers.push("A3 edited");
    s = await step(page, () => rb(page).click("#xnote"));
    check("f2 POI: edit the A3 note", /<comment ref="A3" authorId="0"><text><t>A3 edited<\/t><\/text>/.test(await text(s.after, "xl/comments1.xml")));
    await select(page, 1, 1);
    answers.push("");
    s = await step(page, () => rb(page).click("#xnote"));
    check("f2 POI: delete the A1 note and its shape", !/ref="A1"/.test(await text(s.after, "xl/comments1.xml")) && !/_x0000_s1025/.test(await text(s.after, "xl/drawings/vmlDrawing1.vml")));
    const all = await saves(page, 0);
    await undoAll(page);
    check("f2-poi-notes: undo returns the original bytes", (await pageHash(page)) === orig);
    for (const [i, x] of all.entries()) await harness(`f2 poi-notes #${i + 1} ${x.input}`, x);
    check("f2-poi-notes: no page errors", errors.length === 0, errors.join(" | "));
    await ctx.close();
  }
}
