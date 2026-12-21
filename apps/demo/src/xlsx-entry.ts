// The XLSX editor entry (from packages/xlsx-editor/demo/editor-entry.ts, b4).
// Loaded by a dynamic import from main.ts, never in view-only mode. The engine
// worker and the IronCalc WASM are separate files the build writes next to it.
import type { XlsxViewer } from "@silurus/ooxml/xlsx";
import { InputRecorder, XLSX_READS } from "@ooxml-editor/input-recorder";
import { WorkerEngine, XlsxEditSession, REASON_TEXT, XlsxEditorUi, readWorkbook, toA1, type SaveRecord } from "@ooxml-editor/xlsx-editor";
import { openPackage } from "@ooxml-editor/opc-patch";
import { mountFillHandle } from "./fill-handle.js";

const wasmUrl = new URL("./ironcalc.wasm", location.href).href;

const $ = <T extends HTMLElement>(id: string) => document.getElementById(id) as T;

export async function startXlsxEditor(o: { viewer: XlsxViewer; bytes: Uint8Array; fileName: string }) {
  const status = (text: string, kind: "info" | "warn" | "error" = "info") => {
    const el = $("status");
    el.textContent = text;
    el.className = kind;
  };
  const params = new URLSearchParams(location.search);
  status("Loading the formula engine…");
  const engine = new WorkerEngine({
    createWorker: () => new Worker(new URL("./xlsx-engine-worker.js", location.href), { type: "module" }),
    wasmUrl,
    openTimeoutMs: Number(params.get("openTimeout") ?? 5000),
    callTimeoutMs: Number(params.get("callTimeout") ?? 3000),
  });
  // Review 16, finding 1: each step's result carries the command that made it (input-recorder), for the oracle.
  const session = new InputRecorder().wrapSession(await XlsxEditSession.open(o.bytes, engine), XLSX_READS);
  const saves: SaveRecord[] = [];
  const side = $("side");
  const list = $("stale");
  const renderStale = () => {
    list.replaceChildren();
    for (const [key, reasons] of session.untrusted) {
      const li = document.createElement("li");
      li.dataset.cell = key;
      li.textContent = key;
      const why = document.createElement("span");
      why.textContent = reasons.map((r) => REASON_TEXT[r]).join("; ");
      li.append(why);
      li.addEventListener("click", async () => {
        const sep = key.lastIndexOf("!");
        const idx = o.viewer.sheetNames.indexOf(key.slice(0, sep));
        if (idx >= 0 && idx !== o.viewer.sheetIndex) await o.viewer.goToSheet(idx);
        await o.viewer.scrollToCell(key.slice(sep + 1), { align: "center" });
        o.viewer.setSelection(key.slice(sep + 1));
      });
      list.append(li);
    }
    side.classList.toggle("on", session.untrusted.size > 0);
  };
  const undoBtn = $("undo") as HTMLButtonElement;
  const redoBtn = $("redo") as HTMLButtonElement;
  const dl = $("download") as HTMLButtonElement;
  const ui = new XlsxEditorUi({
    root: $("root"),
    viewerHost: $("viewer"),
    viewer: o.viewer,
    session,
    onStatus: status,
    onSave: (r) => {
      saves.push(r);
      dl.disabled = false;
    },
    onHistoryChange: (u, r) => {
      undoBtn.disabled = !u;
      redoBtn.disabled = !r;
      renderStale();
    },
  });
  undoBtn.onclick = () => void ui.undo();
  redoBtn.onclick = () => void ui.redo();
  dl.onclick = () => {
    const a = document.createElement("a");
    // A macro-enabled workbook keeps its .xlsm name: Excel refuses an .xlsx that holds a macro workbook part.
    const xlsm = /\.xlsm$/i.test(o.fileName);
    a.href = URL.createObjectURL(new Blob([session.bytes.slice()], { type: xlsm ? "application/vnd.ms-excel.sheet.macroEnabled.12" : "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }));
    a.download = o.fileName.replace(/\.xls[xm]$/i, "") + (xlsm ? ".edited.xlsm" : ".edited.xlsx");
    if (window.dispatchEvent(new CustomEvent("ooxml:save", { cancelable: true, detail: { name: a.download, bytes: session.bytes.slice() } }))) a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 10_000);
  };
  const tool = <T extends HTMLElement>(id: string) => {
    const el = $<T>(id);
    (el as unknown as HTMLButtonElement).disabled = false;
    return el;
  };
  tool("bold").onclick = () => void ui.toggle("bold");
  tool("italic").onclick = () => void ui.toggle("italic");
  const fmt = tool<HTMLSelectElement>("numfmt");
  fmt.onchange = () => {
    const v = fmt.value as "general" | "number2" | "percent" | "date" | "";
    fmt.value = "";
    if (v) void ui.format(v);
  };
  tool("insrow").onclick = () => void ui.rowsCols("row", false);
  tool("delrow").onclick = () => void ui.rowsCols("row", true);
  tool("inscol").onclick = () => void ui.rowsCols("col", false);
  tool("delcol").onclick = () => void ui.rowsCols("col", true);
  tool("filldown").onclick = () => void ui.fill("down");
  tool("fillright").onclick = () => void ui.fill("right");
  const sheetName = () => o.viewer.sheetNames[o.viewer.sheetIndex] ?? "";
  tool("addsheet").onclick = () => void ui.sheet({ kind: "add" });
  tool("renamesheet").onclick = () => {
    const to = prompt("New name for the sheet", sheetName());
    if (to !== null && to !== sheetName()) void ui.sheet({ kind: "rename", sheet: sheetName(), to });
  };
  tool("delsheet").onclick = () => {
    if (confirm(`Delete the sheet "${sheetName()}"? Formulas that use it will show #REF!.`)) void ui.sheet({ kind: "delete", sheet: sheetName() });
  };
  tool("sheetleft").onclick = () => void ui.sheet({ kind: "move", sheet: sheetName(), to: o.viewer.sheetIndex - 1 });
  tool("sheetright").onclick = () => void ui.sheet({ kind: "move", sheet: sheetName(), to: o.viewer.sheetIndex + 1 });
  const find = tool<HTMLInputElement>("find");
  const repl = tool<HTMLInputElement>("replace");
  const inF = tool<HTMLInputElement>("inFormulas");
  const mc = tool<HTMLInputElement>("matchCase");
  const opts = () => ({ inFormulas: inF.checked, matchCase: mc.checked });
  tool("findnext").onclick = () => void ui.findNext(find.value, opts());
  tool("replaceall").onclick = () => void ui.replaceAll(find.value, repl.value, opts());
  find.addEventListener("keydown", (e) => {
    if (e.key === "Enter") void ui.findNext(find.value, opts());
  });
  // f2: formatting, layout, sort, filter, dropdown lists.
  const pick = (id: string, f: (v: string) => void) => {
    const el = tool<HTMLSelectElement>(id);
    el.onchange = () => {
      const v = el.value;
      if (el.options[0]?.value === "") el.value = "";
      if (v) f(v);
    };
  };
  pick("xfont", (v) => void ui.setFormat({ font: { name: v } }, "font"));
  pick("xsize", (v) => void ui.setFormat({ font: { size: Number(v) } }, "size"));
  tool("xunderline").onclick = () => void ui.toggleUnderline();
  const color = tool<HTMLInputElement>("xcolor");
  color.onchange = () => void ui.setFormat({ font: { color: color.value } }, "color");
  const fill = tool<HTMLInputElement>("xfill");
  fill.onchange = () => void ui.setFormat({ fill: fill.value }, "fill");
  tool("xnofill").onclick = () => void ui.setFormat({ fill: null }, "nofill");
  const bstyle = tool<HTMLSelectElement>("xbstyle");
  const bcolor = tool<HTMLInputElement>("xbcolor");
  pick("xborder", (v) => void ui.setFormat({ border: { preset: v as "all" | "outer" | "none", style: bstyle.value as "thin", color: bcolor.value } }, `border-${v}`));
  for (const b of document.querySelectorAll<HTMLButtonElement>("button[data-h]")) {
    b.disabled = false;
    b.onclick = () => void ui.setFormat({ align: { horizontal: b.dataset.h as "left" } }, "halign");
  }
  for (const b of document.querySelectorAll<HTMLButtonElement>("button[data-v]")) {
    b.disabled = false;
    b.onclick = () => void ui.setFormat({ align: { vertical: b.dataset.v as "top" } }, "valign");
  }
  const current = async () => {
    const a = o.viewer.selectionState?.activeCell;
    return a ? session.cellFormat(sheetName(), toA1(a)) : null;
  };
  tool("xwrap").onclick = async () => void ui.setFormat({ align: { wrap: !(await current())?.align.wrap } }, "wrap");
  tool("xindent").onclick = async () => void ui.setFormat({ align: { indent: ((await current())?.align.indent ?? 0) + 1 } }, "indent");
  tool("xoutdent").onclick = async () => void ui.setFormat({ align: { indent: Math.max(0, ((await current())?.align.indent ?? 0) - 1) } }, "outdent");
  tool("xpainter").onclick = () => void ui.painter();
  tool("xcolwidth").onclick = () => {
    const w = prompt("Column width (characters)", "12");
    if (w !== null) void ui.columnWidth(Number(w));
  };
  tool("xcolfit").onclick = () => void ui.columnWidth("auto");
  tool("xrowheight").onclick = () => {
    const h = prompt("Row height (points)", "15");
    if (h !== null) void ui.rowHeight(Number(h));
  };
  tool("xrowfit").onclick = () => void ui.rowHeight("auto");
  pick("xhide", (v) => void ui.hide(v.endsWith("row") ? "row" : "col", v.startsWith("hide")));
  tool("xmerge").onclick = () => void ui.merge(true);
  tool("xunmerge").onclick = () => void ui.merge(false);
  pick("xfreeze", (v) => void ui.freeze(v as "panes"));
  const header = tool<HTMLInputElement>("xheader");
  tool("xsortasc").onclick = () => void ui.sort(false, header.checked);
  tool("xsortdesc").onclick = () => void ui.sort(true, header.checked);
  tool("xfilter").onclick = async () => {
    const wb = await session.filterRangeOf(sheetName());
    void ui.filterToggle(!wb);
  };
  tool("xfilterby").onclick = async () => {
    const a = o.viewer.selectionState?.activeCell;
    if (!a) return;
    const values = await session.filterValues(sheetName(), a.col);
    const cur = values.length ? values.join(", ") : "";
    const typed = prompt(`Show rows whose ${toA1({ row: 1, col: a.col }).replace(/\d+$/, "")} value is one of (comma-separated; empty clears this column):`, cur);
    if (typed === null) return;
    void ui.filterBy(typed.trim() === "" ? null : typed.split(",").map((x) => x.trim()));
  };
  tool("xfilterclear").onclick = () => void ui.clearFilters();
  tool("xdropdown").onclick = async () => {
    const a = o.viewer.selectionState?.activeCell;
    if (!a) return;
    const cur = await session.validationAt(sheetName(), toA1(a));
    const typed = prompt(cur ? "Dropdown items (comma-separated, or =range). Empty removes the dropdown." : "Dropdown items (comma-separated, or a range like =$A$1:$A$5)", cur?.list ?? "");
    if (typed !== null) void ui.dropdown(typed);
  };
  tool("xnote").onclick = async () => {
    const a = o.viewer.selectionState?.activeCell;
    if (!a) return;
    const cur = (await session.notes(sheetName())).get(toA1(a));
    const typed = prompt(cur !== undefined ? "Note text (empty deletes the note)" : "Note text", cur ?? "");
    if (typed !== null && (cur !== undefined || typed !== "")) void ui.noteAt(typed);
  };
  // ---- Formulas > Function Library: they start a formula in the active cell, as typing it would ----
  const startFormula = (text: string) => {
    const a = o.viewer.selectionState?.activeCell;
    if (a) void ui.open(toA1(a), text, "edit");
  };
  tool("xinsfn").onclick = () => startFormula("=");
  for (const sel of document.querySelectorAll<HTMLSelectElement>("select.xfn")) {
    sel.disabled = false;
    sel.onchange = () => {
      const fn = sel.value;
      sel.value = "";
      if (fn) startFormula(`=${fn}(`);
    };
  }
  // AutoSum (Alt+=): Excel's guess, the numbers right above the active cell, else right to its left.
  const isNum = (t: string) => /^=|^[-+]?(\d+\.?\d*|\.\d+)(e[-+]?\d+)?%?$/i.test(t.trim());
  const run = async (row: number, col: number, dr: number, dc: number) => {
    const sheet = sheetName();
    let r = row + dr, c = col + dc, n = 0;
    // shortcut: looks at most 500 cells back; a longer run of numbers is summed from its last 500.
    while (r >= 1 && c >= 1 && n < 500 && isNum(await session.contentFor(sheet, toA1({ row: r, col: c })))) (r += dr), (c += dc), n++;
    // The furthest number first: above or to the left, so the range reads top-left to bottom-right.
    return n ? `${toA1({ row: r - dr, col: c - dc })}:${toA1({ row: row + dr, col: col + dc })}` : null;
  };
  tool("xautosum").onclick = async () => {
    const a = o.viewer.selectionState?.activeCell;
    if (!a) return;
    const range = (await run(a.row, a.col, -1, 0)) ?? (await run(a.row, a.col, 0, -1));
    void ui.open(toA1(a), range ? `=SUM(${range})` : "=SUM()", "edit");
  };
  // Excel's fill handle at the corner of the selection.
  mountFillHandle({ viewer: o.viewer, root: $("root"), fill: (d) => ui.fill(d) });
  // Home > Font shows the active cell's font and size, as Excel does.
  const fontBox = $<HTMLSelectElement>("xfont");
  const sizeBox = $<HTMLSelectElement>("xsize");
  const show = (el: HTMLSelectElement, v: string) => {
    if (document.activeElement === el) return;
    if (v && ![...el.options].some((x) => x.value === v || (!x.value && x.textContent === v))) el.append(Object.assign(document.createElement("option"), { textContent: v }));
    el.value = v;
  };
  let fontKey = "";
  let fontSeq = 0;
  const syncFont = async (force = false) => {
    const a = o.viewer.selectionState?.activeCell;
    const key = a ? `${o.viewer.sheetIndex}|${toA1(a)}` : "";
    if (!a || (!force && key === fontKey)) return;
    fontKey = key;
    const n = ++fontSeq;
    const f = await session.cellFormat(sheetName(), toA1(a)).catch(() => null);
    if (n !== fontSeq || !f) return;
    show(fontBox, f.font.name ?? "");
    show(sizeBox, f.font.size ? String(f.font.size) : "");
  };
  const watch = () => (void syncFont(), requestAnimationFrame(watch));
  requestAnimationFrame(watch);
  new MutationObserver(() => void syncFont(true)).observe($("status"), { childList: true, characterData: true, subtree: true });
  // Home's menus (Insert, Delete, Format, Fill, Find & Select) open once editing starts.
  for (const b of document.querySelectorAll<HTMLButtonElement>("button[data-xmenu]")) b.disabled = false;
  // Home > Editing > AutoSum is the Formulas tab's AutoSum.
  for (const b of document.querySelectorAll<HTMLButtonElement>("button[data-same=xautosum]")) {
    b.disabled = false;
    b.onclick = () => $("xautosum").click();
  }
  // Home > Number > Percent Style; Home > Font > Increase / Decrease Font Size (Excel's size steps).
  tool("xpercent").onclick = () => void ui.format("percent");
  const STEPS = [8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];
  const step = async (dir: 1 | -1) => {
    const a = o.viewer.selectionState?.activeCell;
    const cur = a ? ((await session.cellFormat(sheetName(), toA1(a)))?.font.size ?? 11) : 11;
    const next = dir > 0 ? (STEPS.find((x) => x > cur) ?? Math.min(409, cur + 10)) : ([...STEPS].reverse().find((x) => x < cur) ?? Math.max(1, cur - 1));
    void ui.setFormat({ font: { size: next } }, "size");
  };
  tool("xgrow").onclick = () => void step(1);
  tool("xshrink").onclick = () => void step(-1);
  // Page Layout > Sheet Options shows the sheet's own Gridlines and Headings settings (changing them is not offered).
  const sheetView = async () => {
    const wb = await readWorkbook(await openPackage(session.bytes));
    const part = wb.sheets.find((x) => x.name === sheetName())?.part;
    const xml = part ? await (await openPackage(session.bytes)).readText(part) : "";
    const view = /<(?:\w+:)?sheetView\b[^>]*>/.exec(xml)?.[0] ?? "";
    ($("xgridview") as HTMLInputElement).checked = !/showGridLines="(0|false)"/.test(view);
    ($("xheadview") as HTMLInputElement).checked = !/showRowColHeaders="(0|false)"/.test(view);
  };
  let viewFor = -1;
  const watchView = () => {
    if (o.viewer.sheetIndex !== viewFor) (viewFor = o.viewer.sheetIndex), void sheetView().catch(() => undefined);
    requestAnimationFrame(watchView);
  };
  requestAnimationFrame(watchView);
  // Formulas > Not Recalculated: show or hide the list (it opens by itself when a cell joins it).
  tool("xstale").onclick = () => side.classList.toggle("on");
  renderStale();
  if (session.engineReady) status(`Editing. Formula engine ready in ${session.engineOpenMs.toFixed(0)} ms. Double-click a cell or start typing.`);
  else status(`Editing without recalculation: ${session.engineProblem}. Every formula keeps the value saved in the file and Excel recalculates on open.`, "warn");
  // The formula bar (main.ts) reads and saves through the session, as typing into the cell does.
  const formulaSource = {
    read: (sheet: string, ref: string) => session.contentFor(sheet, ref),
    commit: (sheet: string, ref: string, text: string) => ui.commit(sheet, ref, text, 1, 0),
  };
  return { session, ui, saves, formulaSource };
}
