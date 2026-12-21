/**
 * Demo page for PPTX, XLSX and DOCX. This module is the VIEWER only: it
 * imports @silurus/ooxml and nothing that edits. Editing loads ./edit-entry
 * (PPTX), ./xlsx-entry (XLSX) or ./docx-edit-entry (DOCX) through dynamic
 * imports, which the build puts in their own files. `?mode=view` requests none.
 *
 * PPTX and DOCX: the editor loads when a file opens. XLSX: it loads when Edit is
 * pressed, or at once with `?mode=edit` (the XLSX editor also starts the
 * IronCalc worker, which is heavier).
 */
import type { PptxPresentation } from "@silurus/ooxml/pptx";
import type { XlsxViewer } from "@silurus/ooxml/xlsx";
import type { DocxDocument } from "@silurus/ooxml/docx";
import type { DocxEditor, DocxHost, EditorState as DocxState } from "@ooxml-editor/docx-editor";
import type { EditorState, PptxEditor, ViewerHost } from "@ooxml-editor/pptx-editor";
import { bytesProblem, openProblem } from "@ooxml-editor/xlsx-editor/open-problem";
import { initShell, paintIcons, selectTab, setFormat } from "./ribbon.js";
import { mountFormulaBar, type FormulaSource } from "./fbar.js";
import { attachDom, DOCX_READS, InputRecorder, PPTX_READS, type DocxLayoutPara } from "@ooxml-editor/input-recorder";

const WIDTH = 960;
const params = new URLSearchParams(location.href === "about:srcdoc" ? window.frameElement?.getAttribute("data-office") ?? "" : location.search);
const viewOnly = params.get("mode") === "view";
/** DOCX `?changes=show`: draw tracked changes (insertions and struck-through deletions) instead of the final text. */
let showChanges = params.get("changes") === "show";
const $ = <T extends HTMLElement>(id: string) => document.getElementById(id) as T;
const canvas = $<HTMLCanvasElement>("canvas");
const stage = $<HTMLDivElement>("stage");

let pres: PptxPresentation | null = null;
let shown: PptxPresentation | null = null;
let slide = 0;
let fileName = "deck.pptx";
let editor: PptxEditor | null = null;
const slideListeners: (() => void)[] = [];

// Review 16, finding 1: the user's input, recorded here in the shell before an editor runs it (input-recorder).
// The editors never see the recorder; their declaration gets its log added by the proxies below.
const recorder = new InputRecorder();
// r18: the log goes with every save that had input, also one that declares no change: an editor that lost every
// edit (an undo that took back too much) would otherwise save the original with nothing to check it against.
const withLog = (declared: string[]): string[] => {
  const e = recorder.edit();
  return e ? [...declared, e] : declared;
};
/** The shape under a click on the slide canvas, by the viewer's own layout: the topmost slide shape there. */
async function shapeAt(e: PointerEvent): Promise<string | null | undefined> {
  if (!pres || !(e.target instanceof Node) || !stage.contains(e.target)) return undefined;
  const r = canvas.getBoundingClientRect(), k = pres.slideWidth / r.width;
  const x = (e.clientX - r.left) * k, y = (e.clientY - r.top) * k;
  // r18 (review 17, finding 5): tables too (a graphic frame has no shapeId among the elements; its cells' runs do).
  const els = (await pres.collectSlideElements(slide)).filter((s) => s.origin === "slide" && (s.shapeId || s.elementType === "table"));
  const at = els.filter((s) => x >= s.bounds.x && x <= s.bounds.x + s.bounds.width && y >= s.bounds.y && y <= s.bounds.y + s.bounds.height);
  const top = at[at.length - 1];
  if (!top) return null;
  if (top.elementType !== "table") return top.shapeId ?? null;
  // The cell under the point, by the cells' drawn boxes (CSS px at a 960 px wide slide): "<frame id>@<row>,<column>".
  const W = 960, f = W / pres.slideWidth, px = x * f, py = y * f;
  const runs = (await pres.collectSlideRuns(slide, W)).filter((u) => u.tableCell && u.elementIndex === top.elementIndex);
  const id = runs[0]?.shapeId;
  if (!id) return null;
  const c = runs.find((u) => px >= u.shapeX && px <= u.shapeX + u.shapeW && py >= u.shapeY && py <= u.shapeY + u.shapeH);
  return c?.tableCell ? `${id}@${c.tableCell.row},${c.tableCell.column}` : `${id}@?`;
}
/** r18: the DOCX page point under a pointer event, in the page's layout px (the width the shell drew it at). */
function docxPageAt(e: PointerEvent): { page: number; x: number; y: number } | null {
  for (let i = 0; i < pageEls.length; i++) {
    const r = pageEls[i]!.getBoundingClientRect();
    if (e.clientX < r.left || e.clientX > r.right || e.clientY < r.top || e.clientY > r.bottom) continue;
    const k = (widths[i] ?? r.width) / r.width;
    return { page: i, x: (e.clientX - r.left) * k, y: (e.clientY - r.top) * k };
  }
  return null;
}
/** r18: the DOCX layout the shell's viewer drew: each paragraph's text and pieces, in document order. */
async function docxLayout(): Promise<DocxLayoutPara[] | null> {
  const d = docx;
  if (!d) return null;
  const out = new Map<string, DocxLayoutPara>();
  for (let i = 0; i < d.pageCount; i++) {
    const runs = (await d.collectPageRuns(i, { width: widths[i] ?? 794 })) as unknown as {
      source?: { story: string; storyInstance: string; path: readonly number[] };
      text: string;
      x: number;
      y: number;
      w: number;
      h: number;
      inlineContent?: string;
      clusterBoxes?: readonly { start: number; end: number; x: number; width: number }[];
    }[];
    for (const r of runs) {
      if (!r.source) continue;
      const key = `${r.source.story}|${r.source.storyInstance}|${r.source.path.join(".")}`;
      let p = out.get(key);
      if (!p) out.set(key, (p = { story: r.source.story, path: r.source.path, txt: "", pieces: [] }));
      const t = r.inlineContent === "tab" ? "\t" : r.inlineContent === "object" ? "" : r.text;
      p.pieces.push({ page: i, x: r.x, y: r.y, w: r.w, h: r.h, off: p.txt.length, len: t.length, clusters: r.inlineContent ? null : (r.clusterBoxes ?? null) });
      p.txt += t;
    }
  }
  const cmp = (a: readonly number[], b: readonly number[]) => {
    for (let k = 0; k < Math.min(a.length, b.length); k++) if (a[k] !== b[k]) return a[k]! - b[k]!;
    return a.length - b.length;
  };
  return [...out.values()].sort((a, b) => (a.story === b.story ? cmp(a.path, b.path) : 0));
}
let docxBusy = false;
if (!viewOnly)
  attachDom(recorder, {
    box: () => document.querySelector<HTMLElement>(".ooxml-edit-box"),
    docx: () => document.querySelector<HTMLElement>("textarea.docx-ime"),
    docxPages: () => document.getElementById("pages"),
    docxPageAt,
    docxLayout,
    docxBusy: () => docxBusy,
    slide: () => slide,
    shapeAt,
    notice: () => document.getElementById("notice"),
  });

// A host-bound document must not be replaced via Open and then saved
// to the original storage ID. The host remounts to switch documents.
if (params.get("embedded") === "1") {
  const picker = $<HTMLInputElement>("pick");
  picker.disabled = true;
  picker.closest("label")?.style.setProperty("display", "none");
}
$("mode").textContent = viewOnly ? "Viewing" : "Editing";
if (viewOnly) {
  document.body.classList.add("view");
  for (const el of document.querySelectorAll(".edit-only")) el.classList.add("hide");
}
// Review 14, finding 12: Escape on a box panel gives the focus back to the open document: Word's text, Excel's grid.
initShell({
  viewOnly,
  focusDocument: () => {
    if (docxEditor) return docxEditor.focus(), true;
    const grid = xlsxViewer ? $("viewer").querySelector<HTMLElement>("[tabindex]") : null;
    return grid ? (grid.focus({ preventScroll: true }), true) : false;
  },
});

/** PPTX controls that need the editor: on once it is attached, off when a deck could not open. */
function pptxTools(on: boolean): void {
  for (const el of document.querySelectorAll<HTMLInputElement>("button.ptool, select.ptool, .ptool > select, .ptool > input, #bold, #italic, #underline, #textbox, #textbox2")) el.disabled = !on;
}

async function draw(p: PptxPresentation): Promise<void> {
  // A deleted last slide leaves the index past the end: show the slide that is now last.
  if (p === pres) slide = Math.max(0, Math.min(slide, p.slideCount - 1));
  await p.renderSlide(canvas, slide, { width: WIDTH, dpr: devicePixelRatio });
  if (p === pres) void drawRail(p);
  canvas.style.width = `${WIDTH}px`;
  $("pageno").textContent = `Slide ${slide + 1} of ${p.slideCount}`;
  for (const id of ["prev", "viewprev"]) ($(id) as HTMLButtonElement).disabled = slide === 0;
  for (const id of ["next", "viewnext"]) ($(id) as HTMLButtonElement).disabled = slide >= p.slideCount - 1;
}

const host: ViewerHost = {
  stage,
  canvas,
  get slide() {
    return slide;
  },
  cssWidth: WIDTH,
  get pres() {
    return pres!;
  },
  async show(bytes, opts) {
    const { PptxPresentation } = await import("@silurus/ooxml/pptx");
    const p = await PptxPresentation.load(bytes);
    if (shown && shown !== pres) shown.destroy();
    if (!opts?.temporary) {
      if (pres && pres !== p) pres.destroy();
      pres = p;
    }
    shown = p;
    await draw(p);
  },
  async goTo(i) {
    if (!pres) return;
    slide = Math.max(0, Math.min(i, pres.slideCount - 1));
    for (const cb of slideListeners) cb();
    if (shown && shown !== pres) shown.destroy();
    shown = pres;
    await draw(pres);
  },
  get notes() {
    return $("notes");
  },
  focusedSlide() {
    const el = document.activeElement as HTMLElement | null;
    return el?.classList.contains("thumb") ? Number(el.dataset.i) : null;
  },
  onSlideChange(cb) {
    slideListeners.push(cb);
    return () => {
      const i = slideListeners.indexOf(cb);
      if (i >= 0) slideListeners.splice(i, 1);
    };
  },
};

async function openFile(file: File): Promise<void> {
  return openBytes(new Uint8Array(await file.arrayBuffer()), file.name);
}

/** Excel workbooks, with or without macros (the editor keeps a macro part as it is). */
const XLSX = /\.xls[xm]$/i;

/** Open by extension; a file that cannot open says why instead of staying on "opening…" (review 8, finding 14). */
async function openBytes(bytes: Uint8Array, name: string): Promise<void> {
  try {
    if (XLSX.test(name)) return await openXlsx(bytes, name);
    if (/\.doc[xm]$/i.test(name)) return await openDocx(bytes, name);
    await openPptx(bytes, name);
  } catch (e) {
    const why = XLSX.test(name) ? openProblem(bytes, e) : null;
    status(`${name} could not be opened: ${why ?? (e as Error)?.message ?? String(e)}`, "error");
    console.error(e);
  }
}

async function openPptx(bytes: Uint8Array, name: string): Promise<void> {
  if (xlsxEditor) return reloadWith(name); // the XLSX editor has no detach; start clean
  closeDocx();
  setFormat("pptx");
  $("file").textContent = name;
  fileName = name;
  editor?.destroy();
  editor = null;
  slide = 0;
  try {
    await host.show(bytes.slice().buffer);
  } catch (e) {
    throw new Error(pptxOpenError(e));
  }
  if (!viewOnly) {
    const { PptxEditor } = await import("./edit-entry.js");
    const raw = await PptxEditor.create(host, bytes);
    recorder.events.length = 0;
    editor = recorder.wrap(raw, PPTX_READS, { declaredEdits: () => withLog(raw.declaredEdits()) });
    editor.subscribe(onState);
    ($("save") as HTMLButtonElement).disabled = false;
    pptxTools(true);
    const sel = $<HTMLSelectElement>("layout");
    sel.replaceChildren(...(await editor.layouts()).map((l) => Object.assign(document.createElement("option"), { value: l.part, textContent: l.name || l.part.split("/").pop() })));
    $("layoutname").textContent = sel.selectedOptions[0]?.textContent ?? "Layout";
  }
  status(`${name}: ${pres!.slideCount} slides`);
}

/**
 * A deck the viewer cannot open: say why in words a person can act on, and leave no earlier deck on
 * screen as if it were this one. Codes are the viewer's public `OoxmlError.code` (@silurus/ooxml).
 */
function pptxOpenError(e: unknown): string {
  pres?.destroy();
  if (shown && shown !== pres) shown.destroy();
  pres = shown = null;
  canvas.getContext("2d")?.clearRect(0, 0, canvas.width, canvas.height);
  rail.replaceChildren();
  railFor = null;
  $("pageno").textContent = "";
  ($("save") as HTMLButtonElement).disabled = true;
  pptxTools(false);
  const code = (e as { code?: string })?.code;
  const detail = (e as Error)?.message ?? String(e);
  if (code === "encrypted" || code === "invalid-password" || code === "unsupported-encryption")
    return "it is password-protected (encrypted). Remove the password in PowerPoint (File > Info > Protect Presentation), save, and open it again.";
  if (code === "legacy-binary-format") return "it is an old binary PowerPoint file (.ppt). Save it as .pptx in PowerPoint and open that.";
  if (code === "not-ooxml") return `the file is damaged or is not a PowerPoint file (${detail})`;
  return detail;
}

// ---------- XLSX ----------

let xlsxViewer: XlsxViewer | null = null;
let xlsxBytes: Uint8Array | null = null;
let xlsxEditor: unknown = null;

async function openXlsx(bytes: Uint8Array, name: string): Promise<void> {
  if (xlsxEditor) return reloadWith(name);
  editor?.destroy();
  editor = null;
  closeDocx();
  setFormat("xlsx");
  $("file").textContent = name;
  fileName = name;
  if (!xlsxViewer) {
    // xlsx-style: the library's optional renderers (same pinned package): without them a ChartEx chart
    // (histogram, waterfall, treemap…) and a Region Map show the "unsupported chart" placeholder, a 3-D chart
    // falls back to 2-D and a TIFF picture is a render error.
    const [{ XlsxViewer, fontCss, officeFontSubstitutions }, { chartEx }, { threeD }, { regionMap }, { tiff }] = await Promise.all([
      import("@silurus/ooxml/xlsx"),
      import("@silurus/ooxml/chart-ex"),
      import("@silurus/ooxml/three-d"),
      import("@silurus/ooxml/region-map"),
      import("@silurus/ooxml/tiff"),
    ]);
    // xlsx-style: a host without the Office fonts paints Calibri and the rest with its own sans, whose wider
    // digits also widen every column (the viewer sizes columns by the default font's digit width, ECMA-376
    // Part 1, 18.3.1.13). The metric-compatible stand-ins served in dist/fonts (build.mjs) keep Excel's widths.
    // The optional CSS source accepts HTTP(S) only. On an Electron app://
    // origin keep the viewer's native font fallback and the workbook usable.
    const fonts = !["http:", "https:"].includes(location.protocol) ? [] : [
      fontCss({
        url: new URL("fonts/office-fonts.css", location.href).href,
        substitutions: [
          ...officeFontSubstitutions,
          { for: "Arial", use: "Arimo" },
          { for: "Times New Roman", use: "Tinos" },
          { for: "Courier New", use: "Cousine" },
          { for: "Georgia", use: "Gelasio" },
        ],
      }),
    ];
    xlsxViewer = new XlsxViewer($("viewer"), { fonts, chartEx, threeD, regionMap, tiff, marginRows: 30, marginCols: 10, selectionColor: "#2c7a55", onSelectionStateChange: () => formulaBar.update(), onSheetChange: () => formulaBar.update() });
  }
  // Review 9, finding 13: Edit only for a workbook the viewer opened (else the first reason stays).
  ($("edit") as HTMLButtonElement).disabled = true;
  xlsxBytes = null;
  // p-xlsx: an encrypted, legacy or non-ZIP file says so before the viewer tries it (and shows a blank grid).
  const first = bytesProblem(bytes);
  if (first) throw new Error(first);
  await xlsxViewer.load(bytes.slice().buffer);
  // p-xlsx: a part the viewer could not read is said, not shown as a blank grid (POI xlsx-corrupted, poc-xmlbomb).
  const failed = xlsxViewer.partFailures.map((f) => (f.kind === "sheet" ? `sheet "${f.sheetName}": ` : "") + (openProblem(bytes, new Error(f.message)) ?? f.message));
  if (!xlsxViewer.sheetCount) throw new Error(failed[0] ?? "the workbook has no sheet to show");
  xlsxBytes = bytes;
  ($("edit") as HTMLButtonElement).disabled = viewOnly;
  if (failed.length) status(`${name}: some parts could not be read and are not shown (${failed.slice(0, 2).join("; ")}).`, "warn");
  else status(viewOnly ? `${name}: view only` : "View only. Press Edit to change cells. Paste with Ctrl+V.");
}

async function enterXlsxEdit(): Promise<void> {
  if (viewOnly || !xlsxViewer || !xlsxBytes || xlsxEditor) return;
  ($("edit") as HTMLButtonElement).disabled = true;
  const { startXlsxEditor } = await import("./xlsx-entry.js");
  try {
    const started = await startXlsxEditor({ viewer: xlsxViewer, bytes: xlsxBytes, fileName });
    xlsxEditor = started;
    $("edit").classList.add("hide"); // the title bar says "Editing"
    paintIcons();
    formulaBar.setSource(started.formulaSource as FormulaSource);
  } catch (e) {
    status(`${fileName}: view only, editing could not start: ${openProblem(xlsxBytes, e) ?? (e as Error)?.message ?? String(e)}`, "error");
  }
}

/** Opening another file after XLSX editing starts: reload so no editor stays attached. */
function reloadWith(name: string): void {
  status(`Reloading to open ${name}… pick the file again.`);
  location.reload();
}

$("edit").addEventListener("click", () => void enterXlsxEdit());
const formulaBar = mountFormulaBar(() => xlsxViewer, () => $("viewer").querySelector<HTMLElement>("[tabindex]")?.focus({ preventScroll: true }));
// Every saved edit, undo and redo says so in the status line: the bar then shows the new content.
new MutationObserver(() => document.body.dataset.format === "xlsx" && formulaBar.update()).observe($("status"), { childList: true, characterData: true, subtree: true });
// The fx button of the formula bar is Insert Function, as in Excel.
$("fxbtn").addEventListener("click", () => $("xinsfn").click());
$("zoomin").addEventListener("click", () => xlsxViewer?.zoomIn());
$("zoomout").addEventListener("click", () => xlsxViewer?.zoomOut());
$("zoom100").addEventListener("click", () => xlsxViewer?.setScale(1));

/*
 * What the status line says when a Word file cannot be opened, or opens view only, in words
 * a person can act on (p-docx: the Apache POI files POI itself marks broken or encrypted).
 * The library's own message follows in brackets, so nothing is lost for a bug report.
 */
const CANNOT_OPEN: [RegExp, string][] = [
  [/must not be derivable from another part name/i, "is damaged: one part's name is derived from another's, which a package may not have (ECMA-376 Part 2, M1.11)."],
  [/password-protected|MS-OFFCRYPTO|encrypt/i, "is password-protected (encrypted). It cannot be opened here: remove the password in Word, then open it again."],
  [/not a readable ZIP package|central directory|has more data than|unexpected end/i, "is damaged: its ZIP container cannot be read (the file is cut short or corrupt)."],
  [/legacy binary Office file/i, "is an old binary Word file (.doc), not a .docx or .docm. Save it as .docx in Word first."],
  [/no main document part/i, "is not a Word document: the package has no main document (word/document.xml)."],
  [/resource limit exceeded.*depth/i, "nests its content more than 256 levels deep (tables in tables). It is refused so that a crafted file cannot exhaust the browser."],
];

const VIEW_ONLY: [RegExp, string][] = [
  [/duplicate zip entry/i, "the file is damaged: two ZIP entries have the same name, so a save could keep the wrong one."],
  [/undefined entity|DOCTYPE|DTD/i, "the file declares its own XML entities (a DTD). They are not expanded, so its text cannot be edited safely; Apache POI refuses DTDs by default."],
];

const raw = (e: unknown) => String((e as Error)?.message ?? e);
const pick = (table: [RegExp, string][], m: string) => table.find(([re]) => re.test(m))?.[1];

/** "<name> could not be opened: …" for an error from opening a DOCX. */
function cannotOpenText(name: string, e: unknown): string {
  const m = raw(e);
  const why = pick(CANNOT_OPEN, m);
  return why ? `${name} could not be opened: it ${why} [${m}]` : `${name} could not be opened: ${m}`;
}

/** Why editing is off, for an error from starting the editor on pages that are shown. */
function viewOnlyText(e: unknown): string {
  const m = raw(e);
  const why = pick(VIEW_ONLY, m);
  return why ? `${why} [${m}]` : m;
}

// ---------- DOCX (from apps/demo/docx.html of the docx-editor branch, c2/c3) ----------

const pagesEl = $<HTMLDivElement>("pages");
let docx: DocxDocument | null = null;
let docxEditor: DocxEditor | null = null;
const pageEls: HTMLDivElement[] = [];
const widths: number[] = [];
/** CSS px per point: pages are drawn at 96 dpi. */
const PX = 96 / 72;

/**
 * docx-view-fallback.ts is its own build entry, imported by URL: a bundled dynamic import would
 * move esbuild's helpers into a chunk main.js loads up front, and view-only mode loads no chunk.
 */
const FALLBACK = "./docx-view-fallback.js";
const fallback = () => import(/* @vite-ignore */ FALLBACK) as Promise<typeof import("./docx-view-fallback.js")>;
/** Renderer workarounds this file needed (docx-view-fallback.ts); empty for almost every file. */
const viewFixes = new Set<import("./docx-view-fallback.js").ViewFix>();
/** Objects the pages are drawn without (said in the status line). */
let viewLeft = 0;

/** Retry `run` with the workaround for its renderer error, while one is new; else rethrow. */
async function withViewFix<T>(run: () => Promise<T>): Promise<T> {
  for (;;) {
    try {
      return await run();
    } catch (e) {
      const { fixFor } = await fallback();
      const fix = fixFor(e);
      if (!fix || viewFixes.has(fix)) throw e;
      viewFixes.add(fix);
    }
  }
}

async function loadDocx(bytes: ArrayBuffer, mode: "main" | "worker" = "main"): Promise<DocxDocument> {
  const { DocxDocument } = await import("@silurus/ooxml/docx");
  if (viewFixes.size) {
    const { viewCopy } = await fallback();
    const c = await viewCopy(new Uint8Array(bytes), viewFixes);
    viewLeft = c.left;
    bytes = c.bytes.slice().buffer;
  }
  const d = await DocxDocument.load(bytes, { mode });
  if (showChanges) await d.setLayoutView({ showTrackedChanges: true });
  await d.waitUntilLayoutComplete();
  return d;
}

function showDocx(bytes: ArrayBuffer): Promise<void> {
  // The renderer takes the buffer (it is detached after a load): each try gets its own copy.
  return withViewFix(() => drawDocx(bytes.slice(0)));
}

async function drawDocx(bytes: ArrayBuffer): Promise<void> {
  const next = await loadDocx(bytes);
  const old = docx;
  docx = next;
  while (pageEls.length > next.pageCount) pageEls.pop()!.remove();
  for (let i = 0; i < next.pageCount; i++) {
    let el = pageEls[i];
    if (!el) {
      el = document.createElement("div");
      el.className = "page";
      el.dataset.page = String(i);
      el.appendChild(document.createElement("canvas"));
      pagesEl.appendChild(el);
      pageEls.push(el);
    }
    const size = next.pageSize(i);
    widths[i] = Math.round(size.widthPt * PX);
    el.style.width = `${widths[i]}px`;
    el.style.height = `${Math.round(size.heightPt * PX)}px`;
  }
  // Draw into fresh canvases and swap them in, so a page never shows half a redraw.
  try {
    await Promise.all(
      Array.from({ length: next.pageCount }, async (_, i) => {
        const c = document.createElement("canvas");
        await next.renderPage(c, i, { width: widths[i], dpr: devicePixelRatio });
        c.style.width = `${widths[i]}px`;
        pageEls[i]!.querySelector("canvas")!.replaceWith(c);
      }),
    );
  } catch (e) {
    // A retry (withViewFix) draws from a new document: this one goes.
    docx = old;
    next.destroy();
    throw e;
  }
  old?.destroy();
}

const docxHost: DocxHost = {
  get doc() {
    return docx!;
  },
  pageElement: (i) => pageEls[i]!,
  pageWidth: (i) => widths[i]!,
  show: showDocx,
  // Worker mode: the hidden layout runs off the main thread while the person types.
  measure: (bytes) => withViewFix(() => loadDocx(bytes.slice(0), "worker")),
  // Track changes on: deleted text is drawn struck through from the next redraw.
  setMarkup: (on) => void (showChanges = on || params.get("changes") === "show"),
};

function closeDocx(): void {
  docxEditor?.destroy();
  for (const s of document.querySelectorAll("[data-slot]")) s.replaceChildren();
  $("docx-side").replaceChildren();
  docxEditor = null;
  docx?.destroy();
  docx = null;
  for (const el of pageEls.splice(0)) el.remove();
  viewFixes.clear();
  viewLeft = 0;
}

async function openDocx(bytes: Uint8Array, name: string): Promise<void> {
  if (xlsxEditor) return reloadWith(name);
  editor?.destroy();
  editor = null;
  closeDocx();
  setFormat("docx");
  $("file").textContent = name;
  fileName = name;
  status("opening…");
  try {
    // Edit mode: workarounds no renderer error announces (text it would not draw).
    // A package opc-patch cannot read gets the renderer's own message below instead.
    if (!viewOnly) for (const f of await (await fallback()).needed(bytes).catch(() => [])) viewFixes.add(f);
    await showDocx(bytes.slice().buffer);
  } catch (e) {
    console.error(e);
    closeDocx();
    return status(cannotOpenText(name, e), "error");
  }
  if (!viewOnly) {
    const { DocxEditor, mountDocxTools } = await import("./docx-edit-entry.js");
    try {
      const raw = await DocxEditor.create(docxHost, bytes);
      recorder.events.length = 0;
      docxEditor = recorder.wrap(raw, DOCX_READS, { declaredEdits: () => withLog(raw.declaredEdits()) });
    } catch (e) {
      // The pages are shown: keep them, view only, and say why editing is off.
      return status(`${name}: ${docx!.pageCount} page(s), view only: ${viewOnlyText(e)}`, "warn");
    }
    docxEditor.subscribe(onDocxState);
    mountDocxTools(docxEditor, (name) => document.querySelector<HTMLElement>(`[data-slot="${name}"]`)!, $("docx-side"));
    paintIcons();
    setFormat("docx"); // the slots are filled: their groups and tabs are offered now
    for (const id of ["save", "bold", "italic", "underline", "list"]) ($(id) as HTMLButtonElement).disabled = false;
    docxEditor.focus();
  }
  status(`${name}: ${docx!.pageCount} page(s)${leftNote()}`);
}

/** Said while the pages are drawn without objects the viewer cannot draw (docx-view-fallback.ts). */
const leftNote = () => (viewLeft ? `; ${viewLeft} object(s) the viewer cannot draw are not shown (the file keeps them)` : "");

/** Show `size` (pt) in a size box: a select gets an option for a size its list lacks. */
function showSize(el: HTMLInputElement | HTMLSelectElement, size: number | null): void {
  if (document.activeElement === el) return;
  const v = size === null ? "" : String(Math.round(size * 2) / 2);
  if (el instanceof HTMLSelectElement && v && ![...el.options].some((o) => o.value === v || (!o.value && o.textContent === v))) el.append(Object.assign(document.createElement("option"), { textContent: v, value: v }));
  el.value = v;
}
/** The first family of a CSS font shorthand or family list ("bold 16px \"Noto Sans\", sans-serif" -> Noto Sans). */
const family = (f: string | null | undefined) => (f ?? "").replace(/^.*?\d+(\.\d+)?px\s+/, "").split(",")[0]!.trim().replace(/^["']|["']$/g, "");

// Home > Font shows the font and size at the caret (Word): read from the viewer's runs of the caret's page.
let docxFontSeq = 0;
let docxFontTimer = 0;
async function syncDocxFont(): Promise<void> {
  const ed = docxEditor;
  const d = docx;
  const g = ed?.caretGeometry();
  if (!ed || !d || !g) return;
  const n = ++docxFontSeq;
  const runs = (await d.collectPageRuns(g.page, { width: widths[g.page] }).catch(() => [])).filter((r) => r.text.trim() && r.fontSize > 0);
  if (n !== docxFontSeq || !runs.length) return;
  const mid = g.y + g.h / 2;
  const dist = (r: (typeof runs)[number]) => (mid < r.y ? r.y - mid : mid > r.y + r.h ? mid - r.y - r.h : 0) * 1000 + (g.x < r.x ? r.x - g.x : g.x > r.x + r.w ? g.x - r.x - r.w : 0);
  const r = runs.reduce((a, b) => (dist(b) < dist(a) ? b : a));
  const font = document.getElementById("dx-font") as HTMLInputElement | null;
  if (font && document.activeElement !== font) font.value = family(r.font);
  const size = document.getElementById("dx-size") as HTMLInputElement | null;
  if (size) showSize(size, (r.fontSize * 72) / 96);
}

function onDocxState(s: DocxState): void {
  docxBusy = !!(s.pending || s.composing);
  clearTimeout(docxFontTimer);
  if (!s.pending && !s.composing) docxFontTimer = window.setTimeout(() => void syncDocxFont(), 120);
  ($("undo") as HTMLButtonElement).disabled = !s.canUndo;
  ($("redo") as HTMLButtonElement).disabled = !s.canRedo;
  $("notice").textContent = s.notice;
  status(s.composing ? "composing…" : s.pending ? "typing… (redraws after a pause)" : s.editedParts.length ? `${s.editedParts.length} part changed` : `click to place the caret${leftNote()}`);
}

for (const id of ["bold", "italic", "underline", "list"]) {
  $(id).addEventListener("pointerdown", (e) => {
    if (!docxEditor && !editor) return;
    e.stopPropagation();
    e.preventDefault(); // keep focus (and the IME) in the document
  });
}
for (const [id, prop] of Object.entries({ bold: "w:b", italic: "w:i", underline: "w:u" } as const)) {
  $(id).addEventListener("click", () => void docxEditor?.format(prop).then(() => docxEditor?.focus()));
}
$("list").addEventListener("click", () => void docxEditor?.toggleList().then(() => docxEditor?.focus()));
for (const [id, kind] of Object.entries({ bold: "b", italic: "i", underline: "u" } as const)) {
  $(id).addEventListener("click", () => {
    const ed = editor;
    if (ed) void ed.formatState().then((st) => ed.format({ kind, on: !st[kind] }));
  });
}

// ---------- PPTX tools (they only call the editor; view mode hides them) ----------

const onChange = (id: string, fn: (v: string, el: HTMLInputElement) => void) =>
  $(id).addEventListener("change", (e) => {
    const el = e.target as HTMLInputElement;
    if (el.value) fn(el.value, el);
    if (el.tagName === "SELECT" && id !== "layout") el.value = "";
  });
onChange("fontsize", (v) => void editor?.format({ kind: "sz", pt: Number(v) }));
onChange("fontcolor", (v) => void editor?.format({ kind: "color", rgb: v.slice(1) }));
for (const b of document.querySelectorAll<HTMLButtonElement>("[data-algn]")) b.addEventListener("click", () => void editor?.format({ kind: "algn", value: b.dataset.algn as "l" }));
onChange("bullets", (v) => void editor?.format({ kind: "bullet", value: v as "char" }));
onChange("spacing", (v) => void editor?.format({ kind: "lnSpc", pct: Number(v) }));
onChange("addshape", (v) => void editor?.addShape(v as "rect"));
onChange("addshape2", (v) => void editor?.addShape(v as "rect"));
onChange("fillcolor", (v) => void editor?.setColor("fill", v));
onChange("linecolor", (v) => void editor?.setColor("line", v));
onChange("picture", async (_v, el) => {
  const f = el.files?.[0];
  if (f) await editor?.insertImage(new Uint8Array(await f.arrayBuffer()));
  el.value = "";
});
$("front").addEventListener("click", () => void editor?.zOrder("front"));
$("back").addEventListener("click", () => void editor?.zOrder("back"));
$("dup").addEventListener("click", () => void editor?.duplicateSelected());
$("alt").addEventListener("click", async () => {
  if (!editor) return;
  const cur = await editor.altText();
  if (cur === null) return status("Select a shape or picture first.");
  const next = prompt("Alt text (describe the picture for people who cannot see it):", cur);
  if (next !== null) await editor.setAltText(next);
});
$("layout").addEventListener("change", (e) => ($("layoutname").textContent = (e.target as HTMLSelectElement).selectedOptions[0]?.textContent ?? "Layout"));
$("addslide").addEventListener("click", () => void editor?.addSlide($<HTMLSelectElement>("layout").value || undefined));
$("dupslide").addEventListener("click", () => void editor?.duplicateSlide());
$("delslide").addEventListener("click", () => void editor?.deleteSlide());
// Format controls keep the edit box's selection (the editor remembers it while they have focus).
for (const el of document.querySelectorAll<HTMLElement>("button.ptool, [data-for~=pptx] button.b")) el.addEventListener("pointerdown", (e) => editor?.state.editing && e.preventDefault());
// View > Show > Notes: the notes pane under the slide.
$("viewnotes").addEventListener("click", () => {
  const off = document.body.classList.toggle("no-notes");
  $("viewnotes").setAttribute("aria-pressed", String(!off));
});

// ---------- slide thumbnails (viewer only; in edit mode a drag moves a slide) ----------

const rail = $<HTMLDivElement>("rail");
let railFor: PptxPresentation | null = null;
let railSeq = -1;
let railBusy: Promise<void> = Promise.resolve();
async function drawRail(p: PptxPresentation): Promise<void> {
  railBusy = railBusy.then(async () => {
    if (pres !== p) return;
    const seq = editor?.state.slideSeq ?? 0;
    const full = railFor !== p && (rail.children.length !== p.slideCount || railSeq !== seq);
    // Thumbnails are rebuilt only when the slide count changes: the same count keeps its elements (and
    // redraws them all below), so a thumbnail being dragged is never swapped out under the pointer.
    if (rail.children.length !== p.slideCount) {
      rail.replaceChildren();
      for (let i = 0; i < p.slideCount; i++) rail.appendChild(thumb(i));
    }
    railSeq = seq;
    // Redraw every thumbnail when the deck changed under it, else only the current one.
    const which = full || railFor === null ? [...Array(p.slideCount).keys()] : [slide];
    railFor = p;
    for (const i of which) {
      const el = rail.children[i] as HTMLElement | undefined;
      const c = el?.querySelector("canvas");
      if (c) await p.renderSlide(c, i, { width: 160, dpr: devicePixelRatio }).catch(() => undefined);
    }
    for (const [i, el] of [...rail.children].entries()) el.classList.toggle("current", i === slide);
  });
  return railBusy;
}
/*
 * Reorder by dragging a thumbnail, with pointer events: the slide under the pointer when it is released
 * is the drop place (marked while dragging), and the panel scrolls when the pointer nears its top or
 * bottom edge. Pointer events rather than HTML drag and drop, so a panel that scrolls during the drag
 * never loses it.
 */
let thumbDrag: { from: number; x: number; y: number; moved: boolean } | null = null;
let dropOn: HTMLElement | null = null;
let afterDrag = false;
const thumbAt = (x: number, y: number) => document.elementFromPoint(x, y)?.closest<HTMLElement>("#rail .thumb") ?? null;
function startThumbDrag(e: PointerEvent, i: number): void {
  if (e.button !== 0 || !editor) return;
  thumbDrag = { from: i, x: e.clientX, y: e.clientY, moved: false };
}
document.addEventListener("pointermove", (e) => {
  const d = thumbDrag;
  if (!d) return;
  if (!d.moved && Math.hypot(e.clientX - d.x, e.clientY - d.y) < 5) return;
  d.moved = true;
  const r = rail.getBoundingClientRect();
  if (e.clientY < r.top + 24) rail.scrollBy(0, -12);
  else if (e.clientY > r.bottom - 24) rail.scrollBy(0, 12);
  const t = thumbAt(e.clientX, e.clientY);
  if (t !== dropOn) {
    dropOn?.classList.remove("drop");
    dropOn = t && Number(t.dataset.i) !== d.from ? t : null;
    dropOn?.classList.add("drop");
  }
});
document.addEventListener("pointerup", (e) => {
  const d = thumbDrag;
  thumbDrag = null;
  dropOn?.classList.remove("drop");
  dropOn = null;
  if (!d?.moved) return;
  // The click that follows a drag (same task, when it ends on the slide it began on) is not a click on a slide.
  afterDrag = true;
  setTimeout(() => (afterDrag = false), 0);
  const t = thumbAt(e.clientX, e.clientY);
  const to = t ? Number(t.dataset.i) : NaN;
  if (Number.isInteger(to) && to !== d.from && editor) void editor.moveSlide(d.from, to);
});
document.addEventListener("pointercancel", () => ((thumbDrag = null), dropOn?.classList.remove("drop"), (dropOn = null)));

function thumb(i: number): HTMLElement {
  const el = document.createElement("div");
  el.className = "thumb";
  el.tabIndex = 0;
  el.dataset.i = String(i);
  el.setAttribute("aria-label", `Slide ${i + 1}`);
  const n = document.createElement("span");
  n.textContent = String(i + 1);
  // The slide's own shape before it is drawn: a thumbnail that grows when drawn moves the ones under it.
  const c = document.createElement("canvas");
  if (pres) c.style.aspectRatio = `${pres.slideWidth} / ${pres.slideHeight}`;
  el.append(n, c);
  el.addEventListener("click", () => !afterDrag && void host.goTo(i).then(() => el.focus()));
  el.addEventListener("keydown", (e) => {
    if ((e.key === "Delete" || e.key === "Backspace") && editor) {
      e.preventDefault();
      void editor.deleteSlide(i);
    }
  });
  if (!viewOnly) el.addEventListener("pointerdown", (e) => startThumbDrag(e, i));
  return el;
}

/** `?file=<url>` opens a file at load (used by the e2e); XLSX with `&mode=edit` starts editing. */
const ready = (async () => {
  const url = params.get("file");
  if (!url) return;
  let name: string;
  let bytes: Uint8Array;
  try {
    const source = new URL(url, location.href);
    name = params.get("name") || decodeURIComponent(source.pathname.split("/").pop() || "file");
    const response = await fetch(source);
    if (!response.ok) throw new Error(`HTTP ${response.status}`);
    bytes = new Uint8Array(await response.arrayBuffer());
  } catch (error) {
    status(`Cannot load file: ${error instanceof Error ? error.message : String(error)}`, "error");
    return;
  }
  await openBytes(bytes, name);
  if (XLSX.test(name) && xlsxViewer && params.get("mode") === "edit") await enterXlsxEdit();
})();

// Home > Font shows the font and size of the selected or edited shape's text (PowerPoint), from the viewer's runs.
let pptxFontSeq = 0;
let pptxFontFor = "";
async function syncPptxFont(s: EditorState): Promise<void> {
  const id = s.editing?.shapeId ?? s.selected?.shapeId;
  // Read again only when the shape, the slide or the deck's edits changed (the runs come from the viewer).
  const key = `${slide}|${id ?? ""}|${s.editedParts.length}|${s.canUndo}|${s.slideSeq}|${s.editing ? "e" : ""}`;
  if (key === pptxFontFor) return;
  pptxFontFor = key;
  const n = ++pptxFontSeq;
  const p = pres;
  const runs = id && p ? (await p.collectSlideRuns(slide, WIDTH).catch(() => [])).filter((r) => r.shapeId === id && r.text.trim()) : [];
  if (n !== pptxFontSeq) return;
  const r = runs[0];
  $<HTMLInputElement>("pfont").value = r ? family(r.font) : "";
  showSize($<HTMLSelectElement>("fontsize"), r?.fontSize && p ? (r.fontSize * p.slideWidth) / 12700 / WIDTH : null);
}

function onState(s: EditorState): void {
  void syncPptxFont(s);
  if (pres && s.slideSeq !== railSeq) void drawRail(pres);
  ($("undo") as HTMLButtonElement).disabled = !s.canUndo;
  ($("redo") as HTMLButtonElement).disabled = !s.canRedo;
  ($("delete") as HTMLButtonElement).disabled = !s.selected;
  status(
    s.notice ??
      (s.composing
        ? "composing…"
        : s.editing
          ? `editing shape ${s.editing.shapeId} · Esc to finish`
          : s.selected
            ? `shape ${s.selected.shapeId} selected · drag, arrows, Delete · click again to edit text`
            : s.editedParts.length
              ? `${s.editedParts.length} part(s) changed`
              : "click a shape to select it"),
  );
}

function status(t: string, kind: "" | "warn" | "error" = ""): void {
  $("status").textContent = t;
  $("status").className = kind;
}

$<HTMLInputElement>("pick").addEventListener("change", (e) => {
  const f = (e.target as HTMLInputElement).files?.[0];
  if (f) void openFile(f);
});
for (const id of ["prev", "viewprev"]) $(id).addEventListener("click", () => void host.goTo(slide - 1));
for (const id of ["next", "viewnext"]) $(id).addEventListener("click", () => void host.goTo(slide + 1));
// PPTX wiring; the XLSX editor sets its own onclick on the shared Undo/Redo.
$("undo").addEventListener("click", () => void editor?.undo());
$("undo").addEventListener("click", () => void docxEditor?.undo().then(() => docxEditor?.focus()));
$("redo").addEventListener("click", () => void docxEditor?.redo().then(() => docxEditor?.focus()));
for (const id of ["undo", "redo", "save"]) {
  $(id).addEventListener("pointerdown", (e) => {
    if (!docxEditor) return;
    e.stopPropagation();
    e.preventDefault();
  });
}
for (const id of ["textbox", "textbox2"]) $(id).addEventListener("click", () => void editor?.addTextBox());
$("delete").addEventListener("click", () => void editor?.deleteSelected());
$("redo").addEventListener("click", () => void editor?.redo());
/** MIME type per presentation extension (ECMA-376 Part 1, 15.2.13; [MS-PPTX] for the macro-enabled ones). */
const PPTX_MIME: Record<string, string> = {
  pptx: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
  ppsx: "application/vnd.openxmlformats-officedocument.presentationml.slideshow",
  potx: "application/vnd.openxmlformats-officedocument.presentationml.template",
  pptm: "application/vnd.ms-powerpoint.presentation.macroEnabled.12",
  ppsm: "application/vnd.ms-powerpoint.slideshow.macroEnabled.12",
  potm: "application/vnd.ms-powerpoint.template.macroEnabled.12",
};
$("save").addEventListener("click", async () => {
  if (docxEditor) return saveDocx();
  if (!editor) return;
  await editor.endSession();
  const bytes = await editor.save();
  const a = document.createElement("a");
  // Keep the extension: a .pptm (macros), .ppsx (show) or .potx (template) keeps its main part's content
  // type on save, and PowerPoint refuses a file whose extension does not match it.
  const ext = /\.(pptx|pptm|ppsx|ppsm|potx|potm)$/i.exec(fileName)?.[1]?.toLowerCase() ?? "pptx";
  a.href = URL.createObjectURL(new Blob([bytes.slice().buffer], { type: PPTX_MIME[ext] }));
  a.download = fileName.replace(/\.(pptx|pptm|ppsx|ppsm|potx|potm)$/i, "") + ".edited." + ext;
  const downloaded = window.dispatchEvent(new CustomEvent("ooxml:save", { cancelable: true, detail: { name: a.download, bytes: bytes.slice() } }));
  if (downloaded) a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 10_000);
  status(downloaded ? `saved ${a.download}` : "Sent to host app");
});

async function saveDocx(): Promise<void> {
  const bytes = await docxEditor!.save();
  const a = document.createElement("a");
  // A .docm keeps its macros and its extension (Word refuses a macro document named .docx).
  const docm = /\.docm$/i.test(fileName);
  a.href = URL.createObjectURL(new Blob([bytes.slice().buffer], { type: docm ? "application/vnd.ms-word.document.macroEnabled.12" : "application/vnd.openxmlformats-officedocument.wordprocessingml.document" }));
  a.download = fileName.replace(/\.doc[xm]$/i, "") + (docm ? ".edited.docm" : ".edited.docx");
  const downloaded = window.dispatchEvent(new CustomEvent("ooxml:save", { cancelable: true, detail: { name: a.download, bytes: bytes.slice() } }));
  if (downloaded) a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 10_000);
  status(downloaded ? `saved ${a.download}` : "Sent to host app");
}

/*
 * Microsoft's shortcuts for ribbon commands the editors do not take themselves (their own keys, such as Ctrl+B,
 * Ctrl+Z, Ctrl+D, Ctrl+Enter, stay theirs). A shortcut runs the ribbon command, so it does what the button does,
 * and only when that command is shown and enabled. Typing in a ribbon box, the task pane or an XLSX cell is left alone.
 */
const SHORTCUTS: Record<string, Record<string, string>> = {
  all: { "ctrl+s": "@save", "ctrl+f": "#find|#dx-find", "ctrl+h": "#replace|#dx-replace-find" },
  pptx: { "ctrl+l": "#align-l", "ctrl+e": "#align-ctr", "ctrl+r": "#align-r", "ctrl+j": "#align-just", "ctrl+m": "#addslide", pagedown: "#next", pageup: "#prev" },
  docx: { "ctrl+l": "#dx-align-left", "ctrl+e": "#dx-align-center", "ctrl+r": "#dx-align-right", "ctrl+j": "#dx-align-both", "ctrl+m": "#dx-indent", "ctrl+shift+m": "#dx-outdent", "ctrl+k": "#dx-link-url", "ctrl+alt+m": "#dx-comment-text", "ctrl+alt+f": "#dx-fn-text", "ctrl+shift+e": "#dx-track" },
  xlsx: { "ctrl+u": "#xunderline", "ctrl+shift+l": "#xfilter", "shift+f2": "#xnote", "shift+f3": "#xinsfn", "alt+=": "#xautosum", "shift+f11": "#addsheet" },
};
document.addEventListener("keydown", (e) => {
  if (e.isComposing || e.keyCode === 229) return;
  const t = e.target as HTMLElement;
  if (t.closest?.("#chrome, #docx-side, .xlsx-cell-input")) return;
  const k = [e.ctrlKey || e.metaKey ? "ctrl" : "", e.altKey ? "alt" : "", e.shiftKey ? "shift" : "", e.key.length === 1 ? e.key.toLowerCase() : e.key.toLowerCase()].filter(Boolean).join("+");
  const fmt = document.body.dataset.format ?? "none";
  const want = SHORTCUTS[fmt]?.[k] ?? SHORTCUTS.all![k];
  if (!want || viewOnly) return;
  const sel = want === "@save" ? (fmt === "xlsx" ? "#download" : "#save") : want;
  const el = sel.split("|").map((q) => document.querySelector<HTMLElement>(q)).find((x) => x && !(x as HTMLButtonElement).disabled && x.closest("[data-for]")?.matches(`[data-for~="${fmt}"]`) !== false);
  if (!el) return;
  e.preventDefault();
  e.stopPropagation();
  const panel = el.closest<HTMLElement>("[role=tabpanel]");
  if (panel) selectTab(panel.id.replace(/^panel-/, ""));
  const menu = el.closest<HTMLElement>(".menu");
  if (menu?.hidden) document.querySelector<HTMLElement>(`[aria-controls="${menu.id}"]`)?.click();
  if (el instanceof HTMLInputElement && el.type === "checkbox") el.click();
  else if (el instanceof HTMLInputElement) el.focus();
  else el.click();
}, true);

// Test hooks (read-only views plus the same actions the buttons run).
(window as unknown as Record<string, unknown>).__demo = {
  viewOnly,
  get slide() {
    return slide;
  },
  get pres() {
    return pres;
  },
  get editor() {
    return editor;
  },
  goTo: (i: number) => host.goTo(i),
};
(window as unknown as Record<string, unknown>).__docx = {
  viewOnly,
  get doc() {
    return docx;
  },
  get editor() {
    return docxEditor;
  },
};
(window as unknown as Record<string, unknown>).xlsxDemo = {
  get viewer() {
    return xlsxViewer;
  },
  get editor() {
    return xlsxEditor;
  },
  ready,
  enterEdit: enterXlsxEdit,
};
