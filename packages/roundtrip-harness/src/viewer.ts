import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { chromium, type Browser, type Page } from "playwright-core";

/**
 * Runs @silurus/ooxml (public exports only) in headless Chromium.
 * Files are served by page.route on a fake origin, so no socket listens and
 * every request outside that origin is refused (no fonts or CDNs from the net).
 */
const ORIGIN = "http://ooxml.test";
// The browser loads the public "./pptx" export; its own lazy chunks sit beside it.
const OOXML_DIST = path.dirname(fileURLToPath(import.meta.resolve("@silurus/ooxml/pptx")));

const MIME: Record<string, string> = {
  ".mjs": "text/javascript",
  ".js": "text/javascript",
  ".wasm": "application/wasm",
  ".json": "application/json",
  ".css": "text/css",
};

const PAGE = `<!doctype html><html><body style="margin:0;background:#fff">
<canvas id="c"></canvas>
<script type="module">
import { PptxPresentation } from '/ooxml/pptx.mjs';
const W = 1280;
async function fetchBytes(u) { return await (await fetch(u)).arrayBuffer(); }
async function renderAll(pres) {
  const c = document.createElement('canvas');
  const out = [];
  for (let i = 0; i < pres.slideCount; i++) {
    try {
      await pres.renderSlide(c, i, { width: W, dpr: 1 });
      const ctx = c.getContext('2d');
      out.push({ w: c.width, h: c.height, data: ctx.getImageData(0, 0, c.width, c.height).data });
    } catch (e) { out.push({ error: String(e && e.message || e) }); }
  }
  return out;
}
window.openInfo = async (u) => {
  const pres = await PptxPresentation.load(await fetchBytes(u));
  await pres.waitUntilLayoutComplete();
  return { pres, slideCount: pres.slideCount, partFailures: pres.partFailures.map(f => f.slideIndex + ':' + f.message) };
};
// Rectangles (px at width W) covering the given shapes in a presentation:
// their frames (rotation included) and every text run they draw, plus a margin.
const MARGIN = 8;
// reach: EMU a shadow or glow may draw past the shape (review 8, finding 8).
async function shapeRects(pres, i, ids, reach) {
  const k = W / pres.slideWidth;
  const pad = MARGIN + Math.ceil((reach || 0) * k);
  const rects = [];
  const frames = new Map();
  // f1: "box:x,y,cx,cy" (EMU): a touched picture's frame, which has no shape id here.
  for (const id of ids) {
    const m = /^box:(-?\\d+),(-?\\d+),(\\d+),(\\d+)$/.exec(id);
    if (m) rects.push([+m[1] * k, +m[2] * k, (+m[1] + +m[3]) * k, (+m[2] + +m[4]) * k]);
  }
  for (const e of await pres.collectSlideElements(i)) {
    if (!e.shapeId || !ids.includes(e.shapeId)) continue;
    const b = e.bounds, cx = (b.x + b.width / 2) * k, cy = (b.y + b.height / 2) * k;
    const r = (b.rotation || 0) * Math.PI / 180, hw = b.width * k / 2, hh = b.height * k / 2;
    const ex = Math.abs(hw * Math.cos(r)) + Math.abs(hh * Math.sin(r)), ey = Math.abs(hw * Math.sin(r)) + Math.abs(hh * Math.cos(r));
    rects.push([cx - ex, cy - ey, cx + ex, cy + ey]);
    frames.set(e.shapeId, [cx - ex, cy - ey, cx + ex, cy + ey]);
  }
  // A table has no shape id among the elements; its runs carry it. A cell edit can
  // grow its row and move every row below, so a touched table is masked as drawn:
  // the box around all its cells' rectangles. shortcut: the whole table, not only
  // the rows from the edited one down; L11 checks the other cells byte for byte.
  const tables = new Map();
  for (const run of await pres.collectSlideRuns(i, W)) {
    if (!run.shapeId || !ids.includes(run.shapeId)) continue;
    const x = run.shapeX + run.inShapeX, y = run.shapeY + run.inShapeY;
    rects.push([x, y, x + run.w, y + run.h]);
    if (run.tableCell) {
      const t = tables.get(run.shapeId) ?? [Infinity, Infinity, -Infinity, -Infinity];
      tables.set(run.shapeId, [Math.min(t[0], run.shapeX), Math.min(t[1], run.shapeY), Math.max(t[2], run.shapeX + run.shapeW), Math.max(t[3], run.shapeY + run.shapeH)]);
    }
  }
  // The table's frame too (its empty cells draw no run; banded fills): the viewer gives a
  // table no shape id, so it is the table element whose box meets the runs' box.
  const tableEls = (await pres.collectSlideElements(i)).filter((e) => e.elementType === "table");
  for (const t of tables.values()) {
    for (const e of tableEls) {
      const b = [e.bounds.x * k, e.bounds.y * k, (e.bounds.x + e.bounds.width) * k, (e.bounds.y + e.bounds.height) * k];
      if (b[0] <= t[2] && b[2] >= t[0] && b[1] <= t[3] && b[3] >= t[1]) (t[0] = Math.min(t[0], b[0])), (t[1] = Math.min(t[1], b[1])), (t[2] = Math.max(t[2], b[2])), (t[3] = Math.max(t[3], b[3]));
    }
    // A row that grows pushes the rows below it past the table's frame (pypptx shp-shapes):
    // the table's columns are masked from its top to the slide's bottom.
    rects.push([t[0] - MARGIN, t[1] - MARGIN, t[2] + MARGIN, pres.slideHeight * k + 1]);
  }
  // Review 6, finding 10: a box that grows with its text (spAutoFit) or text that runs
  // past the frame draws the box's fill and line around the text, not around a:xfrm.
  // Each run also reports its shape's box as drawn; and the box around a shape's runs,
  // padded by the default text insets (about 12 px here), covers the grown frame.
  const boxes = new Map();
  for (const run of await pres.collectSlideRuns(i, W)) {
    if (!run.shapeId || !ids.includes(run.shapeId) || run.tableCell) continue;
    rects.push([run.shapeX, run.shapeY, run.shapeX + run.shapeW, run.shapeY + run.shapeH]);
    const x = run.shapeX + run.inShapeX, y = run.shapeY + run.inShapeY;
    const b = boxes.get(run.shapeId) ?? [Infinity, Infinity, -Infinity, -Infinity];
    boxes.set(run.shapeId, [Math.min(b[0], x), Math.min(b[1], y), Math.max(b[2], x + run.w), Math.max(b[3], y + run.h)]);
  }
  for (const [id, [a, b, c, d]] of boxes) {
    const f = frames.get(id) ?? [a, b, c, d];
    rects.push([Math.min(f[0], a - 12), Math.min(f[1], b - 12), Math.max(f[2], c + 12), Math.max(f[3], d + 12)]);
  }
  return rects.map(([a, b, c, d]) => [a - pad, b - pad, c + pad, d + pad]);
}
function diffOutside(x, y, rects) {
  if (x.w !== y.w || x.h !== y.h) return -1;
  let diff = 0;
  for (let k = 0; k < x.data.length; k += 4) {
    if (x.data[k] === y.data[k] && x.data[k+1] === y.data[k+1] && x.data[k+2] === y.data[k+2] && x.data[k+3] === y.data[k+3]) continue;
    const p = k / 4, px = p % x.w, py = (p - px) / x.w;
    if (rects.some(([a, b, c, d]) => px >= a && px <= c && py >= b && py <= d)) continue;
    diff++;
  }
  return diff;
}
window.compare = async (uA, uB, masks, pads, pairs) => {
  masks = masks || {};
  pads = pads || {};
  const a = await window.openInfo(uA), b = await window.openInfo(uB);
  const ra = await renderAll(a.pres), rb = await renderAll(b.pres);
  const slides = [];
  // f1: with pairs ([original, saved] slide indexes, from the slide parts), slide ia is compared
  // with saved slide ib (a moved slide with itself); masks are by original index. Without: i with i.
  const list = pairs || Array.from({ length: Math.max(ra.length, rb.length) }, (_, i) => [i, i]);
  for (const [ia, i] of list) {
    const x = ra[ia], y = rb[i];
    if (!x || !y) { slides.push({ i, missing: true }); continue; }
    if (x.error || y.error) { slides.push({ i, errorA: x.error, errorB: y.error }); continue; }
    const ids = masks[ia];
    const rects = ids ? [...await shapeRects(a.pres, ia, ids, pads[ia] || 0), ...await shapeRects(b.pres, i, ids, pads[ia] || 0)] : [];
    slides.push({ i, diffPixels: diffOutside(x, y, rects), pixels: x.w * x.h, masked: ids ? rects.length : undefined });
  }
  const res = { a: { slideCount: a.slideCount, partFailures: a.partFailures }, b: { slideCount: b.slideCount, partFailures: b.partFailures }, slides };
  a.pres.destroy(); b.pres.destroy();
  return res;
};
window.probe = async (u, partNames) => {
  const { pres, slideCount } = await window.openInfo(u);
  const slides = [];
  for (let i = 0; i < slideCount; i++) {
    const els = await pres.collectSlideElements(i, { maxTextCharacters: 0 });
    slides.push(els.map(e => ({ elementIndex: e.elementIndex, origin: e.origin, type: e.elementType, shapeId: e.shapeId ?? null, name: e.name ?? null, rows: e.rowCount ?? null, cols: e.columnCount ?? null })));
  }
  const partIndex = {};
  for (const p of partNames) partIndex[p] = { bare: pres.getSlideIndexByPartName(p) ?? null, slash: pres.getSlideIndexByPartName('/' + p) ?? null };
  pres.destroy();
  return { slideCount, slides, partIndex };
};
// XLSX: load both, render the top-left 40 x 15 cells of the requested sheet pairs.
window.xlsxCompare = async (uA, uB, pairs) => {
  const { XlsxWorkbook } = await import('/ooxml/xlsx.mjs');
  const a = await XlsxWorkbook.load(await fetchBytes(uA));
  const b = await XlsxWorkbook.load(await fetchBytes(uB));
  const vp = { row: 1, col: 1, rows: 40, cols: 15 };
  // rows: [r1, r2] bands masked across the full width (cells whose colour depends on others' values).
  const draw = async (wb, i, cells, rows) => {
    const c = document.createElement('canvas');
    const rects = [];
    const band = (rows || []).map(() => [Infinity, -Infinity]);
    const runs = [];
    const onTextRun = cells ? (r) => {
      runs.push(r);
      (rows || []).forEach(([r1, r2], k) => { if (r.row >= r1 && r.row <= r2) { band[k][0] = Math.min(band[k][0], r.y); band[k][1] = Math.max(band[k][1], r.y + r.height); } });
    } : undefined;
    try {
      await wb.renderViewport(c, i, vp, { width: 1000, height: 600, dpr: 1, onTextRun });
      // A changed cell's text may overflow into the empty cells beside it, as in Excel:
      // its mask runs to the next text of the same row on either side.
      for (const r of runs) {
        if (!cells.includes(r.cellRef)) continue;
        const same = runs.filter((o) => o !== r && o.row === r.row);
        const left = Math.max(-1, ...same.filter((o) => o.x + o.width <= r.x).map((o) => o.x + o.width));
        const right = Math.min(c.width + 1, ...same.filter((o) => o.x >= r.x + r.width).map((o) => o.x));
        rects.push([left - 4, r.y - 4, right + 4, r.y + r.height + 4]);
      }
      // A changed cell with no text in this render (an empty cell whose fill or border
      // changed: review 6, finding 8): a text run reports its cell's box, so the box comes
      // from a run in the same column and one in the same row; without one, the whole band.
      const colOf = (s) => [...s].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
      for (const ref of cells || []) {
        if (runs.some((r) => r.cellRef === ref)) continue;
        const m = /^([A-Z]+)([0-9]+)$/.exec(ref);
        if (!m) continue;
        const col = colOf(m[1]), row = Number(m[2]);
        if (row > vp.row + vp.rows || col > vp.col + vp.cols) continue;
        const cr = runs.find((o) => o.col === col), rr = runs.find((o) => o.row === row);
        rects.push([cr ? cr.x - 4 : -1, rr ? rr.y - 4 : -1, cr ? cr.x + cr.width + 4 : c.width + 1, rr ? rr.y + rr.height + 4 : c.height + 1]);
      }
      // A band with no text in it (a chart over empty cells): from the end of the text above
      // to the start of the text below.
      (rows || []).forEach(([r1, r2], k) => {
        const [y1, y2] = band[k];
        if (y1 <= y2) return void rects.push([-1, y1 - 6, c.width + 1, y2 + 6]);
        const above = runs.filter((o) => o.row < r1).map((o) => o.y + o.height), below = runs.filter((o) => o.row > r2).map((o) => o.y);
        rects.push([-1, (above.length ? Math.max(...above) : 0) - 6, c.width + 1, (below.length ? Math.min(...below) : c.height) + 6]);
      });
      // [r, 1048576]: from row r to the end (rows below may move); where row r starts is the
      // first run at or below it, else the end of the last run above it.
      for (const [r1, r2] of rows || []) {
        if (r2 < 1048576) continue;
        const below = runs.filter((o) => o.row >= r1).map((o) => o.y), above = runs.filter((o) => o.row < r1).map((o) => o.y + o.height);
        const top = below.length ? Math.min(...below) : above.length ? Math.max(...above) : 0;
        rects.push([-1, top - 6, c.width + 1, c.height + 1]);
      }
      return { w: c.width, h: c.height, data: c.getContext('2d').getImageData(0, 0, c.width, c.height).data, rects };
    } catch (e) { return { error: String(e && e.message || e) }; }
  };
  const renders = [];
  for (let i = 0; i < b.sheetCount; i++) { const r = await draw(b, i); renders.push(r.error ? { i, error: r.error } : { i }); }
  // The original's sheets too, so a part failure the viewer finds only while rendering is
  // counted on both sides (review 6 sweep: POI 60384 has rows past 1048576).
  for (let i = 0; i < a.sheetCount; i++) await draw(a, i);
  const out = [];
  // pairs: [ia, ib] or [ia, ib, cells]: cells are left out (their text in both renders).
  for (const [ia, ib, cells, rows] of pairs) {
    const x = await draw(a, ia, cells, rows), y = await draw(b, ib, cells, rows);
    if (x.error || y.error) { out.push({ ia, ib, errorA: x.error, errorB: y.error }); continue; }
    out.push({ ia, ib, diffPixels: diffOutside(x, y, cells ? [...x.rects, ...y.rects] : []), masked: cells ? cells.length : undefined });
  }
  const res = { a: { sheetCount: a.sheetCount, names: a.sheetNames, partFailures: a.partFailures.map(f => (f.sheetName ?? '') + ':' + f.message) },
    b: { sheetCount: b.sheetCount, names: b.sheetNames, partFailures: b.partFailures.map(f => (f.sheetName ?? '') + ':' + f.message) }, renders, pairs: out };
  a.destroy(); b.destroy();
  return res;
};
// DOCX: load both, render every page of the save (L9), compare pages (L10).
// mode "all": every page; "before-needle": pages before the first original page
// whose text contains the needle; "none": nothing.
window.docxCompare = async (uA, uB, needle, mode) => {
  const { DocxDocument } = await import('/ooxml/docx.mjs');
  const a = await DocxDocument.load(await fetchBytes(uA));
  const b = await DocxDocument.load(await fetchBytes(uB));
  await a.waitUntilLayoutComplete(); await b.waitUntilLayoutComplete();
  const draw = async (doc, i) => {
    const c = document.createElement('canvas');
    try {
      await doc.renderPage(c, i, { width: 800, dpr: 1 });
      return { w: c.width, h: c.height, data: c.getContext('2d').getImageData(0, 0, c.width, c.height).data };
    } catch (e) { return { error: String(e && e.message || e) }; }
  };
  const renders = [];
  for (let i = 0; i < b.pageCount; i++) { const r = await draw(b, i); if (r.error) renders.push({ i, error: r.error }); }
  // p-docx (POI Bug51170.docx, a PDF picture): the original's own page errors, read only when the
  // save has some, so an error the original has too is not counted as the save's.
  const rendersA = [];
  if (renders.length) for (let i = 0; i < a.pageCount; i++) { const r = await draw(a, i); if (r.error) rendersA.push({ i, error: r.error }); }
  let upTo = 0;
  let needlePage = -1;
  if (mode === 'all') upTo = Math.min(a.pageCount, b.pageCount);
  else if (mode === 'before-needle' && needle) {
    for (let i = 0; i < a.pageCount && needlePage < 0; i++) {
      const t = (await a.collectPageRuns(i)).map(r => r.text).join('').replace(/\\s+/g, '');
      if (t.includes(needle)) needlePage = i;
    }
    // Review 9, finding 10: text pulled back by the edit (widow control, keep-with-next)
    // changes the page before the first edited paragraph's too: compare the pages before that one.
    upTo = needlePage < 1 ? 0 : needlePage - 1;
  }
  const pages = [];
  for (let i = 0; i < upTo; i++) {
    const x = await draw(a, i), y = await draw(b, i);
    // A page neither side can draw, with the same error, is not compared (sameError).
    if (x.error && x.error === y.error) { pages.push({ i, diffPixels: 0, sameError: x.error }); continue; }
    if (x.error || y.error) { pages.push({ i, errorA: x.error, errorB: y.error }); continue; }
    let diff = 0;
    if (x.w !== y.w || x.h !== y.h) diff = -1;
    else for (let k = 0; k < x.data.length; k += 4) if (x.data[k] !== y.data[k] || x.data[k+1] !== y.data[k+1] || x.data[k+2] !== y.data[k+2] || x.data[k+3] !== y.data[k+3]) diff++;
    pages.push({ i, diffPixels: diff });
  }
  const pf = (d) => d.partFailures.map(f => (f.part ?? f.kind ?? '') + ':' + f.message);
  const res = { a: { pageCount: a.pageCount, partFailures: pf(a) }, b: { pageCount: b.pageCount, partFailures: pf(b) }, renders, rendersA, pages, needlePage };
  a.destroy(); b.destroy();
  return res;
};
window.ready = true;
</script></body></html>`;

export interface Viewer {
  page: Page;
  serve(id: string, bytes: Uint8Array): string;
  close(): Promise<void>;
}

/** OOXML_CHROMIUM picks a Chromium binary; otherwise playwright-core's own. */
export function chromiumPath(): string | undefined {
  const p = process.env.OOXML_CHROMIUM;
  if (p && !fs.existsSync(p)) throw new Error(`Chromium not found at ${p} (OOXML_CHROMIUM)`);
  return p;
}

export async function openViewer(): Promise<Viewer> {
  const browser: Browser = await chromium.launch({ executablePath: chromiumPath() });
  const page = await browser.newPage();
  const files = new Map<string, Uint8Array>();
  await page.route("**/*", async (route) => {
    const url = new URL(route.request().url());
    if (url.origin !== ORIGIN) return route.abort();
    if (url.pathname === "/") return route.fulfill({ body: PAGE, contentType: "text/html" });
    if (url.pathname.startsWith("/file/")) {
      const b = files.get(decodeURIComponent(url.pathname.slice(6)));
      return b ? route.fulfill({ body: Buffer.from(b), contentType: "application/octet-stream" }) : route.fulfill({ status: 404 });
    }
    if (url.pathname.startsWith("/ooxml/")) {
      const rel = path.normalize(decodeURIComponent(url.pathname.slice(7)));
      const abs = path.join(OOXML_DIST, rel);
      if (!abs.startsWith(OOXML_DIST + path.sep) || !fs.existsSync(abs)) return route.fulfill({ status: 404 });
      return route.fulfill({ body: fs.readFileSync(abs), contentType: MIME[path.extname(abs)] ?? "application/octet-stream" });
    }
    return route.fulfill({ status: 404 });
  });
  await page.goto(ORIGIN + "/");
  await page.waitForFunction(() => (window as unknown as { ready?: boolean }).ready === true, null, { timeout: 60_000 });
  return {
    page,
    serve(id, bytes) {
      files.set(id, bytes);
      return `${ORIGIN}/file/${encodeURIComponent(id)}`;
    },
    close: () => browser.close(),
  };
}

export interface CompareResult {
  a: { slideCount: number; partFailures: string[] };
  b: { slideCount: number; partFailures: string[] };
  slides: { i: number; diffPixels?: number; pixels?: number; masked?: number; missing?: boolean; errorA?: string; errorB?: string }[];
}

/** masks: slide index -> shape ids whose frames and text are left out of the comparison. */
export async function compareRenders(v: Viewer, a: Uint8Array, b: Uint8Array, masks: Record<number, string[]> = {}, pads: Record<number, number> = {}, pairs?: [number, number][]): Promise<CompareResult> {
  const ua = v.serve("a", a);
  const ub = v.serve("b", b);
  return v.page.evaluate(([x, y, m, p, q]) => (window as unknown as { compare: (a: string, b: string, m: unknown, p: unknown, q: unknown) => Promise<CompareResult> }).compare(x as string, y as string, m, p, q), [ua, ub, masks, pads, pairs ?? null] as const);
}

export interface XlsxCompareResult {
  a: { sheetCount: number; names: string[]; partFailures: string[] };
  b: { sheetCount: number; names: string[]; partFailures: string[] };
  renders: { i: number; error?: string }[];
  pairs: { ia: number; ib: number; diffPixels?: number; masked?: number; errorA?: string; errorB?: string }[];
}

export async function compareXlsx(v: Viewer, a: Uint8Array, b: Uint8Array, pairs: ([number, number] | [number, number, string[]] | [number, number, string[], [number, number][]])[]): Promise<XlsxCompareResult> {
  const ua = v.serve("xa", a);
  const ub = v.serve("xb", b);
  return v.page.evaluate(([x, y, p]) => (window as unknown as { xlsxCompare: (a: string, b: string, p: unknown) => Promise<XlsxCompareResult> }).xlsxCompare(x as string, y as string, p), [ua, ub, pairs] as const);
}

export interface DocxCompareResult {
  a: { pageCount: number; partFailures: string[] };
  b: { pageCount: number; partFailures: string[] };
  renders: { i: number; error: string }[];
  /** The original's page errors, read only when `renders` is not empty. */
  rendersA: { i: number; error: string }[];
  pages: { i: number; diffPixels?: number; errorA?: string; errorB?: string; sameError?: string }[];
  needlePage: number;
}

export async function compareDocx(v: Viewer, a: Uint8Array, b: Uint8Array, needle: string | null, mode: "all" | "before-needle" | "none"): Promise<DocxCompareResult> {
  const ua = v.serve("da", a);
  const ub = v.serve("db", b);
  return v.page.evaluate(([x, y, n, m]) => (window as unknown as { docxCompare: (a: string, b: string, n: string | null, m: string) => Promise<DocxCompareResult> }).docxCompare(x as string, y as string, n as string | null, m as string), [ua, ub, needle, mode] as const);
}

export interface ProbeElement {
  elementIndex: number;
  origin: string;
  type: string;
  shapeId: string | null;
  name: string | null;
  rows: number | null;
  cols: number | null;
}
export interface ProbeResult {
  slideCount: number;
  slides: ProbeElement[][];
  partIndex: Record<string, { bare: number | null; slash: number | null }>;
}

export async function probeDeck(v: Viewer, bytes: Uint8Array, partNames: string[]): Promise<ProbeResult> {
  const u = v.serve("probe", bytes);
  return v.page.evaluate(([x, p]) => (window as unknown as { probe: (u: string, p: string[]) => Promise<ProbeResult> }).probe(x as string, p as string[]), [u, partNames] as const);
}
