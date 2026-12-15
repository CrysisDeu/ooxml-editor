// Shared setup and page helpers for the demo e2e files.
import { before, after } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { chromium } from "playwright-core";
import { checkRoundtrip, parseEdit } from "../../../packages/roundtrip-harness/dist/src/check.js";
import { openViewer } from "../../../packages/roundtrip-harness/dist/src/viewer.js";
import { startServer } from "../server.mjs";
import { rb } from "./ribbon.mjs";

const here = path.dirname(fileURLToPath(import.meta.url));
export const repo = path.resolve(here, "../../..");
export const FIX = path.join(repo, "packages/opc-patch/test/fixtures");
/** OOXML_SOFFICE: the LibreOffice the harness runs (default /usr/local/bin/soffice), e.g. a wrapper capping memory and time. */
export const SOFFICE = process.env.OOXML_SOFFICE ? { soffice: process.env.OOXML_SOFFICE } : {};
export const PRIVATE = process.env.OOXML_PRIVATE_CORPUS ?? path.resolve(repo, "../ooxml-private-corpus");
export const privateDecks = () => (fs.existsSync(PRIVATE) ? fs.readdirSync(PRIVATE).filter((f) => f.endsWith(".pptx")).sort() : []);

/** Register server/browser/harness hooks; results land in $OOXML_E2E_OUT/<name>.json. */
export function useE2E(name) {
  const OUT = process.env.OOXML_E2E_OUT ?? fs.mkdtempSync(path.join(os.tmpdir(), "ooxml-e2e-"));
  if (path.resolve(OUT).startsWith(repo + path.sep)) throw new Error("OOXML_E2E_OUT must be outside the repository");
  fs.mkdirSync(OUT, { recursive: true });
  const ctx = { OUT, results: [], base: "", browser: null, harnessViewer: null, server: null };
  before(async () => {
    ctx.server = await startServer(0);
    ctx.base = `http://127.0.0.1:${ctx.server.address().port}/`;
    ctx.browser = await chromium.launch({ executablePath: process.env.OOXML_CHROMIUM });
    ctx.harnessViewer = await openViewer();
  });
  after(async () => {
    fs.writeFileSync(path.join(OUT, `${name}.json`), JSON.stringify(ctx.results, null, 1));
    await ctx.harnessViewer?.close();
    await ctx.browser?.close();
    ctx.server?.close();
  });
  return ctx;
}

export async function openDeck(ctx, page, file, mode = "") {
  await page.goto(ctx.base + (mode ? `?mode=${mode}` : ""));
  await page.setInputFiles("#pick", file);
  await page.waitForFunction(() => window.__demo.pres && (window.__demo.viewOnly || window.__demo.editor));
}

/** The slide shape with the largest rendered text on a slide: our "title". */
export async function titleShape(page, slide = 0) {
  return page.evaluate(async (slide) => {
    const pres = window.__demo.pres;
    const els = await pres.collectSlideElements(slide);
    const runs = await pres.collectSlideRuns(slide, 960);
    const ok = new Set(els.filter((e) => e.origin === "slide" && e.elementType === "shape" && e.shapeId).map((e) => e.shapeId));
    const best = runs.filter((r) => r.shapeId && ok.has(r.shapeId) && r.text.trim()).sort((a, b) => b.fontSize - a.fontSize)[0];
    if (!best) return null;
    const el = els.find((e) => e.shapeId === best.shapeId);
    const scale = 960 / pres.slideWidth;
    return { shapeId: best.shapeId, run: { x: best.shapeX + best.inShapeX, y: best.shapeY + best.inShapeY, w: best.w, h: best.h, text: best.text, fontSize: best.fontSize }, bounds: { x: el.bounds.x * scale, y: el.bounds.y * scale, w: el.bounds.width * scale, h: el.bounds.height * scale, rotation: el.bounds.rotation } };
  }, slide);
}

/** Bounds (CSS px, canvas-relative) of every selectable shape on a slide. */
export async function shapes(page, slide = 0) {
  return page.evaluate(async (slide) => {
    const pres = window.__demo.pres;
    const k = 960 / pres.slideWidth;
    return (await pres.collectSlideElements(slide))
      .filter((e) => e.origin === "slide" && e.elementType === "shape" && e.shapeId)
      .map((e) => ({ shapeId: e.shapeId, name: e.name, x: e.bounds.x * k, y: e.bounds.y * k, w: e.bounds.width * k, h: e.bounds.height * k, rotation: e.bounds.rotation, emu: e.bounds }));
  }, slide);
}

export async function canvasBox(page) {
  return page.locator("#canvas").boundingBox();
}

/** Click a point (canvas px) and wait for the selection frame of that shape. */
export async function selectAt(page, x, y, shapeId) {
  const box = await canvasBox(page);
  await page.mouse.click(box.x + x, box.y + y);
  await page.waitForFunction((id) => window.__demo.editor.state.selected?.shapeId === id, shapeId);
}

/** a2 behaviour, a3 gesture: click selects, a second click on the frame edits the text. */
export async function clickShape(page, t) {
  const box = await canvasBox(page);
  const x = box.x + t.run.x + Math.min(8, t.run.w / 2), y = box.y + t.run.y + t.run.h / 2;
  await page.mouse.click(x, y);
  await page.waitForSelector(".ooxml-selection");
  await page.mouse.click(x, y);
  await page.waitForSelector(".ooxml-edit-box");
}

/** Drag with the mouse from (x, y) by (dx, dy), canvas px, in steps like a person. */
export async function drag(page, x, y, dx, dy) {
  const box = await canvasBox(page);
  await page.mouse.move(box.x + x, box.y + y);
  await page.mouse.down();
  await page.mouse.move(box.x + x + dx, box.y + y + dy, { steps: 8 });
  await page.mouse.up();
}

/**
 * Poll from Node until fn() is truthy. Not page.waitForFunction: Playwright
 * treats the Promise an async predicate returns as truthy and returns at once.
 */
export async function until(fn, { timeout = 15000, interval = 40, what = "condition" } = {}) {
  const end = Date.now() + timeout;
  for (;;) {
    const v = await fn();
    if (v) return v;
    if (Date.now() > end) throw new Error(`timed out waiting for ${what}`);
    await new Promise((r) => setTimeout(r, interval));
  }
}

export const editorState = (page) => page.evaluate(() => window.__demo.editor.state);
export const partText = (page, part) => page.evaluate((p) => window.__demo.editor.partText(p), part);
/** Wait until the part's text satisfies pred. */
export const waitPart = (page, part, pred, what = "part text") => until(async () => pred(await partText(page, part)), { what });
export const waitIdle = (page) => page.waitForFunction(() => window.__demo.editor.state.selected || !window.__demo.editor.state.editing);

/** Save through the button, run the harness with the editor's own declarations. */
export async function saveAndCheck(ctx, page, originalFile, label) {
  const declared = await page.evaluate(() => window.__demo.editor.declaredEdits());
  const parts = await page.evaluate(() => window.__demo.editor.declaredParts?.() ?? { added: [], removed: [] });
  const [download] = await Promise.all([page.waitForEvent("download"), rb(page).click("#save")]);
  const savedPath = path.join(ctx.OUT, `${label}.pptx`);
  await download.saveAs(savedPath);
  const rules = await checkRoundtrip(new Uint8Array(fs.readFileSync(originalFile)), new Uint8Array(fs.readFileSync(savedPath)), { edits: declared.map(parseEdit), added: parts.added, removed: parts.removed, pasted: parts.pasted, copies: parts.copies, reopen: true, viewer: ctx.harnessViewer, scratch: ctx.OUT, ...SOFFICE });
  ctx.results.push({ label, declared, parts, rules });
  // OOXML_E2E_KEEP=<dir>: the save as a session folder (the reviews' drive15.mjs layout), for their check scripts.
  if (process.env.OOXML_E2E_KEEP) {
    const k = process.env.OOXML_E2E_KEEP;
    fs.mkdirSync(k, { recursive: true });
    fs.copyFileSync(originalFile, path.join(k, `${label}.orig.pptx`));
    fs.copyFileSync(savedPath, path.join(k, `${label}.saved.pptx`));
    fs.writeFileSync(path.join(k, `${label}.json`), JSON.stringify({ id: label, fmt: "pptx", declared, parts }));
  }
  return { rules, declared, parts, savedPath };
}

export function assertHarness(rules) {
  const fails = rules.filter((r) => r.status === "FAIL");
  assert.deepEqual(fails, [], fails.map((f) => `${f.id}: ${f.detail}`).join("\n"));
  // Review 3, finding 1a: a real editor declaration always lets L10 compare the edited slide.
  const l10 = rules.find((r) => r.id.startsWith("L10 "));
  assert.ok(!l10 || !/not compared/.test(l10.detail), `L10: ${l10?.detail}`);
}

/** Attribute values of the a:off/a:ext of a shape id, read from slide XML. */
export function xfrmOf(xml, id) {
  const i = xml.indexOf(`<p:cNvPr id="${id}"`);
  assert.ok(i >= 0, `shape ${id} in XML`);
  const rest = xml.slice(i);
  const end = rest.search(/<\/p:(sp|cxnSp)>/);
  const seg = rest.slice(0, end);
  const off = /<a:off x="(-?\d+)" y="(-?\d+)"/.exec(seg), ext = /<a:ext cx="(\d+)" cy="(\d+)"/.exec(seg);
  return off && ext ? { x: +off[1], y: +off[2], cx: +ext[1], cy: +ext[2] } : null;
}
