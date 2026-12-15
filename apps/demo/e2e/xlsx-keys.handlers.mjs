// Handlers for the Excel keyboard-shortcut case table of docs/stories/xlsx.md (marker with
// handlers=apps/demo/e2e/xlsx-keys.handlers.mjs): real key presses in the demo, in Chromium, on the
// public fixture xlsx-012 in edit mode. One page per case. Words:
//   actions  press KEYS (Playwright names: Control+B, Shift+Enter, Meta+Z …) | type "text"
//            | press-download KEYS (keys that save: the browser download is kept)
//   expects  moved DR DC (the active cell is DR rows, DC columns from where the case started)
//            | value "text" (the starting cell's value in the editor's current file; "" = empty)
//            | same-as above|left (the starting cell now holds what the cell above / left held)
//            | saved | no-save | editing yes|no | input "text" (the open cell input holds it)
//            | input-content (the open input holds the cell's content as it started)
//            | bold | italic (the starting cell) | back-to-start (the file is the opened file again)
//            | after-first-save (the file is the one the first save made) | lossless (the last save)
//            | active REF|col:N | moved-down-some | moved-up-some | selection N|all
//            | underline | filter-on | note "text" (New Note's prompt is answered "Check") | input-starts "text"
//            | sheet-added | focused "#css" | downloaded
// Contexts: where the active cell starts. number C8 (594, read by SUM(Widths) in G9), text B8 ("A1"),
// empty E9, formula-input C7 (841, read by G9 and G11).
import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";

const here = path.dirname(fileURLToPath(import.meta.url));
const FIX = path.resolve(here, "../../../packages/opc-patch/test/fixtures/xlsx-012-formulas-names.xlsx");
const SHEET = "xlsx-012";
const CHROME = process.env.OOXML_CHROMIUM;

export async function open() {
  const { chromium } = await import("playwright-core");
  const { startServer } = await import("../server.mjs");
  const server = await startServer(0);
  const browser = await chromium.launch({ executablePath: CHROME });
  return { server, browser, base: `http://127.0.0.1:${server.address().port}/` };
}
export async function close(env) {
  await env?.browser?.close();
  env?.server?.close();
}

let D, A1;
async function mods() {
  D ??= await import("../../../packages/xlsx-editor/cases/story-driver.mjs");
  A1 ??= await import("../../../packages/xlsx-editor/dist/src/a1.js");
  await D.load();
}

const START = { number: "C8", text: "B8", empty: "E9", "formula-input": "C7" };

async function setup(env, _row, name) {
  await mods();
  const ctx = await env.browser.newContext({ viewport: { width: 1280, height: 760 } });
  await ctx.route("**/__fixture/**", (route) => route.fulfill({ body: fs.readFileSync(FIX), contentType: "application/octet-stream" }));
  const page = await ctx.newPage();
  // A prompt (New Note asks for the note text) gets "Check".
  page.on("dialog", (d) => void d.accept("Check"));
  const errors = [];
  page.on("pageerror", (e) => errors.push(String(e)));
  await page.goto(`${env.base}?file=${encodeURIComponent("/__fixture/xlsx-012.xlsx")}&mode=edit`);
  await page.evaluate(() => window.xlsxDemo.ready);
  await page.waitForFunction(() => !!window.xlsxDemo.editor && window.xlsxDemo.editor.session.engineReady, null, { timeout: 30000 });
  const ref = START[name];
  await page.evaluate((r) => window.xlsxDemo.viewer.setSelection(r), ref);
  await page.locator("#viewer [tabindex]").first().focus();
  const st = { ctx, page, errors, ref, name };
  st.bytes0 = await bytes(st);
  st.saves0 = await saveCount(st);
  st.cells0 = new Map();
  for (const r of [ref, above(ref), left(ref)]) st.cells0.set(r, await D.savedCell(st.bytes0, SHEET, r));
  st.content0 = await page.evaluate(([s, r]) => window.xlsxDemo.editor.session.contentFor(s, r), [SHEET, ref]);
  return st;
}
export const contexts = Object.fromEntries(Object.keys(START).map((k) => [k, { setup, teardown: (st) => st.ctx.close() }]));

const above = (ref) => {
  const a = A1.parseA1(ref);
  return A1.toA1({ row: Math.max(1, a.row - 1), col: a.col });
};
const left = (ref) => {
  const a = A1.parseA1(ref);
  return A1.toA1({ row: a.row, col: Math.max(1, a.col - 1) });
};
const saveCount = (st) => st.page.evaluate(() => window.xlsxDemo.editor.saves.length);
async function bytes(st) {
  const b64 = await st.page.evaluate(() => {
    const u = window.xlsxDemo.editor.session.bytes;
    let out = "";
    for (let i = 0; i < u.length; i += 0x8000) out += String.fromCharCode.apply(null, u.subarray(i, i + 0x8000));
    return btoa(out);
  });
  return new Uint8Array(Buffer.from(b64, "base64"));
}
/** Let the step finish: no save in flight, the editor not busy, and nothing new for 400 ms. */
async function settle(st) {
  const probe = () => st.page.evaluate(() => `${window.xlsxDemo.editor.saves.length}|${window.xlsxDemo.editor.ui.busy}|${window.xlsxDemo.editor.session.bytes.length}|${document.querySelectorAll(".xlsx-cell-input").length}`);
  let last = await probe(), same = 0;
  for (let i = 0; i < 100 && same < 4; i++) {
    await st.page.waitForTimeout(100);
    const now = await probe();
    same = now === last && !now.includes("|true|") ? same + 1 : 0;
    last = now;
  }
}
const active = (st) =>
  st.page.evaluate(() => {
    const a = window.xlsxDemo.viewer.selectionState?.activeCell;
    if (!a) return null;
    let s = "";
    for (let c = a.col; c > 0; c = Math.floor((c - 1) / 26)) s = String.fromCharCode(65 + ((c - 1) % 26)) + s;
    return s + a.row;
  });

export const actions = {
  /** Press keys that save the file: the download it starts is kept as st.download (its name). */
  async "press-download"(st, keys) {
    const [d] = await Promise.all([st.page.waitForEvent("download", { timeout: 15000 }), st.page.keyboard.press(keys.trim())]);
    st.download = d.suggestedFilename();
  },
  async press(st, keys) {
    await st.page.keyboard.press(keys.trim());
    await settle(st);
  },
  /** Type text into the active cell: the first key opens the cell input, the rest go into it. */
  async type(st, a) {
    const t = JSON.parse(a);
    await st.page.keyboard.type(t[0]);
    await st.page.waitForSelector(".xlsx-cell-input");
    if (t.length > 1) await st.page.keyboard.type(t.slice(1));
    await st.page.waitForFunction((v) => document.querySelector(".xlsx-cell-input")?.value === v, t);
  },
};

const same = (v) => ({ type: v.type, value: v.value });
export const expects = {
  /** The active cell is REF; REF may be col:N (that column, the starting row). */
  async active(st, a) {
    const want = a.trim().startsWith("col:") ? A1.toA1({ row: A1.parseA1(st.ref).row, col: Number(a.trim().slice(4)) }) : a.trim();
    assert.equal(await active(st), want);
  },
  /** The active cell is further down than where it started. */
  async "moved-down-some"(st) {
    const now = A1.parseA1(await active(st));
    assert.ok(now.row > A1.parseA1(st.ref).row, `active cell ${A1.toA1(now)}`);
  },
  async "moved-up-some"(st) {
    const now = A1.parseA1((await active(st)) ?? "A1");
    assert.ok(now.row < A1.parseA1(st.ref).row || now.row === 1, `active cell ${A1.toA1(now)}`);
  },
  /** The selection covers N cells (N = all: the whole sheet). */
  async selection(st, a) {
    const n = await st.page.evaluate(() => {
      const s = window.xlsxDemo.viewer.selectionState;
      const r = s?.areas?.[s.activeAreaIndex ?? 0];
      if (!r) return 1;
      if (r.kind === "cells") return (r.bottom - r.top + 1) * (r.right - r.left + 1);
      return 1048576 * 16384; // whole rows / columns / sheet
    });
    if (a.trim() === "all") assert.ok(n >= 1048576, `${n} cells selected`);
    else assert.equal(n, Number(a));
  },
  async moved(st, a) {
    const [dr, dc] = a.trim().split(/\s+/).map(Number);
    const p = A1.parseA1(st.ref);
    assert.equal(await active(st), A1.toA1({ row: p.row + dr, col: p.col + dc }));
  },
  async value(st, a) {
    const want = JSON.parse(a);
    const v = await D.savedCell(await bytes(st), SHEET, st.ref);
    assert.equal(v.type === "empty" ? "" : String(v.value), want);
  },
  async "same-as"(st, a) {
    const from = a.trim() === "above" ? above(st.ref) : left(st.ref);
    const v = await D.savedCell(await bytes(st), SHEET, st.ref);
    assert.deepEqual(same(v), same(st.cells0.get(from)), `${st.ref} should hold what ${from} held`);
  },
  async saved(st) {
    assert.ok((await saveCount(st)) > st.saves0, "nothing was saved");
  },
  async "no-save"(st) {
    await st.page.waitForTimeout(300);
    assert.equal(await saveCount(st), st.saves0, "a save happened");
  },
  async editing(st, a) {
    const open = (await st.page.locator(".xlsx-cell-input").count()) > 0;
    assert.equal(open, a.trim() === "yes", `cell input ${open ? "open" : "closed"}`);
  },
  async input(st, a) {
    assert.equal(await st.page.inputValue(".xlsx-cell-input"), JSON.parse(a));
  },
  async "input-content"(st) {
    assert.equal(await st.page.inputValue(".xlsx-cell-input"), st.content0);
  },
  async bold(st) {
    const f = await st.page.evaluate(([s, r]) => window.xlsxDemo.editor.session.fontFlags(s, r), [SHEET, st.ref]);
    assert.equal(f.bold, true, `${st.ref} not bold`);
  },
  async underline(st) {
    const v = await st.page.evaluate(([s, r]) => window.xlsxDemo.editor.session.cellFormat(s, r), [SHEET, st.ref]);
    assert.equal(v?.font?.underline, true, `${st.ref} not underlined`);
  },
  async "filter-on"(st) {
    assert.ok(await st.page.evaluate((s) => window.xlsxDemo.editor.session.filterRangeOf(s), SHEET), "no filter");
  },
  async note(st, a) {
    const n = await st.page.evaluate(async ([s, r]) => (await window.xlsxDemo.editor.session.notes(s)).get(r) ?? null, [SHEET, st.ref]);
    assert.equal(n, JSON.parse(a));
  },
  async "input-starts"(st, a) {
    const v = await st.page.inputValue(".xlsx-cell-input");
    assert.ok(v.startsWith(JSON.parse(a)), `the input holds ${JSON.stringify(v)}`);
  },
  async "sheet-added"(st) {
    const n = await st.page.evaluate(() => window.xlsxDemo.editor.session.sheetNames());
    assert.equal(n.length, 2, `sheets: ${n.join(", ")}`);
  },
  async focused(st, a) {
    const ok = await st.page.evaluate((q) => document.activeElement === document.querySelector(q), JSON.parse(a));
    assert.ok(ok, `${JSON.parse(a)} has no focus`);
  },
  async downloaded(st) {
    assert.ok(st.download, "no download");
    assert.match(st.download, /\.xlsx$/);
  },
  async italic(st) {
    const f = await st.page.evaluate(([s, r]) => window.xlsxDemo.editor.session.fontFlags(s, r), [SHEET, st.ref]);
    assert.equal(f.italic, true, `${st.ref} not italic`);
  },
  async "back-to-start"(st) {
    assert.deepEqual(await bytes(st), st.bytes0, "the file is not the opened file");
  },
  async "after-first-save"(st) {
    const first = await st.page.evaluate((i) => Array.from(window.xlsxDemo.editor.saves[i].after), st.saves0);
    assert.deepEqual(Array.from(await bytes(st)), first, "the file is not the one the first save made");
  },
  async lossless(st) {
    const s = await st.page.evaluate(() => {
      const r = window.xlsxDemo.editor.saves.at(-1);
      return r && { before: Array.from(r.before), after: Array.from(r.after), editSet: r.editSet, addedParts: r.addedParts, removedParts: r.removedParts };
    });
    assert.ok(s, "no save");
    const fails = await D.lossless(new Uint8Array(s.before), { bytes: new Uint8Array(s.after), editSet: s.editSet, addedParts: s.addedParts, removedParts: s.removedParts });
    assert.deepEqual(fails.map((f) => f.rule ?? f.message), []);
    assert.deepEqual(st.errors, [], "page errors");
  },
};
