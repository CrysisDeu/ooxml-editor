// Handlers for the PPTX browser case tables (docs/stories/pptx.md, markers with
// handlers=apps/demo/e2e/pptx-keys.handlers.mjs): real key presses and ribbon clicks in the demo,
// in Chromium, on the public fixtures. One page per case. Words:
//   actions  press KEYS (Playwright names: Control+B, Shift+ArrowLeft, Meta+Z …) | type "text"
//            | caret P:O | caret end | select P:O-P:O | select all-text | ribbon #id | ribbon-select #id VALUE
//            | edit (open the selected shape's text) | escape | select-shape | goto N | wait
//            | press-mac KEYS / press-save-mac KEYS (a macOS key, see pressMac) | press-save KEYS
//   expects  text "…" | contains "…" | len+ N | paras+ N | caret P:O | caret-o end|start|N | caret-p N
//            | caret-moved left|right|up|down|none | sel-len N | sel-empty | run-attr A=V at P:O | run-attr A absent at P:O
//            | para-attr A=V at P | para-child TAG at P | editing yes|no | selected yes|no | slide N
//            | slides+ N | edited yes|no | undoable yes|no | redoable yes|no | shape-moved DX DY (EMU) | shapes+ N
//            | notice yes|no | saved-lossless (save, then the round-trip harness, no reopen) | focus-in-box yes|no
// Positions P:O are paragraph:offset in the edited text body (offsets clamp to the paragraph).
import assert from "node:assert/strict";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { createRequire } from "node:module";

const here = path.dirname(fileURLToPath(import.meta.url));
const FIX = path.resolve(here, "../../../packages/opc-patch/test/fixtures");
const F008 = path.join(FIX, "pptx-008-placeholders.pptx");
const F005 = path.join(FIX, "pptx-005-japanese-text.pptx");
const F003 = path.join(FIX, "pptx-003-table-units.pptx");
const F007 = path.join(FIX, "pptx-007-group-connectors.pptx");
const F020 = path.join(FIX, "pptx-020-table-row-growth.pptx");

export async function open() {
  const { chromium } = await import("playwright-core");
  const { startServer } = await import("../server.mjs");
  const server = await startServer(0);
  const browser = await chromium.launch({ executablePath: process.env.OOXML_CHROMIUM });
  const OUT = process.env.OOXML_E2E_OUT ?? fs.mkdtempSync(path.join(os.tmpdir(), "ooxml-pptx-cases-"));
  fs.mkdirSync(OUT, { recursive: true });
  return { server, browser, base: `http://127.0.0.1:${server.address().port}/`, OUT };
}
export async function close(env) {
  await env?.browser?.close();
  env?.server?.close();
}

const until = async (fn, what, timeout = 15000) => {
  const end = Date.now() + timeout;
  for (;;) {
    const v = await fn();
    if (v) return v;
    if (Date.now() > end) throw new Error(`timed out waiting for ${what}`);
    await new Promise((r) => setTimeout(r, 30));
  }
};
const st = (page) => page.evaluate(() => window.__demo.editor?.state ?? null);
/** Wait until the editor's write counter stops moving and its queue is idle. */
async function settle(page) {
  let last = -1;
  for (let i = 0; i < 100; i++) {
    const now = await page.evaluate(async () => {
      const e = window.__demo.editor;
      if (!e) return -1;
      await e["queue"];
      return e.state.seq;
    });
    if (now === last) return;
    last = now;
    await new Promise((r) => setTimeout(r, 60));
  }
}

async function newPage(env, file, mode = "") {
  const page = await env.browser.newPage({ viewport: { width: 1400, height: 900 }, permissions: ["clipboard-read", "clipboard-write"] });
  page.on("dialog", (d) => void d.accept(""));
  page.errors = [];
  page.on("pageerror", (e) => page.errors.push(e.message));
  await page.goto(env.base + (mode ? `?mode=${mode}` : ""));
  await page.setInputFiles("#pick", file);
  await page.waitForFunction(() => window.__demo.pres && (window.__demo.viewOnly || window.__demo.editor));
  await page.bringToFront();
  return page;
}

/** The text shape on slide `slide` with the most text (or the largest font), as the demo draws it. */
async function pickShape(page, slide, how) {
  return page.evaluate(async ([slide, how]) => {
    const pres = window.__demo.pres;
    const els = await pres.collectSlideElements(slide);
    const runs = await pres.collectSlideRuns(slide, 960);
    const ok = new Set(els.filter((e) => e.origin === "slide" && e.elementType === "shape" && e.shapeId).map((e) => e.shapeId));
    const by = new Map();
    for (const r of runs) if (r.shapeId && ok.has(r.shapeId) && r.text.trim() && !r.tableCell) {
      const v = by.get(r.shapeId) ?? { runs: [], chars: 0, font: 0 };
      v.runs.push(r);
      v.chars += r.text.length;
      v.font = Math.max(v.font, r.fontSize);
      by.set(r.shapeId, v);
    }
    const all = [...by.entries()].sort((a, b) => (how === "title" ? b[1].font - a[1].font : b[1].runs.length - a[1].runs.length));
    const [id, v] = all[0] ?? [];
    if (!id) return null;
    const r = v.runs[0];
    return { shapeId: id, x: r.shapeX + r.inShapeX + Math.min(8, r.w / 2), y: r.shapeY + r.inShapeY + r.h / 2 };
  }, [slide, how]);
}
async function clickAt(page, x, y) {
  const box = await page.locator("#canvas").boundingBox();
  await page.mouse.click(box.x + x, box.y + y);
}
async function selectShape(page, t) {
  await clickAt(page, t.x, t.y);
  await until(async () => (await st(page))?.selected?.shapeId === t.shapeId, `selection of ${t.shapeId}`);
}
async function editShape(page, t) {
  await selectShape(page, t);
  await clickAt(page, t.x, t.y);
  await page.waitForSelector(".ooxml-edit-box");
  await until(async () => (await st(page))?.editing, "an edit box");
}
async function editCell(page, r, c) {
  const run = await page.evaluate(async ([r, c]) => {
    const runs = await window.__demo.pres.collectSlideRuns(0, 960);
    const x = runs.find((u) => u.tableCell?.row === r && u.tableCell.column === c && u.text.trim());
    return x && { x: x.shapeX + x.inShapeX + x.w - 1, y: x.shapeY + x.inShapeY + x.h / 2 };
  }, [r, c]);
  assert.ok(run, `cell ${r}:${c}`);
  await clickAt(page, run.x, run.y);
  await page.waitForFunction(() => window.__demo.editor.state.editing?.cell);
  await page.waitForSelector(".ooxml-edit-box");
}

/** Read the live edit session: text per paragraph, selection, property sources. */
const session = (page) =>
  page.evaluate(() => {
    const s = window.__demo.editor["session"];
    if (!s) return null;
    const paras = s.body.paras.map((p) => ({ text: p.items.map((it) => (it.kind === "r" ? it.text : it.tag === "a:br" ? "\v" : it.text)).join(""), len: p.items.reduce((n, it) => n + (it.kind === "r" ? it.text.length : 1), 0), pPr: p.pPr, items: p.items.map((it) => ({ kind: it.kind, len: it.kind === "r" ? it.text.length : 1, rPr: it.rPr })) }));
    return { paras, sel: s.overlay.getSelection(), focus: document.activeElement?.classList.contains("ooxml-edit-box") ?? false };
  });

async function snapshot(s) {
  s.s0 = await session(s.page);
  s.st0 = await st(s.page);
  s.xfrm0 = await shapeXfrm(s);
  s.shapes0 = await shapeCount(s);
  s.fmt0 = s.s0 ? await s.page.evaluate(() => window.__demo.editor.formatState()) : null;
  s.cell0 = s.st0?.editing?.cell ?? null;
  s.slides0 = await s.page.evaluate(() => window.__demo.editor?.["parts"].length ?? 0);
}
/** Where the selected shape is on the slide (EMU, slide space): the editor's own selection box. */
async function shapeXfrm(s) {
  if (!s.target?.shapeId || !s.st0) return null;
  return s.page.evaluate((id) => {
    const sel = window.__demo.editor["selected"];
    return sel && sel.shapeId === id ? { x: sel.abs.x, y: sel.abs.y } : null;
  }, s.target.shapeId);
}
const shapeCount = (s) =>
  s.st0 === null ? 0 : s.page.evaluate(async () => {
    const e = window.__demo.editor;
    const xml = await e.partText(e["parts"][window.__demo.slide]);
    return (xml.match(/<p:cNvPr /g) ?? []).length;
  });

function ctx(file, prepare, mode = "") {
  return {
    async setup(env) {
      const page = await newPage(env, file, mode);
      const s = { env, page, file, target: null };
      await prepare(s);
      await settle(page);
      await snapshot(s);
      return s;
    },
    async teardown(s) {
      await s.page.close();
    },
  };
}

export const contexts = {
  /** The title of pptx-008, its text open for editing, caret at the end. */
  title: ctx(F008, async (s) => {
    s.target = await pickShape(s.page, 0, "title");
    await editShape(s.page, s.target);
  }),
  /** The text shape with the most runs on slide 1 of pptx-008, open for editing. */
  body: ctx(F008, async (s) => {
    s.target = await pickShape(s.page, 0, "body");
    await editShape(s.page, s.target);
  }),
  /** Japanese text (pptx-005), open for editing. */
  cjk: ctx(F005, async (s) => {
    s.target = await pickShape(s.page, 0, "title");
    await editShape(s.page, s.target);
  }),
  /** A shape inside a group (pptx-007), open for editing. */
  group: ctx(F007, async (s) => {
    s.target = await pickShape(s.page, 0, "body");
    await editShape(s.page, s.target);
  }),
  /** Table cell row 2, column 1 of pptx-003, open for editing. */
  cell: ctx(F003, async (s) => {
    await editCell(s.page, 1, 0);
  }),
  /** Table cell row 1, column 1 of pptx-020. */
  cell2: ctx(F020, async (s) => {
    await editCell(s.page, 0, 0);
  }),
};
/** Shape-level contexts: the shape selected (its frame), its text not open. */
export const shapeContexts = {
  "title-selected": ctx(F008, async (s) => {
    s.target = await pickShape(s.page, 0, "title");
    await selectShape(s.page, s.target);
  }),
  "body-selected": ctx(F008, async (s) => {
    s.target = await pickShape(s.page, 0, "body");
    await selectShape(s.page, s.target);
  }),
  "group-selected": ctx(F007, async (s) => {
    s.target = await pickShape(s.page, 0, "body");
    await selectShape(s.page, s.target);
  }),
  "cjk-selected": ctx(F005, async (s) => {
    s.target = await pickShape(s.page, 0, "title");
    await selectShape(s.page, s.target);
  }),
  /** A rectangle, an oval, a line and a picture the case adds first, left selected (the editor selects what it adds). */
  "rect-selected": ctx(F008, (s) => added(s, () => actions["ribbon-select"](s, "#addshape rect"))),
  "oval-selected": ctx(F007, (s) => added(s, () => actions["ribbon-select"](s, "#addshape ellipse"))),
  "line-selected": ctx(F008, (s) => added(s, () => actions["ribbon-select"](s, "#addshape line"))),
  "picture-selected": ctx(F005, (s) => added(s, async () => {
    s.shapes0 = await shapeCount(s);
    await actions["ribbon-file"](s, "#picture");
  })),
};
async function added(s, add) {
  s.st0 = await st(s.page);
  s.shapes0 = await shapeCount(s);
  await add();
  await until(async () => (await st(s.page))?.selected?.shapeId, "the new shape selected");
  s.target = { shapeId: (await st(s.page)).selected.shapeId };
}
/** Deck-level contexts: nothing selected. */
export const deckContexts = {
  deck: ctx(F008, async () => {}),
  "deck-cjk": ctx(F005, async () => {}),
  "deck-group": ctx(F007, async () => {}),
  "deck-table": ctx(F003, async () => {}),
  view: ctx(F008, async () => {}, "view"),
};
/** `@text` (a text box open), `@shape` (a shape selected), `@deck` (nothing selected, editing on). */
export const groups = { text: Object.keys(contexts), shape: Object.keys(shapeContexts), deck: Object.keys(deckContexts).filter((k) => k !== "view") };
Object.assign(contexts, shapeContexts, deckContexts);

const P = (s, arg) => {
  const [p, o] = arg.split(":").map(Number);
  const paras = s.s0?.paras ?? [{ len: 0 }];
  const pp = Math.min(p, paras.length - 1);
  return { p: pp, o: Math.min(o, paras[pp].len) };
};
const unquote = (arg) => JSON.parse(arg.startsWith('"') ? arg.replace(/\\v/g, "\\u000b") : JSON.stringify(arg));
async function setSel(s, a, b = a) {
  await s.page.evaluate(([a, b]) => window.__demo.editor["session"].overlay.setSelection(a, b), [a, b]);
  await snapshot(s);
}

// macOS keys. Chromium on Linux maps no editing command to ⌘ or ⌥, so a macOS row sends the key
// the way Chromium on macOS does: the key event plus the editing commands macOS binds to it, from
// Playwright's own table (playwright-core/lib/server/macEditingCommands.js, what Playwright sends on
// a Mac), and Blink's ⌘ table for B, I, U (EditingBehavior: Command takes Ctrl's place on macOS).
const MAC = createRequire(import.meta.url)(path.join(path.dirname(createRequire(import.meta.url).resolve("playwright-core/package.json")), "lib/server/macEditingCommands.js")).macEditingCommands;
const BLINK_MAC = { "Meta+KeyB": ["ToggleBold"], "Meta+KeyI": ["ToggleItalic"], "Meta+KeyU": ["ToggleUnderline"], "Meta+KeyY": ["Redo"] };
const VK = { Backspace: 8, Tab: 9, Enter: 13, Escape: 27, Space: 32, PageUp: 33, PageDown: 34, End: 35, Home: 36, ArrowLeft: 37, ArrowUp: 38, ArrowRight: 39, ArrowDown: 40, Delete: 46, Equal: 187, Minus: 189, BracketLeft: 219, BracketRight: 221 };
const MODS = { Alt: 1, Control: 2, Meta: 4, Shift: 8 };
async function pressMac(page, combo) {
  const parts = combo.split("+");
  const k = parts.pop();
  const mods = new Set(parts);
  const letter = /^[A-Z]$/.test(k), digit = /^[0-9]$/.test(k);
  const code = letter ? `Key${k}` : digit ? `Digit${k}` : k;
  const key = letter ? (mods.has("Shift") ? k : k.toLowerCase()) : digit ? k : k === "Space" ? " " : k === "BracketLeft" ? "[" : k === "BracketRight" ? "]" : k === "Equal" ? "=" : k;
  const vk = letter || digit ? k.charCodeAt(0) : VK[k];
  const shortcut = [...["Shift", "Control", "Alt", "Meta"].filter((m) => mods.has(m)), code].join("+");
  let commands = MAC[shortcut] ?? [];
  if (typeof commands === "string") commands = [commands];
  commands = [...commands.filter((x) => !x.startsWith("insert")).map((c) => c.slice(0, -1)), ...(BLINK_MAC[shortcut] ?? [])];
  const modifiers = [...mods].reduce((n, m) => n | MODS[m], 0);
  const text = !modifiers || modifiers === MODS.Shift ? (key.length === 1 ? key : k === "Enter" ? "\r" : undefined) : undefined;
  const cdp = (page.cdp ??= await page.context().newCDPSession(page));
  await cdp.send("Input.dispatchKeyEvent", { type: text ? "keyDown" : "rawKeyDown", modifiers, windowsVirtualKeyCode: vk, code, key, text, unmodifiedText: text, commands });
  await cdp.send("Input.dispatchKeyEvent", { type: "keyUp", modifiers, windowsVirtualKeyCode: vk, code, key });
}

export const actions = {
  /** A macOS key (⌘ is Meta, ⌥ is Alt), as Chromium on macOS sends it. */
  async "press-mac"(s, arg) {
    for (const k of arg.split(/\s+/)) await pressMac(s.page, k);
    await settle(s.page);
  },
  async "press-save-mac"(s, arg) {
    const dl = s.page.waitForEvent("download", { timeout: 10_000 }).then((d) => d, () => null);
    await pressMac(s.page, arg);
    s.download = await dl;
  },
  async press(s, arg) {
    for (const k of arg.split(/\s+/)) await s.page.keyboard.press(k);
    await settle(s.page);
  },
  async type(s, arg) {
    await s.page.keyboard.type(unquote(arg));
    await settle(s.page);
  },
  async caret(s, arg) {
    if (arg === "end") {
      const last = s.s0.paras.length - 1;
      return setSel(s, { p: last, o: s.s0.paras[last].len });
    }
    await setSel(s, P(s, arg));
  },
  async select(s, arg) {
    if (arg === "all-text") {
      const last = s.s0.paras.length - 1;
      return setSel(s, { p: 0, o: 0 }, { p: last, o: s.s0.paras[last].len });
    }
    const [a, b] = arg.split("-").map((x) => P(s, x));
    await setSel(s, a, b);
  },
  async ribbon(s, arg) {
    const { rb } = await import("./ribbon.mjs");
    await rb(s.page).click(arg);
    await settle(s.page);
  },
  async "ribbon-select"(s, arg) {
    const [sel, value] = arg.split(/\s+/);
    const { rb } = await import("./ribbon.mjs");
    await rb(s.page).selectOption(sel, value);
    await settle(s.page);
  },
  async edit(s) {
    await s.page.keyboard.press("Enter");
    await s.page.waitForSelector(".ooxml-edit-box");
    await settle(s.page);
    await snapshot(s);
  },
  async escape(s) {
    await s.page.keyboard.press("Escape");
    await settle(s.page);
  },
  async "select-shape"(s) {
    await selectShape(s.page, s.target);
    await snapshot(s);
  },
  /** Press a save shortcut and wait for the file it downloads. */
  async "press-save"(s, arg) {
    const dl = s.page.waitForEvent("download", { timeout: 10_000 }).then((d) => d, () => null);
    await s.page.keyboard.press(arg);
    s.download = await dl;
  },
  async "ribbon-save"(s, arg) {
    const { rb } = await import("./ribbon.mjs");
    const dl = s.page.waitForEvent("download", { timeout: 10_000 }).then((d) => d, () => null);
    await rb(s.page).click(arg);
    s.download = await dl;
  },
  /** Pick a colour in a colour input, as the picker does (input, then change). */
  async "ribbon-color"(s, arg) {
    const [sel, value] = arg.split(/\s+/);
    const { reveal } = await import("./ribbon.mjs");
    await reveal(s.page, sel);
    await s.page.evaluate(([q, v]) => {
      const el = document.querySelector(q);
      el.value = v;
      el.dispatchEvent(new Event("input", { bubbles: true }));
      el.dispatchEvent(new Event("change", { bubbles: true }));
    }, [sel, value]);
    await settle(s.page);
  },
  /** A 2x2 PNG through the file input. */
  async "ribbon-file"(s, arg) {
    const { reveal } = await import("./ribbon.mjs");
    await reveal(s.page, arg);
    const png = path.join(s.env.OUT, "case-picture.png");
    if (!fs.existsSync(png)) fs.writeFileSync(png, Buffer.from(PNG, "base64"));
    await s.page.setInputFiles(arg, png);
    await until(async () => (await shapeCount(s)) > s.shapes0, "the picture");
    await settle(s.page);
  },
  /** A ribbon button that asks for text in a prompt: answer it. */
  async "ribbon-alt"(s, arg) {
    const m = /^(\S+)\s+(.*)$/.exec(arg);
    s.page.removeAllListeners("dialog");
    s.page.on("dialog", (d) => void d.accept(unquote(m[2])));
    const { rb } = await import("./ribbon.mjs");
    await rb(s.page).click(m[1]);
    await settle(s.page);
  },
  /** Show slide N, the focus on the slide (not in the ribbon), as after a click on its thumbnail. */
  async goto(s, arg) {
    const i = +arg;
    // A slide action shows its new slide a moment later, which can land after this goTo: try again then.
    for (let k = 0; k < 5; k++) {
      await s.page.evaluate((i) => window.__demo.goTo(i).then(() => document.activeElement?.blur()), i);
      await settle(s.page);
      // The slide buttons the Page Up / Page Down keys press follow the slide list.
      const ok = await s.page.waitForFunction((i) => {
        const n = window.__demo.editor["parts"].length;
        return window.__demo.slide === i && document.querySelector("#next").disabled === (i >= n - 1) && document.querySelector("#prev").disabled === (i === 0);
      }, i, { timeout: 3000 }).then(() => true, () => false);
      if (ok) return;
    }
    throw new Error(`slide ${i} was not shown`);
  },
  /** Wait until a text box is open with the focus in it (after Text Box, or Enter on a shape). */
  async "wait-box"(s) {
    await s.page.waitForFunction(() => document.activeElement?.classList.contains("ooxml-edit-box"));
  },
  /** Wait until the arrow-key nudges are written (the editor writes a burst once, after a pause). */
  async "wait-write"(s) {
    await s.page.waitForFunction(() => {
      const sel = window.__demo.editor["selected"];
      return !sel || (!sel.timer && !sel.pending);
    });
    await settle(s.page);
  },
  /** Wait until a shape is selected again (after a duplicate, a paste, an undo). */
  async "wait-selected"(s) {
    await until(async () => (await st(s.page))?.selected, "a selected shape", 5000);
    await settle(s.page);
  },
  /** Wait until a Tab to the next table cell has finished opening it. */
  async "wait-cell"(s) {
    await s.page.waitForFunction(() => !window.__demo.editor["switchFrom"] && !window.__demo.editor["typeAhead"] && document.activeElement?.classList.contains("ooxml-edit-box"));
    await settle(s.page);
  },
  /** Give the focus to an element (a thumbnail, a button), as a click or Tab would. */
  async focus(s, arg) {
    await s.page.focus(arg);
  },
  async wait(s) {
    await settle(s.page);
  },
};

const now = (s) => session(s.page);
const joined = (x) => x.paras.map((p) => p.text).join("\n");
const total = (x) => x.paras.reduce((n, p) => n + p.len, 0);
const ord = (sel) => (sel.a.p < sel.b.p || (sel.a.p === sel.b.p && sel.a.o <= sel.b.o) ? sel : { a: sel.b, b: sel.a });
const attr = (src, k) => new RegExp(`^<[\\w:]+[^>]*\\s${k}="([^"]*)"`).exec(src || "")?.[1] ?? null;
const where = (arg) => {
  const m = /^(.*?)\s+at\s+(\d+)(?::(\d+))?$/.exec(arg);
  return m ? { what: m[1], p: +m[2], o: m[3] === undefined ? 1 : +m[3] } : { what: arg, p: 0, o: 1 };
};
function runAt(x, p, o) {
  let n = 0;
  for (const it of x.paras[p].items) {
    if (it.kind === "r" && o > n && o <= n + it.len) return it;
    n += it.len;
  }
  return x.paras[p].items.find((it) => it.kind === "r");
}
const yes = (arg) => arg === "yes";

const PNG = "iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAIAAAD91JpzAAAAEElEQVR4nGM4oaEBRAwQCgAhLgRhHuBtwgAAAABJRU5ErkJggg==";
/** The selected shape's element in the slide XML, from its p:cNvPr to its end tag. */
async function shapeXml(s) {
  const id = s.target?.shapeId;
  return s.page.evaluate(async (id) => {
    const e = window.__demo.editor;
    const xml = await e.partText(e["parts"][window.__demo.slide]);
    const i = xml.indexOf(`<p:cNvPr id="${id}"`);
    const start = Math.max(xml.lastIndexOf("<p:sp>", i), xml.lastIndexOf("<p:sp ", i), xml.lastIndexOf("<p:pic>", i), xml.lastIndexOf("<p:cxnSp>", i), xml.lastIndexOf("<p:grpSp>", i));
    const end = xml.slice(i).search(/<\/p:(sp|pic|cxnSp)>/);
    return xml.slice(start, i + end + 9);
  }, id);
}
const topIds = (s) =>
  s.page.evaluate(async () => {
    const e = window.__demo.editor;
    const xml = await e.partText(e["parts"][window.__demo.slide]);
    return [...xml.matchAll(/<p:cNvPr id="(\d+)"/g)].map((m) => m[1]).slice(1);
  });

export const expects = {
  async "shape-has"(s, arg) {
    const x = await shapeXml(s);
    assert.ok(x.includes(unquote(arg)), x.slice(0, 600));
  },
  /** The selected shape is the last (drawn on top) on the slide. */
  async "z-last"(s) {
    const ids = await topIds(s);
    assert.equal(ids.at(-1), s.target.shapeId, ids.join(","));
  },
  async "z-first"(s) {
    const ids = await topIds(s);
    assert.equal(ids[0], s.target.shapeId, ids.join(","));
  },
  async pressed(s, arg) {
    const [q, v] = arg.split(/\s+/);
    assert.equal(await s.page.getAttribute(q, "aria-pressed"), v);
  },
  async "run-child"(s, arg) {
    const w = where(arg), x = await now(s);
    const r = runAt(x, Math.min(w.p, x.paras.length - 1), w.o);
    assert.ok(r?.rPr.includes(`<${w.what}`), r?.rPr);
  },
  async text(s, arg) {
    assert.equal(joined(await now(s)), unquote(arg));
  },
  async contains(s, arg) {
    const t = joined(await now(s));
    assert.ok(t.includes(unquote(arg)), JSON.stringify(t));
  },
  async "len+"(s, arg) {
    assert.equal(total(await now(s)) - total(s.s0), +arg);
  },
  async "paras+"(s, arg) {
    assert.equal((await now(s)).paras.length - s.s0.paras.length, +arg);
  },
  async caret(s, arg) {
    const x = await now(s);
    assert.deepEqual(x.sel.b, P(s, arg));
    assert.deepEqual(x.sel.a, x.sel.b, "no selection");
  },
  async "caret-o"(s, arg) {
    const x = await now(s);
    const want = arg === "end" ? x.paras[x.sel.b.p].len : arg === "start" ? 0 : +arg;
    assert.equal(x.sel.b.o, want, JSON.stringify(x.sel));
  },
  async "caret-p"(s, arg) {
    const x = await now(s);
    assert.equal(x.sel.b.p, arg === "last" ? x.paras.length - 1 : +arg, JSON.stringify(x.sel));
  },
  async "caret-moved"(s, arg) {
    const a = s.s0.sel.b, b = (await now(s)).sel.b;
    const d = b.p - a.p || b.o - a.o;
    if (arg === "none") assert.equal(d, 0);
    else if (arg === "left" || arg === "up") assert.ok(d < 0, `${JSON.stringify(a)} -> ${JSON.stringify(b)}`);
    else assert.ok(d > 0, `${JSON.stringify(a)} -> ${JSON.stringify(b)}`);
  },
  async "sel-len"(s, arg) {
    const { a, b } = ord((await now(s)).sel);
    assert.equal(a.p, b.p, "one paragraph");
    assert.equal(b.o - a.o, +arg);
  },
  async "sel-empty"(s) {
    const { a, b } = (await now(s)).sel;
    assert.deepEqual(a, b);
  },
  async "run-attr"(s, arg) {
    const w = where(arg), x = await now(s);
    const r = runAt(x, Math.min(w.p, x.paras.length - 1), w.o);
    const ab = /^(\w+) absent$/.exec(w.what);
    if (ab) return assert.equal(attr(r?.rPr, ab[1]), null, r?.rPr);
    const [k, v] = w.what.split("=");
    assert.equal(attr(r?.rPr, k), v, r?.rPr);
  },
  async "para-attr"(s, arg) {
    const w = where(arg), x = await now(s);
    const [k, v] = w.what.split("=");
    assert.equal(attr(x.paras[w.p].pPr, k), v, x.paras[w.p].pPr);
  },
  async "para-child"(s, arg) {
    const w = where(arg), x = await now(s);
    assert.ok(x.paras[w.p].pPr.includes(`<${w.what}`), x.paras[w.p].pPr);
  },
  // Opening or closing a text box finishes a moment after the key: wait (3 s at most) for the state.
  async editing(s, arg) {
    const got = await until(async () => (!!(await st(s.page))?.editing === yes(arg) ? "ok" : null), "editing", 3000).catch(() => "no");
    assert.equal(got, "ok", `editing should be ${arg}`);
  },
  async selected(s, arg) {
    const got = await until(async () => (!!(await st(s.page))?.selected === yes(arg) ? "ok" : null), "selected", 3000).catch(() => "no");
    assert.equal(got, "ok", `selected should be ${arg}`);
  },
  async slide(s, arg) {
    assert.equal(await s.page.evaluate(() => window.__demo.slide), +arg);
  },
  async "slides+"(s, arg) {
    const parts = await s.page.evaluate(() => window.__demo.editor["parts"].length);
    assert.equal(parts - s.slides0, +arg);
  },
  async edited(s, arg) {
    assert.equal(((await st(s.page))?.editedParts.length ?? 0) > 0, yes(arg));
  },
  async undoable(s, arg) {
    assert.equal(!!(await st(s.page))?.canUndo, yes(arg));
  },
  async redoable(s, arg) {
    assert.equal(!!(await st(s.page))?.canRedo, yes(arg));
  },
  async "shape-moved"(s, arg) {
    const [dx, dy] = arg.split(/\s+/).map(Number);
    // After a write the editor selects the shape again: wait for that selection.
    const a = s.xfrm0, b = await until(() => shapeXfrm(s), "the shape selected again", 5000).catch(() => null);
    assert.ok(a && b, "the shape has an a:off");
    assert.deepEqual([b.x - a.x, b.y - a.y], [dx, dy]);
  },
  async "shapes+"(s, arg) {
    assert.equal((await shapeCount(s)) - s.shapes0, +arg);
  },
  async notice(s, arg) {
    assert.equal(!!(await st(s.page))?.notice, yes(arg));
  },
  async "focus-in-box"(s, arg) {
    assert.equal((await now(s))?.focus ?? false, yes(arg));
  },
  async "len-max"(s, arg) {
    const d = total(await now(s)) - total(s.s0);
    assert.ok(d <= +arg, `changed by ${d}`);
  },
  async "sel-len-min"(s, arg) {
    const { a, b } = ord((await now(s)).sel);
    assert.ok(a.p !== b.p || b.o - a.o >= +arg, JSON.stringify({ a, b }));
  },
  async "sel-all"(s) {
    const x = await now(s), { a, b } = ord(x.sel), last = x.paras.length - 1;
    assert.deepEqual([a, b], [{ p: 0, o: 0 }, { p: last, o: x.paras[last].len }]);
  },
  async "clipboard-len"(s, arg) {
    const t = await s.page.evaluate(() => navigator.clipboard.readText());
    assert.equal([...t].length, +arg, JSON.stringify(t));
  },
  /** The format the toolbar shows for the selection (editor.formatState) flipped. */
  async "run-toggled"(s, arg) {
    const k = arg.split(/\s+/)[0];
    const after = await s.page.evaluate(() => window.__demo.editor.formatState());
    assert.equal(after[k], !s.fmt0[k], `${k}: ${s.fmt0[k]} -> ${after[k]}`);
  },
  async focused(s, arg) {
    assert.ok(await s.page.evaluate((q) => document.activeElement?.matches(q) ?? false, arg), `focus on ${arg}`);
  },
  async downloaded(s, arg) {
    assert.equal(!!s.download, yes(arg));
  },
  /** 1: the edit box went to another cell; 0: it is back in the first cell. */
  async "cell-moved"(s, arg) {
    // Tab opens the next cell a moment later: wait (3 s at most) for the cell the row expects.
    const moved = (c) => c.r !== s.cell0.r || c.c !== s.cell0.c;
    assert.ok(s.cell0, "a cell is edited");
    const c = await until(async () => {
      const x = (await st(s.page))?.editing?.cell;
      return x && moved(x) === (arg === "1") ? x : null;
    }, "the cell", 3000).catch(() => null);
    assert.ok(c, `the edit box should ${arg === "1" ? "move to another cell" : "be back in the first cell"}`);
  },
  async "shape-moved-any"(s) {
    const b = await shapeXfrm(s);
    assert.ok(s.xfrm0 && b && (b.x !== s.xfrm0.x || b.y !== s.xfrm0.y), JSON.stringify({ from: s.xfrm0, to: b }));
  },
  async "no-errors"(s) {
    assert.deepEqual(s.page.errors, []);
  },
  /** Close the box, save through the ribbon, run the round-trip harness with the editor's declarations. */
  async "saved-lossless"(s) {
    const { checkRoundtrip, parseEdit } = await import("../../../packages/roundtrip-harness/dist/src/check.js");
    const { rb } = await import("./ribbon.mjs");
    const page = s.page;
    if ((await st(page))?.editing) await page.keyboard.press("Escape");
    await settle(page);
    const declared = await page.evaluate(() => window.__demo.editor.declaredEdits());
    const parts = await page.evaluate(() => window.__demo.editor.declaredParts?.() ?? { added: [], removed: [] });
    const [dl] = await Promise.all([page.waitForEvent("download"), rb(page).click("#save")]);
    const out = path.join(s.env.OUT, `case-${Date.now()}-${Math.random().toString(36).slice(2, 7)}.pptx`);
    await dl.saveAs(out);
    const rows = await checkRoundtrip(new Uint8Array(fs.readFileSync(s.file)), new Uint8Array(fs.readFileSync(out)), { edits: declared.map(parseEdit), added: parts.added, removed: parts.removed, pasted: parts.pasted, copies: parts.copies, reopen: false, scratch: s.env.OUT });
    fs.rmSync(out, { force: true });
    const fails = rows.filter((r) => r.status === "FAIL");
    assert.deepEqual(fails, [], fails.map((f) => `${f.id}: ${f.detail}`).join("\n"));
  },
};
