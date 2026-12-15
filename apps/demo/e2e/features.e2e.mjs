// f1 e2e: text format, basic shapes, pictures, speaker notes, slides (add,
// duplicate, delete, move by dragging a thumbnail), copy / cut / paste of shapes
// and slides within and between decks. Every save goes through the round-trip
// harness with the editor's own declarations (L1-L13).
//
//   npm run build && node --test --test-concurrency=1 apps/demo/e2e/features.e2e.mjs
// Public decks: the repo fixtures and, when OOXML_POI_SLIDESHOW is set (Apache POI test-data/slideshow),
// POI decks with notes and sections. Private decks: $OOXML_PRIVATE_CORPUS (outside git).
// F1_ONLY=format,shapes,… runs only those features.
import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import zlib from "node:zlib";
import { openPackage } from "@ooxml-editor/opc-patch";
import { FIX, PRIVATE, privateDecks, useE2E, openDeck, shapes, titleShape, canvasBox, editorState, partText, saveAndCheck, assertHarness, until } from "./helpers.mjs";
import { rb } from "./ribbon.mjs";

const ctx = useE2E("f1-features");
const POI = process.env.OOXML_POI_SLIDESHOW;
const poi = (f) => (POI && fs.existsSync(path.join(POI, f)) ? [path.join(POI, f)] : []);
const PUBLIC = [path.join(FIX, "pptx-007-group-connectors.pptx"), path.join(FIX, "pptx-008-placeholders.pptx"), path.join(FIX, "pptx-005-japanese-text.pptx"), ...poi("SampleShow.pptx"), ...poi("51187.pptx"), ...poi("bug65551.pptx")];
const DECKS = [...PUBLIC, ...privateDecks().map((f) => path.join(PRIVATE, f))];
const NOTES = [...poi("SampleShow.pptx"), ...poi("51187.pptx"), ...poi("bug65551.pptx"), ...privateDecks().filter((f) => /dji|beany|reinvent/.test(f)).map((f) => path.join(PRIVATE, f))];
const ONLY = process.env.F1_ONLY ? new Set(process.env.F1_ONLY.split(",")) : null;
const want = (f) => !ONLY || ONLY.has(f);
const label = (file) => path.basename(file).replace(/\.pptx$/, "").replace(/[^\w-]/g, "_").slice(0, 40);
const priv = (file) => file.startsWith(PRIVATE);

async function newPage(file) {
  const page = await ctx.browser.newPage({ viewport: { width: 1400, height: 900 } });
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  page.on("dialog", (d) => void d.accept(page.altText ?? ""));
  page.errors = errors;
  await openDeck(ctx, page, file);
  await page.bringToFront();
  return page;
}

/** A small PNG (w x h, one colour), written by hand: no image library in the test. */
function png(w, h, rgb = [220, 40, 40]) {
  const crc = (buf) => {
    let c = ~0;
    for (const b of buf) {
      c ^= b;
      for (let k = 0; k < 8; k++) c = c & 1 ? (c >>> 1) ^ 0xedb88320 : c >>> 1;
    }
    return ~c >>> 0;
  };
  const chunk = (type, data) => {
    const len = Buffer.alloc(4);
    len.writeUInt32BE(data.length);
    const td = Buffer.concat([Buffer.from(type), data]);
    const c = Buffer.alloc(4);
    c.writeUInt32BE(crc(td));
    return Buffer.concat([len, td, c]);
  };
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(w, 0);
  ihdr.writeUInt32BE(h, 4);
  ihdr[8] = 8;
  ihdr[9] = 2;
  const raw = Buffer.alloc((w * 3 + 1) * h);
  for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) raw.set(rgb, y * (w * 3 + 1) + 1 + x * 3);
  return Buffer.concat([Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]), chunk("IHDR", ihdr), chunk("IDAT", zlib.deflateSync(raw)), chunk("IEND", Buffer.alloc(0))]);
}
const PNG = path.join(ctx.OUT, "f1-picture.png");
fs.writeFileSync(PNG, png(64, 48));

const ed = (page, fn, ...args) => page.evaluate(([f, a]) => window.__demo.editor[f](...a), [fn, args]);
const seq = async (page) => (await editorState(page)).seq;
/** Wait until the editor wrote something after `s`, and has settled. */
async function settle(page, s) {
  await until(async () => (await seq(page)) > s, { what: "an editor change" });
  // ... and has stopped changing (an action emits several times: write, redraw, reselect).
  for (let last = -1, now = await seq(page); now !== last; last = now, await page.waitForTimeout(250), now = await seq(page));
  await page.evaluate(() => window.__demo.editor.partText("ppt/presentation.xml"));
}

async function selectId(page, id) {
  await page.evaluate(async (id) => {
    const ed = window.__demo.editor;
    await ed["reselect"](id);
  }, id);
  await until(async () => (await editorState(page)).selected?.shapeId === id, { what: `selection of ${id}` });
}

async function check(page, file, name) {
  const { rules, declared, parts } = await saveAndCheck(ctx, page, file, `${label(file)}-${name}`);
  assertHarness(rules);
  return { rules, declared, parts };
}

async function slideXml(page, i = 0) {
  return page.evaluate(async (i) => {
    const e = window.__demo.editor;
    return e.partText(e["parts"][i]);
  }, i);
}

// ---------- 1. text format ----------

for (const file of DECKS) {
  test(`format: bold box, then size, colour, align, bullets, spacing and Ctrl+B on a selection with Chinese typed (${priv(file) ? "private" : path.basename(file)})`, { skip: !want("format") }, async () => {
    const page = await newPage(file);
    const t = await titleShape(page);
    if (!t) return void (await page.close());
    const box = await canvasBox(page);
    const x = box.x + t.run.x + Math.min(8, t.run.w / 2), y = box.y + t.run.y + t.run.h / 2;
    await page.mouse.click(x, y);
    await until(async () => (await editorState(page)).selected?.shapeId === t.shapeId, { what: "selection" });
    // Whole box: bold.
    const was = (await page.evaluate(() => window.__demo.editor.formatState())).b;
    let s = await seq(page);
    await rb(page).click("#bold");
    await settle(page, s);
    await until(async () => (await editorState(page)).selected?.shapeId === t.shapeId, { what: "reselected after bold" });
    assert.equal((await page.evaluate(() => window.__demo.editor.formatState())).b, !was);
    // Into the text: Chinese at the end, select it, Ctrl+B off, size, colour.
    await page.mouse.click(x, y);
    await page.waitForSelector(".ooxml-edit-box");
    await page.keyboard.press("Control+End");
    const cdp = await page.context().newCDPSession(page);
    await cdp.send("Input.imeSetComposition", { text: "zhong", selectionStart: 5, selectionEnd: 5 });
    await cdp.send("Input.insertText", { text: "中文" });
    await until(async () => (await slideXml(page)).includes("中文"), { what: "中文 typed" });
    await page.keyboard.press("Shift+ArrowLeft");
    await page.keyboard.press("Shift+ArrowLeft");
    s = await seq(page);
    await page.keyboard.press("Control+b");
    await settle(page, s);
    s = await seq(page);
    await rb(page).selectOption("#fontsize", "32");
    await settle(page, s);
    s = await seq(page);
    await page.evaluate(() => window.__demo.editor.format({ kind: "color", rgb: "C00000" }));
    await settle(page, s);
    s = await seq(page);
    await rb(page).click("#align-ctr");
    await settle(page, s);
    for (const [sel, v] of [["#bullets", "char"], ["#spacing", "150"]]) {
      s = await seq(page);
      await rb(page).selectOption(sel, v);
      await settle(page, s);
    }
    const xml = await slideXml(page);
    assert.match(xml, /sz="3200"/);
    assert.match(xml, /<a:srgbClr val="C00000"\/>/);
    assert.match(xml, /algn="ctr"/);
    assert.match(xml, /<a:buChar char=/);
    assert.match(xml, /<a:spcPct val="150000"\/>/);
    // Undo the spacing, redo it.
    const before = xml;
    await page.keyboard.press("Control+z");
    await until(async () => (await slideXml(page)) !== before, { what: "undo" });
    assert.doesNotMatch(await slideXml(page), /spcPct val="150000"/);
    await page.keyboard.press("Control+Shift+z");
    await until(async () => (await slideXml(page)) === before, { what: "redo" });
    await page.keyboard.press("Escape");
    await check(page, file, "format");
    assert.deepEqual(page.errors, []);
    await page.close();
  });
}

// ---------- 2. basic shapes, z-order, duplicate, colours ----------

for (const file of DECKS) {
  test(`shapes: rectangle, rounded, ellipse, line, arrow; fill, outline, back, duplicate (${priv(file) ? "private" : path.basename(file)})`, { skip: !want("shapes") }, async () => {
    const page = await newPage(file);
    for (const kind of ["rect", "roundRect", "ellipse", "line", "arrow"]) {
      const s = await seq(page);
      await rb(page).selectOption("#addshape", kind);
      await settle(page, s);
      await until(async () => (await editorState(page)).selected, { what: `${kind} selected` });
    }
    const xml0 = await slideXml(page);
    for (const g of ['prst="rect"', 'prst="roundRect"', 'prst="ellipse"', 'prst="line"', 'prst="straightConnector1"', '<a:tailEnd type="triangle"/>']) assert.ok(xml0.includes(g), g);
    // The arrow is selected: outline colour; then the ellipse: fill, to back, duplicate.
    let s = await seq(page);
    await page.evaluate(() => window.__demo.editor.setColor("line", "#00B050"));
    await settle(page, s);
    const ids = [...xml0.matchAll(/<p:cNvPr id="(\d+)" name="Oval/g)].map((m) => m[1]);
    await selectId(page, ids[0]);
    s = await seq(page);
    await page.evaluate(() => window.__demo.editor.setColor("fill", "#FFC000"));
    await settle(page, s);
    await until(async () => (await editorState(page)).selected?.shapeId === ids[0], { what: "reselected after fill" });
    s = await seq(page);
    await rb(page).click("#back");
    await settle(page, s);
    await until(async () => (await editorState(page)).selected?.shapeId === ids[0], { what: "reselected after back" });
    s = await seq(page);
    await rb(page).click("#dup");
    await settle(page, s);
    const xml = await slideXml(page);
    assert.ok(xml.includes('<a:srgbClr val="FFC000"/>') && xml.includes('<a:srgbClr val="00B050"/>'));
    assert.equal([...xml.matchAll(/name="Oval/g)].length, 2);
    // Arrow keys move the duplicate (one undo step).
    await page.keyboard.press("ArrowRight");
    await page.waitForTimeout(500);
    await check(page, file, "shapes");
    assert.deepEqual(page.errors, []);
    await page.close();
  });
}

test("shapes: undo of every shape action brings the slide back byte for byte", { skip: !want("shapes") }, async () => {
  const file = PUBLIC[0];
  const page = await newPage(file);
  const orig = await slideXml(page);
  let s = await seq(page);
  await rb(page).selectOption("#addshape", "rect");
  await settle(page, s);
  s = await seq(page);
  await rb(page).click("#dup");
  await settle(page, s);
  s = await seq(page);
  await rb(page).click("#back");
  await settle(page, s);
  for (let i = 0; i < 20 && (await editorState(page)).canUndo; i++) {
    s = await seq(page);
    await rb(page).click("#undo");
    await settle(page, s);
  }
  assert.equal(await slideXml(page), orig);
  assert.deepEqual((await editorState(page)).editedParts, []);
  await page.close();
});

// ---------- 3. pictures ----------

for (const file of DECKS) {
  test(`picture: insert from the file picker and by paste, alt text, move, resize (${priv(file) ? "private" : path.basename(file)})`, { skip: !want("picture") }, async () => {
    const page = await newPage(file);
    let s = await seq(page);
    await page.setInputFiles("#picture", PNG);
    await settle(page, s);
    const id = (await editorState(page)).selected?.shapeId;
    assert.ok(id, "the picture is selected");
    page.altText = "红色方块 red square";
    s = await seq(page);
    await rb(page).click("#alt");
    await settle(page, s);
    assert.match(await slideXml(page), /descr="红色方块 red square"/);
    // Move by arrows and resize by a handle.
    await page.keyboard.press("ArrowDown");
    await page.waitForTimeout(500);
    const h = await page.locator('.ooxml-handle[data-handle="se"]').boundingBox();
    if (h) {
      await page.mouse.move(h.x + h.width / 2, h.y + h.height / 2);
      await page.mouse.down();
      await page.mouse.move(h.x + 40, h.y + 30, { steps: 6 });
      await page.mouse.up();
      await page.waitForTimeout(400);
    }
    // Paste a picture from the system clipboard (a paste event carrying the file).
    s = await seq(page);
    await page.evaluate(async (b64) => {
      const bytes = Uint8Array.from(atob(b64), (c) => c.charCodeAt(0));
      const dt = new DataTransfer();
      dt.items.add(new File([bytes], "p.png", { type: "image/png" }));
      document.body.dispatchEvent(new ClipboardEvent("paste", { clipboardData: dt, bubbles: true }));
    }, png(30, 30, [40, 40, 220]).toString("base64"));
    await settle(page, s);
    const { parts } = await check(page, file, "picture");
    assert.equal(parts.added.filter((p) => p.startsWith("ppt/media/")).length, 2);
    assert.deepEqual(page.errors, []);
    await page.close();
  });
}

// ---------- 4. speaker notes ----------

for (const file of NOTES) {
  test(`notes: type English and Chinese in the speaker notes, undo, redo (${priv(file) ? "private" : path.basename(file)})`, { skip: !want("notes") }, async () => {
    const page = await newPage(file);
    // The first slide with a notes page.
    const at = await page.evaluate(async () => {
      const e = window.__demo.editor;
      for (let i = 0; i < e["parts"].length; i++) {
        await window.__demo.goTo(i);
        await e.showNotes();
        if (document.querySelector("#notes").dataset.part) return i;
      }
      return -1;
    });
    assert.ok(at >= 0);
    const part = await page.evaluate(() => document.querySelector("#notes").dataset.part);
    const orig = await partText(page, part);
    await page.click("#notes .ooxml-notes-text");
    await page.waitForSelector("#notes .ooxml-edit-box");
    await page.keyboard.press("Control+End");
    await page.keyboard.type(" note f1");
    const cdp = await page.context().newCDPSession(page);
    await cdp.send("Input.imeSetComposition", { text: "bei zhu", selectionStart: 7, selectionEnd: 7 });
    assert.ok(!(await partText(page, part)).includes("备注"));
    await cdp.send("Input.insertText", { text: "备注" });
    await until(async () => (await partText(page, part)).includes("备注"), { what: "备注" });
    const typed = await partText(page, part);
    await page.keyboard.press("Control+z");
    await until(async () => !(await partText(page, part)).includes("备注"), { what: "undo" });
    await page.keyboard.press("Control+Shift+z");
    await until(async () => (await partText(page, part)) === typed, { what: "redo" });
    await page.keyboard.press("Escape");
    await until(async () => !(await editorState(page)).editing, { what: "box closed" });
    await until(async () => /note f1备注/.test(await page.locator("#notes").innerText()), { what: "notes panel shows the text" });
    assert.notEqual(typed, orig);
    const { declared } = await check(page, file, "notes");
    assert.ok(declared.some((d) => d.startsWith(part)), declared.join(" "));
    assert.deepEqual(page.errors, []);
    await page.close();
  });
}

// ---------- 5. slides ----------

for (const file of DECKS) {
  test(`slides: add from a layout and type in it, duplicate, drag a thumbnail, delete (${priv(file) ? "private" : path.basename(file)})`, { skip: !want("slides") }, async () => {
    const page = await newPage(file);
    const n0 = await page.evaluate(() => window.__demo.pres.slideCount);
    let s = await seq(page);
    await rb(page).click("#addslide");
    await settle(page, s);
    await until(async () => (await page.evaluate(() => window.__demo.pres.slideCount)) === n0 + 1, { what: "slide added" });
    // Type into the new slide's title placeholder, when the layout has one.
    const t = await titleShape(page, await page.evaluate(() => window.__demo.slide)).catch(() => null);
    const sh = (await shapes(page, await page.evaluate(() => window.__demo.slide)))[0];
    if (sh) {
      const box = await canvasBox(page);
      await page.mouse.click(box.x + sh.x + sh.w / 2, box.y + sh.y + sh.h / 2);
      await page.waitForSelector(".ooxml-selection", { timeout: 3000 }).catch(() => {});
      if ((await editorState(page)).selected) {
        await page.keyboard.press("Enter");
        await page.waitForSelector(".ooxml-edit-box");
        await page.keyboard.type("New slide ");
        const cdp = await page.context().newCDPSession(page);
        await cdp.send("Input.insertText", { text: "新的" });
        await page.keyboard.press("Escape");
      }
    }
    void t;
    s = await seq(page);
    await page.evaluate(() => window.__demo.goTo(0));
    await rb(page).click("#dupslide");
    await settle(page, s);
    // Drag the last thumbnail onto the first.
    const n = await page.evaluate(() => window.__demo.pres.slideCount);
    assert.equal(n, n0 + 2);
    s = await seq(page);
    await until(async () => (await page.locator("#rail .thumb").count()) === n, { what: "rail" });
    await page.locator(`#rail .thumb >> nth=${n - 1}`).dragTo(page.locator("#rail .thumb >> nth=0"));
    await settle(page, s);
    // Delete the duplicate (now slide 3; by its thumbnail and the Delete key) when the deck allows it.
    s = await seq(page);
    await page.locator("#rail .thumb >> nth=2").focus();
    await page.keyboard.press("Delete");
    await settle(page, s);
    const st = await editorState(page);
    const n2 = await page.evaluate(() => window.__demo.pres.slideCount);
    assert.ok(n2 === n - 1 || /can't be deleted/.test(st.notice ?? ""), `${n2} ${st.notice}`);
    const { declared } = await check(page, file, "slides");
    assert.ok(declared.some((d) => d.startsWith("ppt/presentation.xml#p:")), declared.join(" "));
    assert.deepEqual(page.errors, []);
    await page.close();
  });
}

test("slides: every slide action undone brings the package back (no part edited, added or removed)", { skip: !want("slides") }, async () => {
  const file = PUBLIC.find((f) => /SampleShow|bug65551/.test(f)) ?? PUBLIC[1];
  const page = await newPage(file);
  for (const act of [() => rb(page).click("#addslide"), () => rb(page).click("#dupslide"), () => ed(page, "moveSlide", 0, 1), () => ed(page, "deleteSlide", 0)]) {
    const s = await seq(page);
    await act();
    await settle(page, s);
  }
  for (let i = 0; i < 20 && (await editorState(page)).canUndo; i++) {
    const s = await seq(page);
    await rb(page).click("#undo");
    await settle(page, s);
  }
  assert.deepEqual(await page.evaluate(() => window.__demo.editor.declaredParts()), { added: [], removed: [], pasted: [], copies: [] });
  assert.deepEqual((await editorState(page)).editedParts, []);
  await page.close();
});

// ---------- 6. copy, cut, paste ----------

for (const file of DECKS) {
  test(`clipboard: copy and paste a shape on its slide and the next, copy a slide, paste it; cut a shape (${priv(file) ? "private" : path.basename(file)})`, { skip: !want("clipboard") }, async () => {
    const page = await newPage(file);
    await page.context().grantPermissions(["clipboard-read", "clipboard-write"]).catch(() => {});
    let t = await titleShape(page);
    if (!t) {
      // No text on slide 1: a rectangle to copy, its frame as the "title".
      const s0 = await seq(page);
      await rb(page).selectOption("#addshape", "rect");
      await settle(page, s0);
      const r = (await shapes(page)).pop();
      t = { shapeId: r.shapeId, run: { x: r.x + r.w / 2 - 4, y: r.y, w: 8, h: r.h } };
    }
    const box = await canvasBox(page);
    if ((await editorState(page)).selected?.shapeId !== t.shapeId) await page.mouse.click(box.x + t.run.x + 4, box.y + t.run.y + t.run.h / 2);
    await until(async () => (await editorState(page)).selected?.shapeId === t.shapeId, { what: "selection" });
    await page.keyboard.press("Control+c");
    let s = await seq(page);
    await page.keyboard.press("Control+v");
    await settle(page, s);
    // A slide: copy thumbnail 1, paste after it.
    const n0 = await page.evaluate(() => window.__demo.pres.slideCount);
    await page.locator("#rail .thumb >> nth=0").focus();
    await page.keyboard.press("Control+c");
    s = await seq(page);
    await page.keyboard.press("Control+v");
    await settle(page, s);
    await until(async () => (await page.evaluate(() => window.__demo.pres.slideCount)) === n0 + 1, { what: "slide pasted" });
    // Cut the pasted shape copy on slide 1.
    await page.evaluate(() => window.__demo.goTo(0));
    const ids = [...(await slideXml(page, 0)).matchAll(/<p:cNvPr id="(\d+)"/g)].map((m) => Number(m[1]));
    await selectId(page, String(Math.max(...ids)));
    s = await seq(page);
    await page.keyboard.press("Control+x");
    await settle(page, s);
    // Paste it onto slide 2.
    await page.evaluate(() => window.__demo.goTo(1));
    s = await seq(page);
    await page.evaluate(() => window.__demo.editor.paste());
    await settle(page, s);
    await check(page, file, "clipboard");
    assert.deepEqual(page.errors, []);
    await page.close();
  });
}

test("clipboard between decks: a shape with a picture and a slide from one deck pasted into another (public decks)", { skip: !want("clipboard") }, async () => {
  const [a, b] = [PUBLIC[0], PUBLIC.find((f) => /51187/.test(f)) ?? PUBLIC[1]];
  const pa = await newPage(a);
  let s = await seq(pa);
  await pa.setInputFiles("#picture", PNG);
  await settle(pa, s);
  await pa.keyboard.press("Control+c");
  const shapeClip = await pa.evaluate(() => window.__demo.editor.clipData());
  await pa.evaluate(() => window.__demo.editor.copy("slide", 0));
  const slideClip = await pa.evaluate(() => window.__demo.editor.clipData());
  await pa.close();
  const pb = await newPage(b);
  s = await seq(pb);
  await pb.evaluate((d) => window.__demo.editor.paste(d), shapeClip);
  await settle(pb, s);
  s = await seq(pb);
  await pb.evaluate((d) => window.__demo.editor.paste(d), slideClip);
  await settle(pb, s);
  const { parts } = await check(pb, b, "between-decks");
  assert.ok(parts.added.some((p) => p.startsWith("ppt/media/")) && parts.added.some((p) => p.startsWith("ppt/slides/slide")), JSON.stringify(parts));
  // Same page, another file opened from the picker (no reload): the in-page clipboard carries over (Ctrl+V).
  const before = await pb.evaluate(() => window.__demo.editor.deckId);
  await pb.setInputFiles("#pick", PUBLIC[1]);
  await until(() => pb.evaluate((d) => window.__demo.editor && window.__demo.editor.deckId !== d && window.__demo.pres, before), { what: "second deck" });
  s = await seq(pb);
  await pb.locator("#rail .thumb >> nth=0").focus();
  await pb.keyboard.press("Control+v");
  await settle(pb, s);
  assert.equal(await pb.evaluate(() => window.__demo.pres.slideCount), 2);
  await check(pb, PUBLIC[1], "between-decks-same-page");
  await pb.close();
});

test("view-only mode loads no editor code with the new toolbar", { skip: !want("view") }, async () => {
  const page = await ctx.browser.newPage();
  const urls = [];
  page.on("request", (r) => urls.push(new URL(r.url()).pathname));
  await openDeck(ctx, page, PUBLIC[0], "view");
  await page.waitForTimeout(500);
  assert.ok(!urls.some((u) => u === "/editor.js" || u.startsWith("/chunks/")), urls.join(" "));
  assert.equal(await page.locator("#pptx-tools").isVisible(), false);
  assert.equal(await page.locator("#notes").isVisible(), false);
  assert.ok((await page.locator("#rail .thumb").count()) >= 1);
  await page.close();
});

void openPackage;
