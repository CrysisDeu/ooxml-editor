// f1: every new PPTX operation saved through the editor's own functions and checked by the
// round-trip harness (no browser: L1-L7, L11-L13), and for every harness allowance f1 added
// (docs/handover/f1.md) the same change without its declaration, and a change beyond it,
// still FAIL. The harness is loaded from its build (npm test builds it first).
import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { indexXml, openPackage } from "@ooxml-editor/opc-patch";
import { Deck } from "../src/deck.js";
import { addSlide, copySlide, deleteSlide, duplicateSlide, layouts, moveSlide, pasteSlide, PRES, SECTIONS_URI, Work, addMedia, type ChangeSet } from "../src/slides.js";
import { formatRuns, wholeBody } from "../src/format.js";
import { applyBody, findShape, parseBody } from "../src/txbody.js";
import { basicShapeXml, copyWithNewIds, pictureXml, reorder, setShapeColor } from "../src/shapes.js";
import { insertShape, nextShapeId } from "../src/geometry.js";
import { addRel, readRels, relsOf } from "../src/package-xml.js";

const here = path.dirname(fileURLToPath(import.meta.url));
const FIX = path.resolve(here, "../../../opc-patch/test/fixtures");
const read = (f: string) => new Uint8Array(fs.readFileSync(path.join(FIX, f)));
type Rule = { id: string; status: string; detail: string };
const harness = (await import(new URL("../../../roundtrip-harness/dist/src/check.js", import.meta.url).href)) as {
  checkRoundtrip(o: Uint8Array, s: Uint8Array, opt: { edits: unknown[]; added?: string[]; removed?: string[]; pasted?: string[]; reopen: boolean; viewer?: unknown; scratch?: string }): Promise<Rule[]>;
  parseEdit(s: string): unknown;
};
const S1 = "ppt/slides/slide1.xml";

async function run(o: Uint8Array, s: Uint8Array, edits: string[], parts: { added?: string[]; removed?: string[]; pasted?: string[]; copies?: [string, string][] } = {}): Promise<string[]> {
  const rules = await harness.checkRoundtrip(o, s, { edits: edits.map(harness.parseEdit), ...parts, reopen: false, scratch: process.env.TMPDIR ?? "/tmp" });
  return rules.filter((r) => r.status === "FAIL").map((r) => `${r.id}: ${r.detail.slice(0, 200)}`);
}
const failsWith = (f: string[], id: string) => assert.ok(f.some((x) => x.startsWith(id)), `expected ${id} to FAIL, got: ${f.join(" | ") || "all PASS"}`);

async function deckOf(f: string | Uint8Array): Promise<Deck> {
  return new Deck(await openPackage(typeof f === "string" ? read(f) : f));
}
async function apply(deck: Deck, cs: ChangeSet | string): Promise<ChangeSet> {
  if (typeof cs === "string") throw new Error(cs);
  for (const [n, v] of cs.parts) await deck.put(n, v);
  return cs;
}
const decl = (cs: ChangeSet) => [...cs.decl].map(([p, d]) => `${p}#${d.element}{${[...d.keys].join(",")}}`);
const partsOf = (deck: Deck) => ({ added: deck.addedParts, removed: deck.removedParts });

// ---------- text format: the fmt key ----------

async function bolded(file: string, id: string): Promise<{ o: Uint8Array; s: Uint8Array; keys: number[] }> {
  const o = read(file);
  const deck = await deckOf(o);
  const t = await deck.readText(S1);
  const idx = indexXml(t);
  const body = parseBody(idx, findShape(idx, id)!);
  const [a, b] = wholeBody(body);
  formatRuns(body, a, b, { kind: "sz", pt: 33 });
  await deck.put(S1, applyBody(t, body));
  return { o, s: await deck.save(), keys: [...body.touched] };
}

test("fmt: a size change on a whole text box passes with p:txBody{fmt,p:…}; without fmt it FAILs L11", async () => {
  const { o, s, keys } = await bolded("pptx-008-placeholders.pptx", "3");
  assert.deepEqual(await run(o, s, [`${S1}#p:txBody{fmt,${keys.map((k) => `p:${k}`).join(",")}}`]), []);
  failsWith(await run(o, s, [`${S1}#p:txBody{${keys.map((k) => `p:${k}`).join(",")}}`]), "L11");
  // Under p:spTree the key is scoped to the shape: shape:3/fmt passes, shape:2/fmt (another shape) FAILs.
  assert.deepEqual(await run(o, s, [`${S1}#p:spTree{shape:3/txBody,shape:3/fmt,shape:3/p:0}`]), []);
  failsWith(await run(o, s, [`${S1}#p:spTree{shape:3/txBody,shape:2/fmt,shape:3/p:0}`]), "L11");
});

test("fmt: a change beyond the format buttons (a font, a language) still FAILs with fmt declared", async () => {
  for (const [from, to] of [['<a:rPr lang="en-GB"/>', '<a:rPr lang="en-GB" sz="3300"><a:latin typeface="Comic Sans MS"/></a:rPr>'], ['<a:rPr lang="en-GB"/>', '<a:rPr lang="fr-FR" sz="3300"/>'], ['<a:rPr lang="en-GB"/>', '<a:rPr lang="en-GB" sz="3300" kern="0"/>']] as [string, string][]) {
    const o = read("pptx-008-placeholders.pptx");
    const deck = await deckOf(o);
    const t = await deck.readText(S1);
    const i = t.indexOf("Title placeholder");
    const at = t.lastIndexOf(from, i);
    await deck.put(S1, t.slice(0, at) + to + t.slice(at + from.length));
    failsWith(await run(o, await deck.save(), [`${S1}#p:txBody{fmt,p:0}`]), "L11");
  }
});

test("fmt: the text itself may not change under fmt alone (it needs the paragraph's p:<n>)", async () => {
  const o = read("pptx-008-placeholders.pptx");
  const deck = await deckOf(o);
  const t = await deck.readText(S1);
  await deck.put(S1, t.replace('<a:rPr lang="en-GB"/><a:t>Title placeholder', '<a:rPr b="1" lang="en-GB"/><a:t>Title PLACEHOLDER'));
  failsWith(await run(o, await deck.save(), [`${S1}#p:txBody{fmt}`]), "L11");
});

// ---------- shapes and pictures (existing shape:<id> key) ----------

test("shapes: inserting, recolouring, reordering and duplicating are declared shape:<id> and pass", async () => {
  const o = read("pptx-007-group-connectors.pptx");
  const deck = await deckOf(o);
  let t = await deck.readText(S1);
  const id = nextShapeId(indexXml(t));
  t = insertShape(t, indexXml(t), basicShapeXml("roundRect", id, { x: 100000, y: 100000, cx: 900000, cy: 500000 }, { fill: "4472C4", line: "2F528F" }));
  t = insertShape(t, indexXml(t), basicShapeXml("arrow", id + 1, { x: 100000, y: 800000, cx: 900000, cy: 0 }, { fill: "4472C4", line: "2F528F" }));
  t = setShapeColor(t, String(id), "fill", "FFC000");
  t = reorder(t, String(id), "back");
  const el = indexXml(t).elements.find((e) => e.name === "p:cNvPr" && e.attributes.id === String(id))!;
  const sp = indexXml(t).elements[indexXml(t).elements[el.parent]!.parent]!;
  const dup = copyWithNewIds(t.slice(sp.start, sp.end), id + 2, 91440, 91440);
  t = t.slice(0, sp.end) + dup.xml + t.slice(sp.end);
  await deck.put(S1, t);
  const s = await deck.save();
  assert.deepEqual(await run(o, s, [`${S1}#p:spTree{shape:${id},shape:${id + 1},shape:${id + 2}}`]), []);
  failsWith(await run(o, s, [`${S1}#p:spTree{shape:${id},shape:${id + 1}}`]), "L11");
});

test("picture: a new media part, its Default, the slide's relationship and the p:pic pass; undeclared they FAIL", async () => {
  const o = read("pptx-008-placeholders.pptx");
  const deck = await deckOf(o);
  const w = new Work(deck, 0);
  const png = Uint8Array.from(Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGP4z8AAAAMBAQDJ/pLvAAAAAElFTkSuQmCC", "base64"));
  const media = await addMedia(w, png, "png", "image/png");
  const rels = await deck.readText(relsOf(S1));
  const r = addRel(rels, S1, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image", `../media/${media.split("/").pop()}`);
  w.set(relsOf(S1), r.text);
  const t = await deck.readText(S1);
  const id = nextShapeId(indexXml(t));
  w.set(S1, insertShape(t, indexXml(t), pictureXml(id, r.id, { x: 0, y: 0, cx: 952500, cy: 952500 }, "一个点")));
  await apply(deck, w.cs);
  const s = await deck.save();
  const edits = [...decl(w.cs), `${relsOf(S1)}#Relationships{rel:${r.id}}`, `${S1}#p:spTree{shape:${id}}`];
  assert.deepEqual(await run(o, s, edits, partsOf(deck)), []);
  failsWith(await run(o, s, edits), "L1");
  failsWith(await run(o, s, edits.filter((e) => !e.startsWith("[Content_Types]")), partsOf(deck)), "L2");
});

// ---------- slides: the sldId:<r:id> key ----------

test("slides: add, duplicate, move, delete each pass with their own declarations", async () => {
  for (const make of [
    async (d: Deck) => addSlide(d, 0, (await layouts(d))[0]!.part),
    async (d: Deck) => duplicateSlide(d, 0),
  ]) {
    const o = read("pptx-008-placeholders.pptx");
    const deck = await deckOf(o);
    const cs = await apply(deck, await make(deck));
    const s = await deck.save();
    // A duplicate declares its copies (review 14, finding 4: an added slide that is not one holds empty placeholders only).
    assert.deepEqual(await run(o, s, decl(cs), { ...partsOf(deck), copies: [...(cs.copies ?? [])] }), [], decl(cs).join(" "));
  }
  // Move and delete need two slides: the original is a deck with a slide added.
  const d0 = await deckOf("pptx-008-placeholders.pptx");
  await apply(d0, await addSlide(d0, 0, (await layouts(d0))[0]!.part));
  const two = await d0.save();
  for (const make of [(d: Deck) => moveSlide(d, 1, 0), (d: Deck) => deleteSlide(d, 0), (d: Deck) => deleteSlide(d, 1)]) {
    const deck = await deckOf(two);
    const cs = await apply(deck, await make(deck));
    assert.deepEqual(await run(two, await deck.save(), decl(cs), partsOf(deck)), [], decl(cs).join(" "));
  }
});

test("sldId: the same slide changes without the key, with another slide's key, or with an extra change FAIL", async () => {
  const d0 = await deckOf("pptx-008-placeholders.pptx");
  await apply(d0, await addSlide(d0, 0, (await layouts(d0))[0]!.part));
  const two = await d0.save();
  const deck = await deckOf(two);
  await apply(deck, await moveSlide(deck, 1, 0));
  const s = await deck.save();
  failsWith(await run(two, s, [`${PRES}#p:sldIdLst`]), "L11");
  // Moving one of two slides is the other's move too, so a wrong key FAILs only with more slides: use an id change.
  const deck2 = await deckOf(two);
  const t = await deck2.readText(PRES);
  const ids = [...t.matchAll(/<p:sldId id="(\d+)" r:id="([^"]+)"\/>/g)];
  await deck2.put(PRES, t.replace(`<p:sldId id="${ids[0]![1]}"`, `<p:sldId id="${Number(ids[0]![1]) + 5000}"`));
  failsWith(await run(two, await deck2.save(), [`${PRES}#p:sldIdLst{sldId:${ids[1]![2]}}`]), "L11");
  assert.deepEqual(await run(two, await deck2.save(), [`${PRES}#p:sldIdLst{sldId:${ids[0]![2]}}`]), []);
  // An added slide without its parts declared FAILs L1; with its sldId but not its rel, L11.
  const d3 = await deckOf("pptx-008-placeholders.pptx");
  const cs3 = await apply(d3, await addSlide(d3, 0, (await layouts(d3))[0]!.part));
  const s3 = await d3.save();
  failsWith(await run(read("pptx-008-placeholders.pptx"), s3, decl(cs3)), "L1");
  failsWith(await run(read("pptx-008-placeholders.pptx"), s3, decl(cs3).map((e) => e.replace(/\{rel:[^}]+\}/, "")), partsOf(d3)), "L11");
});

test("ext:<uri> on presentation.xml: sections kept in step pass; without the key, or another extension changed, FAIL", async () => {
  // A deck with sections: the fixture's presentation.xml given a p14:sectionLst (as PowerPoint writes it).
  const base = await deckOf("pptx-008-placeholders.pptx");
  const p0 = await base.readText(PRES);
  const id = /<p:sldId id="(\d+)"/.exec(p0)![1]!;
  const ext = `<p:extLst><p:ext uri="${SECTIONS_URI}"><p14:sectionLst xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main"><p14:section name="One" id="{11111111-1111-1111-1111-111111111111}"><p14:sldIdLst><p14:sldId id="${id}"/></p14:sldIdLst></p14:section></p14:sectionLst></p:ext><p:ext uri="{EFAFB233-063F-42B5-8137-9DF3F51BA10A}"><p15:sldGuideLst xmlns:p15="http://schemas.microsoft.com/office/powerpoint/2012/main"/></p:ext></p:extLst>`;
  await base.put(PRES, p0.replace("</p:presentation>", `${ext}</p:presentation>`));
  const o = await base.save();
  const deck = await deckOf(o);
  const cs = await apply(deck, await addSlide(deck, 0, (await layouts(deck))[0]!.part));
  const s = await deck.save();
  assert.match(await deck.readText(PRES), /<p14:sldId id="\d+"\/><p14:sldId id="\d+"\/>/);
  assert.deepEqual(await run(o, s, decl(cs), partsOf(deck)), [], decl(cs).join(" "));
  failsWith(await run(o, s, decl(cs).map((e) => e.replace(`,ext:${SECTIONS_URI}`, "")), partsOf(deck)), "L11");
  // The guide list (another extension) changed too: FAILs although the sections key is declared.
  const d2 = await deckOf(s);
  await d2.put(PRES, (await d2.readText(PRES)).replace("<p15:sldGuideLst xmlns:p15=\"http://schemas.microsoft.com/office/powerpoint/2012/main\"/>", '<p15:sldGuideLst xmlns:p15="http://schemas.microsoft.com/office/powerpoint/2012/main"></p15:sldGuideLst><!---->'));
  failsWith(await run(o, await d2.save(), decl(cs), partsOf(deck)), "L11");
});

// ---------- paste a slide from another deck: --pasted ----------

test("pasted: a slide from another deck passes L5 only when declared --pasted, and only for an added slide part", async () => {
  const src = await deckOf("pptx-008-placeholders.pptx");
  const clip = await copySlide(src, 0, "a");
  assert.equal(typeof clip, "object");
  const o = read("pptx-007-group-connectors.pptx");
  const deck = await deckOf(o);
  const fallback = (await layouts(deck))[0]!.part;
  const cs = await apply(deck, await pasteSlide(deck, 0, clip as never, false, fallback));
  const s = await deck.save();
  const slide = deck.addedParts.find((p) => /^ppt\/slides\/slide\d+\.xml$/.test(p))!;
  failsWith(await run(o, s, decl(cs), partsOf(deck)), "L5");
  assert.deepEqual(await run(o, s, decl(cs), { ...partsOf(deck), pasted: [slide] }), []);
  // Declared pasted, but a name no ECMA-376 slide has: L13 still FAILs it.
  const d2 = await deckOf(s);
  await d2.put(slide, (await d2.readText(slide)).replace("<p:clrMapOvr>", "<p:bogus/><p:clrMapOvr>"));
  const bad = await d2.save();
  failsWith(await run(o, bad, decl(cs), { ...partsOf(deck), pasted: [slide] }), "L13");
  // --pasted on an existing slide does not lift L5 for an edit there.
  const d3 = await deckOf(o);
  await d3.put(S1, (await d3.readText(S1)).replace("<p:spTree>", '<p:spTree><!-- x -->').replace(/<a:bodyPr\b/, '<a:bodyPr numCol="1"'));
  failsWith(await run(o, await d3.save(), [`${S1}#p:sld`], { pasted: [S1] }), "L5");
});

// ---------- L8-L10 with LibreOffice and the viewer (OOXML_CHROMIUM set) ----------

const reopen = !!process.env.OOXML_CHROMIUM && fs.existsSync("/usr/local/bin/soffice");
const skip = reopen ? false : "needs OOXML_CHROMIUM and LibreOffice";
async function runReopen(o: Uint8Array, s: Uint8Array, edits: string[], parts: { added?: string[]; removed?: string[] } = {}): Promise<string[]> {
  const { openViewer } = (await import(new URL("../../../roundtrip-harness/dist/src/viewer.js", import.meta.url).href)) as { openViewer(): Promise<{ close(): Promise<void> }> };
  const viewer = await openViewer();
  try {
    const rules = await harness.checkRoundtrip(o, s, { edits: edits.map(harness.parseEdit), ...parts, reopen: true, viewer, scratch: fs.mkdtempSync(path.join(process.env.TMPDIR ?? "/tmp", "f1-")) });
    return rules.filter((r) => r.status === "FAIL").map((r) => `${r.id}: ${r.detail.slice(0, 200)}`);
  } finally {
    await viewer.close();
  }
}

test("L8-L10 slide pairing: added, moved and deleted slides pass; an undeclared lost slide or a moved slide's changed content FAIL", { skip }, async () => {
  const d0 = await deckOf("pptx-008-placeholders.pptx");
  await apply(d0, await duplicateSlide(d0, 0));
  const t = await d0.readText(S1);
  const id = nextShapeId(indexXml(t));
  await d0.put(S1, insertShape(t, indexXml(t), basicShapeXml("ellipse", id, { x: 500000, y: 500000, cx: 800000, cy: 800000 }, { fill: "FF0000", line: "000000" })));
  const two = await d0.save(); // slide 1 with a red ellipse, slide 2 without
  // Added (declared): the page and slide counts move by one.
  const da = await deckOf(two);
  const ca = await apply(da, await addSlide(da, 1, (await layouts(da))[0]!.part));
  assert.deepEqual(await runReopen(two, await da.save(), decl(ca), partsOf(da)), []);
  // Moved: each slide is compared with itself where it went.
  const dm = await deckOf(two);
  const cm = await apply(dm, await moveSlide(dm, 1, 0));
  assert.deepEqual(await runReopen(two, await dm.save(), decl(cm), partsOf(dm)), []);
  // Deleted (declared): passes; the same deletion without declaring the removed parts FAILs (L1, L8, L9).
  const dd = await deckOf(two);
  const cd = await apply(dd, await deleteSlide(dd, 1));
  const sd = await dd.save();
  assert.deepEqual(await runReopen(two, sd, decl(cd), partsOf(dd)), []);
  const f = await runReopen(two, sd, decl(cd));
  for (const r of ["L1", "L8", "L9"]) failsWith(f, r);
  // Moved, and the moved slide's ellipse recoloured undeclared: L10 compares it with itself and FAILs.
  const dx = await deckOf(two);
  const cx = await apply(dx, await moveSlide(dx, 0, 1));
  await dx.put(S1, (await dx.readText(S1)).replace('<a:srgbClr val="FF0000"/>', '<a:srgbClr val="0000FF"/>'));
  const fx = await runReopen(two, await dx.save(), [...decl(cx), `${S1}#p:spTree`], partsOf(dx));
  failsWith(fx, "L10");
});

test("L10 picture boxes: a new picture declared by its id is masked; declared under another shape's id it FAILs", { skip }, async () => {
  const o = read("pptx-008-placeholders.pptx");
  const deck = await deckOf(o);
  const w = new Work(deck, 0);
  const png = Uint8Array.from(Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGP4z8AAAAMBAQDJ/pLvAAAAAElFTkSuQmCC", "base64"));
  const media = await addMedia(w, png, "png", "image/png");
  const r = addRel(await deck.readText(relsOf(S1)), S1, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image", `../media/${media.split("/").pop()}`);
  w.set(relsOf(S1), r.text);
  const t = await deck.readText(S1);
  const id = nextShapeId(indexXml(t));
  w.set(S1, insertShape(t, indexXml(t), pictureXml(id, r.id, { x: 6000000, y: 4000000, cx: 1905000, cy: 1905000 }, "")));
  await apply(deck, w.cs);
  const s = await deck.save();
  const base = [...decl(w.cs), `${relsOf(S1)}#Relationships{rel:${r.id}}`];
  assert.deepEqual(await runReopen(o, s, [...base, `${S1}#p:spTree{shape:${id}}`], partsOf(deck)), []);
  const f = await runReopen(o, s, [...base, `${S1}#p:spTree{shape:2,shape:${id}0}`], partsOf(deck));
  failsWith(f, "L10");
});
