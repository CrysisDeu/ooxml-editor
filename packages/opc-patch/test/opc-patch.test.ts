import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { Uint8ArrayReader, Uint8ArrayWriter, ZipReader, ZipWriter, TextReader, type FileEntry } from "@zip.js/zip.js";
import { indexXml, openPackage } from "../src/index.js";

// Compiled to dist/test/; fixtures stay in the source tree.
const FIX = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../../test/fixtures");
const fixture = (n: string) => new Uint8Array(fs.readFileSync(path.join(FIX, n)));

async function zipFiles(b: Uint8Array) {
  return (await new ZipReader(new Uint8ArrayReader(b)).getEntries()).filter((e): e is FileEntry => !e.directory);
}

test("indexXml: offsets slice the exact source", () => {
  const t = '\uFEFF<?xml version="1.0"?>\n<!-- c --><r xmlns:a="u"><a:t>x &amp; \u{1F600}</a:t><e k=\'v\' /><![CDATA[<no>]]><d></d></r>';
  const idx = indexXml(t);
  const by = (n: string) => idx.elements.find((e) => e.name === n)!;
  assert.equal(t.slice(by("a:t").start, by("a:t").end), "<a:t>x &amp; \u{1F600}</a:t>");
  assert.equal(t.slice(by("a:t").contentStart, by("a:t").contentEnd), "x &amp; \u{1F600}");
  assert.equal(t.slice(by("e").start, by("e").end), "<e k='v' />");
  assert.equal(by("e").selfClosing, true);
  assert.equal(by("e").attributes.k, "v");
  assert.equal(t.slice(by("d").start, by("d").end), "<d></d>");
  assert.equal(by("r").attributes["xmlns:a"], "u");
  assert.deepEqual(idx.children(by("r")).map((e) => e.name), ["a:t", "e", "d"]);
  assert.throws(() => indexXml("<a><b></a>"));
});

test("unedited save keeps entry order, part bytes and compressed bytes", async () => {
  for (const name of fs.readdirSync(FIX).filter((f) => /\.(pptx|docx|xlsx)$/.test(f))) {
    const orig = fixture(name);
    const saved = await (await openPackage(orig)).save();
    const a = await zipFiles(orig), b = await zipFiles(saved);
    assert.deepEqual(b.map((e) => e.filename), a.map((e) => e.filename), name);
    for (let i = 0; i < a.length; i++) {
      const [x, y] = [a[i]!, b[i]!];
      assert.equal(y.compressionMethod, x.compressionMethod);
      assert.deepEqual(await y.getData(new Uint8ArrayWriter(), { passThrough: true }), await x.getData(new Uint8ArrayWriter(), { passThrough: true }), `${name} ${x.filename}`);
    }
  }
});

test("editing one a:t changes only those characters of one part", async () => {
  const orig = fixture("pptx-007-group-connectors.pptx");
  const pkg = await openPackage(orig);
  const part = "ppt/slides/slide1.xml";
  const before = await pkg.readText(part);
  const at = (await pkg.indexXml(part)).elements.find((e) => e.name === "a:t" && e.contentEnd > e.contentStart)!;
  await pkg.editPart(part, [{ start: at.contentStart, end: at.contentEnd, insert: "\u6539 &amp; ok" }]);
  assert.deepEqual(pkg.editedParts, [part]);
  const after = await pkg.readText(part);
  assert.equal(after, before.slice(0, at.contentStart) + "\u6539 &amp; ok" + before.slice(at.contentEnd));

  const q = await openPackage(await pkg.save());
  assert.equal(await q.readText(part), after);
  for (const e of q.entries) if (e.name !== part && !e.directory) assert.deepEqual(await q.readPart(e.name), await (await openPackage(orig)).readPart(e.name));
});

test("a malformed or overlapping edit is refused and leaves the part as it was", async () => {
  const pkg = await openPackage(fixture("pptx-003-table-units.pptx"));
  const part = "ppt/slides/slide1.xml";
  const before = await pkg.readText(part);
  const at = (await pkg.indexXml(part)).elements.find((e) => e.name === "a:t")!;
  await assert.rejects(pkg.editPart(part, [{ start: at.contentStart, end: at.contentEnd, insert: "<oops>" }]));
  await assert.rejects(pkg.editPart(part, [{ start: 0, end: 10, insert: "" }, { start: 5, end: 12, insert: "" }]));
  assert.equal(await pkg.readText(part), before);
  assert.deepEqual(pkg.editedParts, []);
});

test("a stored (method 0) part stays stored after an edit; UTF-16 is refused", async () => {
  const w = new ZipWriter(new Uint8ArrayWriter());
  await w.add("a.xml", new TextReader("<r><t>one</t></r>"), { level: 0 });
  await w.add("b.xml", new Uint8ArrayReader(new Uint8Array([0xff, 0xfe, 0x3c, 0x00])), { level: 0 });
  const pkg = await openPackage(await w.close());
  const t = (await pkg.indexXml("a.xml")).elements[1]!;
  await pkg.editPart("a.xml", [{ start: t.contentStart, end: t.contentEnd, insert: "two" }]);
  const entries = await zipFiles(await pkg.save());
  assert.equal(entries[0]!.compressionMethod, 0);
  // LibreOffice refuses a stored entry with a data descriptor ("source file could not be loaded").
  assert.equal(entries[0]!.bitFlag?.dataDescriptor, false);
  assert.equal(await (await openPackage(await pkg.save())).readText("a.xml"), "<r><t>two</t></r>");
  await assert.rejects(pkg.readText("b.xml"), /UTF-16/);
});

test("editing a part back to its original text un-edits it", async () => {
  const orig = fixture("pptx-007-group-connectors.pptx");
  const pkg = await openPackage(orig);
  const part = "ppt/slides/slide1.xml";
  const at = (await pkg.indexXml(part)).elements.find((e) => e.name === "a:t" && e.contentEnd > e.contentStart)!;
  const old = (await pkg.readText(part)).slice(at.contentStart, at.contentEnd);
  await pkg.editPart(part, [{ start: at.contentStart, end: at.contentEnd, insert: "x" }]);
  assert.deepEqual(pkg.editedParts, [part]);
  await pkg.editPart(part, [{ start: at.contentStart, end: at.contentStart + 1, insert: old }]);
  assert.deepEqual(pkg.editedParts, []);
  const a = await zipFiles(orig), b = await zipFiles(await pkg.save());
  for (let i = 0; i < a.length; i++) assert.deepEqual(await b[i]!.getData(new Uint8ArrayWriter(), { passThrough: true }), await a[i]!.getData(new Uint8ArrayWriter(), { passThrough: true }));
});
