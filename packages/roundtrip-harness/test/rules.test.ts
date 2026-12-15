import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { TextReader, Uint8ArrayReader, Uint8ArrayWriter, ZipReader, ZipWriter } from "@zip.js/zip.js";
import { openPackage } from "@ooxml-editor/opc-patch";
import { checkRoundtrip, type RuleResult } from "../src/check.js";

const FIX = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../../../opc-patch/test/fixtures");
const F014 = new Uint8Array(fs.readFileSync(path.join(FIX, "xlsx-014-sheets-tabs.xlsx")));
const SOFFICE = "/usr/local/bin/soffice";
const rule = (rows: RuleResult[], id: string) => rows.find((r) => r.id.startsWith(id + " "))!;

/** Rewrite a zip keeping entries except `drop`, plus `extra` appended. */
async function rezip(bytes: Uint8Array, drop: string[], extra: Record<string, string>): Promise<Uint8Array> {
  const w = new ZipWriter(new Uint8ArrayWriter());
  for (const e of await new ZipReader(new Uint8ArrayReader(bytes)).getEntries()) {
    if (e.directory || drop.includes(e.filename)) continue;
    await w.add(e.filename, new Uint8ArrayReader(await e.getData!(new Uint8ArrayWriter())));
  }
  for (const [n, t] of Object.entries(extra)) await w.add(n, new TextReader(t));
  return w.close();
}

test("L1: an added or removed entry passes only when declared", async () => {
  const added = await rezip(F014, [], { "xl/extra.xml": "<x/>" });
  const opt = { edits: [], reopen: false };
  assert.equal(rule(await checkRoundtrip(F014, added, opt), "L1").status, "FAIL");
  const ok = await checkRoundtrip(F014, added, { ...opt, added: ["xl/extra.xml"] });
  assert.equal(rule(ok, "L1").status, "PASS");
  assert.equal(rule(ok, "L5").status, "PASS", "the added XML part is checked for well-formedness");
  const broken = await rezip(F014, [], { "xl/extra.xml": "<x>" });
  assert.equal(rule(await checkRoundtrip(F014, broken, { ...opt, added: ["xl/extra.xml"] }), "L5").status, "FAIL");
  assert.equal(rule(await checkRoundtrip(F014, F014, { ...opt, added: ["xl/extra.xml"] }), "L1").status, "FAIL", "declared but absent");

  const removed = await rezip(F014, ["xl/sharedStrings.xml"], {});
  assert.equal(rule(await checkRoundtrip(F014, removed, opt), "L1").status, "FAIL");
  assert.equal(rule(await checkRoundtrip(F014, removed, { ...opt, removed: ["xl/sharedStrings.xml"] }), "L1").status, "PASS");
  assert.equal(rule(await checkRoundtrip(F014, F014, { ...opt, removed: ["xl/sharedStrings.xml"] }), "L1").status, "FAIL", "declared removed but present");
});

test("L8: one page per sheet; a sheet that disappears without a declaration still fails", { skip: !fs.existsSync(SOFFICE) }, async () => {
  const scratch = fs.mkdtempSync(path.join(os.tmpdir(), "harness-l8-"));
  try {
    const pkg = await openPackage(F014);
    const xml = await pkg.readText("xl/workbook.xml");
    const m = /<sheet [^>]*\/>/.exec(xml)!; // the first (visible) sheet entry
    await pkg.editPart("xl/workbook.xml", [{ start: m.index, end: m.index + m[0].length, insert: "" }]);
    const saved = await pkg.save();
    const rows = await checkRoundtrip(F014, saved, { edits: [{ part: "xl/workbook.xml", element: "sheets" }], reopen: true, scratch });
    const l8 = rule(rows, "L8");
    assert.equal(l8.status, "FAIL", l8.detail);
    assert.match(l8.detail, /pages 3 -> 2/);
  } finally {
    fs.rmSync(scratch, { recursive: true, force: true });
  }
});
