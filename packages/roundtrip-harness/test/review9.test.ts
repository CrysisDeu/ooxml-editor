// The ninth independent review (docs/reviews/r9.md).
//
// Findings 1-3 and 8 close one class (r7 #1, r8 #1-3, r9 #1-3): a saved name is the
// original's under the same parent, or one the editors write (ooxml-keys names.ts). The
// review's N1, N3, N4, N8, N10 are below with the rest of bad9; the r7 and r8 namespace
// bad saves stay in review7.test.ts and review8.test.ts.
//
// Self-contained: the table of names in docs/lossless.md is the one in names.ts.
// On the review's own files (evidence/bad9, evidence/fa9, read in place; skipped when
// missing, OOXML_R9_EVIDENCE): every bad save FAILs except W7 (a paragraph mark's revision
// may be lost: lossless.md), every good save PASSes; the fa9 false alarms PASS.
import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import { openPackage } from "@ooxml-editor/opc-patch";
import { EDITOR_NAMES } from "@ooxml-editor/keys";
import { checkRoundtrip, parseEdit } from "../src/check.js";
import { openViewer, type Viewer } from "../src/viewer.js";

const rd = (p: string) => new Uint8Array(fs.readFileSync(p));
async function fails(o: Uint8Array, s: Uint8Array, declared: string[], viewer?: Viewer): Promise<string[]> {
  const on = new Set((await openPackage(o)).entries.map((e) => e.name)), sn = (await openPackage(s)).entries.map((e) => e.name);
  const rows = await checkRoundtrip(o, s, {
    edits: declared.map(parseEdit), added: sn.filter((x) => !on.has(x)), removed: [...on].filter((x) => !sn.includes(x)),
    reopen: !!viewer, viewer, scratch: viewer ? fs.mkdtempSync((process.env.TMPDIR ?? "/tmp") + "/r9-") : undefined,
  });
  return rows.filter((r) => r.status === "FAIL").map((r) => `${r.id}: ${r.detail.slice(0, 300)}`);
}

test("review 9: docs/lossless.md lists exactly the names the editors write (names.ts)", () => {
  const doc = fs.readFileSync(new URL("../../../../docs/lossless.md", import.meta.url), "utf8");
  const sec = doc.slice(doc.indexOf("### Names the editors write (L5)"), doc.indexOf("## Reopen rules"));
  const listed = new Set([...sec.matchAll(/^- .*?\): (.*)$/gm)].flatMap((m) => [...m[1]!.matchAll(/`([^`]+)`/g)].map((x) => x[1]!)));
  assert.deepEqual([...listed].sort(), [...EDITOR_NAMES].sort());
});

const E = process.env.OOXML_R9_EVIDENCE ?? new URL("../../../../../ooxml-review-main-9/evidence", import.meta.url).pathname;
const here = fs.existsSync(`${E}/bad9`) && fs.existsSync(`${E}/fa9`);
const skip = here ? false : "review 9 evidence not found (OOXML_R9_EVIDENCE)";

interface Case { id: string; expect: string; declared?: string[] }
const cases: Case[] = here
  ? ["new-bad-9-xlsx.json", "new-bad-9-docx.json"].flatMap((f) => JSON.parse(fs.readFileSync(`${E}/${f}`, "utf8")) as Case[]).filter((c) => c.declared?.length)
  : [];
const LIMITS = new Set(["W7"]);
for (const c of cases) {
  const short = c.id.split("-")[0]!, f = c.id.split("-")[1]!;
  const limit = LIMITS.has(short);
  test(`review 9 bad save ${c.id}: ${limit ? "passes (documented limit)" : "FAILs"}; the good save passes`, { skip }, async () => {
    const o = rd(`${E}/bad9/${c.id}.orig.${f}`);
    assert.deepEqual(await fails(o, rd(`${E}/bad9/${c.id}.good.${f}`), c.declared!), [], "the good save");
    const got = await fails(o, rd(`${E}/bad9/${c.id}.${f}`), c.declared!);
    if (limit) assert.deepEqual(got, [], "a documented limit: if this fails now, update lossless.md and this test");
    else assert.ok(got.length > 0, "every rule passed");
  });
}
test("review 9: the bad saves are all here", { skip }, () => assert.equal(cases.length, 15));

const fa = (n: string) => rd(`${E}/fa9/${n}`);
test("review 9 finding 11: typing at a field with no result passes", { skip }, async () => {
  assert.deepEqual(await fails(fa("tdf135144.orig.docx"), fa("tdf135144-type-start.docx"), ["word/document.xml#w:body{p:23}"]), []);
});

const noViewer = !process.env.OOXML_CHROMIUM || !fs.existsSync("/usr/local/bin/soffice") ? "needs OOXML_CHROMIUM and LibreOffice" : false;
test("review 9 finding 10: a join that pulls a paragraph back onto the page before passes L10", { skip: skip || noViewer, timeout: 600_000 }, async () => {
  const viewer = await openViewer();
  try {
    assert.deepEqual(await fails(fa("smallFrac.orig.docx"), fa("smallFrac-join.docx"), ["word/document.xml#w:body{p:20,p:21}"], viewer), []);
  } finally {
    await viewer.close();
  }
});
