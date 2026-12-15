// r18: the input log as ops, on inputs the POI sweep found the model out of step with the editors.
import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import { openPackage } from "@ooxml-editor/opc-patch";
import { checkRoundtrip, parseEdit } from "../src/check.js";
import { inputOps, type InputEvent } from "../src/input-ops.js";

const FIX = new URL("../../../opc-patch/test/fixtures/", import.meta.url).pathname;
const rd = (p: string) => new Uint8Array(fs.readFileSync(p));
async function opsOf(file: string, fmt: "docx" | "pptx", events: InputEvent[]) {
  const pkg = await openPackage(rd(`${FIX}${file}`));
  const read = async (n: string) => {
    try {
      return await pkg.readText(n);
    } catch {
      return null;
    }
  };
  return (await inputOps(events, fmt, read, read)).ops;
}
let ts = 0;
const ev = (e: Record<string, unknown>): InputEvent => ({ ts: (ts += 50), ...e }) as InputEvent;
const caret = (i: number, o: number) => ev({ t: "c", m: "setCaret", a: [{ i, o }], tg: "page", sl: 0 });

test("r18: a refusal the shell writes again while an IME composes is a repeat; the commit is followed", async () => {
  const ops = await opsOf("docx-001-type-scale.docx", "docx", [
    caret(6, 0),
    ev({ t: "k", k: "Backspace", m: "", tg: "docx", sl: 0 }),
    ev({ t: "n", d: "cannot join paragraphs here" }),
    caret(6, 4),
    ev({ t: "n", d: "cannot join paragraphs here" }),
    ev({ t: "i", it: "insertCompositionText", d: "zhong", tg: "docx", sl: 0 }),
    ev({ t: "n", d: "cannot join paragraphs here" }),
    ev({ t: "i", it: "insertCompositionText", d: "中文", tg: "docx", sl: 0 }),
    ev({ t: "ime", d: "中文", tg: "docx", sl: 0 }),
    ev({ t: "n", d: "" }),
  ]);
  const r = ops.filter((o) => o.k === "replace") as unknown as { text: string; a: { p: number; o: number } }[];
  assert.deepEqual(r.map((o) => [o.text, o.a.p, o.a.o]), [["中文", 6, 4]], JSON.stringify(ops));
});

test("r18: Tab in a PPTX table cell is no undo step: two undos take back the typing on both sides of it", async () => {
  const box = (sh: string, o: number) => ({ tg: "box", sl: 0, sh, s: { a: { p: 0, o }, b: { p: 0, o } } });
  const ops = await opsOf("pptx-003-table-units.pptx", "pptx", [
    ev({ t: "p", sl: 0, sh: "3@0,0" }),
    ev({ t: "i", it: "insertText", d: "a", ...box("3@0,0", 4) }),
    ev({ t: "k", k: "Tab", m: "", ...box("3@0,0", 5) }),
    ev({ t: "i", it: "insertText", d: "b", ...box("3@0,0", 0) }),
    ev({ t: "i", it: "insertText", d: "c", ...box("3@0,0", 1) }),
    ev({ t: "c", m: "undo", a: [] }),
    ev({ t: "c", m: "undo", a: [] }),
  ]);
  const undos = ops.filter((o) => o.k === "undo").map((o) => (o as { d?: number }).d);
  assert.deepEqual(undos, [1, 0], JSON.stringify(ops));
});

test("r18: a mark on the state an undo went back to (no step left) is checked, not a crash", async () => {
  const orig = rd(`${FIX}docx-001-type-scale.docx`);
  const events = [
    caret(6, 0),
    ev({ t: "k", k: "a", m: "", tg: "docx", sl: 0 }),
    ev({ t: "i", it: "insertText", d: "a", tg: "docx", sl: 0 }),
    // An unmodelled shortcut: the history from here is unsure, so the undo after it marks what it touches.
    ev({ t: "k", k: "q", m: "c", tg: "docx", sl: 0 }),
    ev({ t: "c", m: "undo", a: [] }),
  ];
  const log = `[input]#input-log{${events.map((e) => encodeURIComponent(JSON.stringify(e))).join(",")}}`;
  const rows = await checkRoundtrip(orig, orig, { edits: [parseEdit(log)], reopen: false, scratch: process.env.TMPDIR ?? "/tmp" });
  const l14 = rows.find((r) => r.id.startsWith("L14"))!;
  assert.notEqual(l14.status, "FAIL", l14.detail);
  assert.match(l14.detail, /not followed/);
});
