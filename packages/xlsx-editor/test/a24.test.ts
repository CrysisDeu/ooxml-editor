// a24: keyAs counts repeated sibling keys once per parent (POI 57893-many-merges.xlsx: a row insert
// over 10 000 merged areas took over 57 minutes in keyAs, quadratic). The running count must give
// the same keys as counting from the start, in document order and out of it.
import { test } from "node:test";
import assert from "node:assert/strict";
import { indexXml } from "@ooxml-editor/opc-patch";
import { keyAs } from "../src/declare.js";

const X = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"';
const sheet = (refs: string[]) => `<worksheet ${X}><sheetData/><mergeCells count="${refs.length}">${refs.map((r) => `<mergeCell ref="${r}"/>`).join("")}</mergeCells></worksheet>`;

test("a24: keyAs gives repeated keys their #n in document order, also after a planned change", () => {
  const idx = indexXml(sheet(["A1:B1", "A2:B2", "A1:B1", "C1:D1", "A1:B1"]));
  const cells = idx.elements.filter((e) => e.name === "mergeCell");
  // Plan: the second becomes a third copy of A1:B1, the fourth is removed.
  const tags = ['<mergeCell ref="A1:B1"/>', '<mergeCell ref="A1:B1"/>', '<mergeCell ref="A1:B1"/>', null, '<mergeCell ref="A1:B1"/>'];
  const planned = new Map<number, string | null>();
  const got: (string | null)[] = [];
  cells.forEach((c, i) => {
    planned.set(c.index, tags[i]!);
    got.push(tags[i] === null ? null : keyAs(idx, c, tags[i]!, planned));
  });
  assert.deepEqual(got, ["merge:A1:B1", "merge:A1:B1#1", "merge:A1:B1#2", null, "merge:A1:B1#3"]);
  // Out of order (the first again, after the rest): counted from the start, the same answer.
  assert.equal(keyAs(idx, cells[2]!, tags[2]!, planned), "merge:A1:B1#2");
  assert.equal(keyAs(idx, cells[0]!, tags[0]!, planned), "merge:A1:B1");
});

test("a24: keyAs over 10 000 siblings is linear, not quadratic", () => {
  const refs = Array.from({ length: 10_000 }, (_, i) => `A${2 * i + 1}:B${2 * i + 1}`);
  const idx = indexXml(sheet(refs));
  const planned = new Map<number, string | null>();
  const t0 = performance.now();
  let last: string | null = null;
  for (const c of idx.elements.filter((e) => e.name === "mergeCell")) {
    const tag = `<mergeCell ref="${c.attributes.ref!.replace(/\d+/g, (n) => String(Number(n) + 2))}"/>`;
    planned.set(c.index, tag);
    last = keyAs(idx, c, tag, planned);
  }
  assert.equal(last, "merge:A20001:B20001");
  assert.ok(performance.now() - t0 < 5_000, `took ${Math.round(performance.now() - t0)} ms`);
});
