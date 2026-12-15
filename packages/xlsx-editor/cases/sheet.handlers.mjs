// Handlers for the XLSX command case tables in docs/stories/xlsx.md (Home, Insert, Page Layout,
// Formulas, Data, Review and View commands, typing values). Each case starts from a small sheet
// (B1:D6: a header row Name / Qty / Price, five rows of data) in one of the contexts below, runs
// the row's steps through the editor's own XlsxEditSession (the calls the browser UI makes), and
// checks the bytes the editor saves.
//
// The selection a step acts on is the context's target (C2 alone, or the block C2:D4). Steps:
//   bold | italic | underline | font-name "Arial" | font-size 14 | font-color RRGGBB
//   fill RRGGBB | no-fill | border all|outer|none | halign left|center|right | valign top|center|bottom
//   wrap | indent N | numfmt general|number2|percent|date | clear-rest | merge | unmerge | painter
//   delete | type "text" | paste "tsv" | font-grow | font-shrink | autosum | fill-down | fill-right
//   insert-rows | delete-rows | insert-cols | delete-cols      (as many as the selection spans)
//   col-width N | row-height N | autofit-cols | autofit-rows | hide-rows | unhide-rows | hide-cols | unhide-cols
//   sort-asc | sort-desc   (the data B1:D6 by Qty, header row kept)
//   filter-on | filter-off | filter-qty N (show only rows whose Qty is N) | clear-filter
//   freeze | unfreeze | dropdown "a,b,c" | dropdown-remove | note "text" | note-edit "text" | note-delete
//   replace "find" "with" | undo | redo | rename "name" | add-sheet | move-first | in-target "text" (type into the target's top-left)
// Checks:
//   bold | italic | underline | font name=Arial|size=14|color=FFRRGGBB | fill FFRRGGBB|none
//   border all|outer|none | align horizontal=center|vertical=top|wrap=true|indent=N | numfmt ID
//   merged | not-merged | top-left "text" | top-left-formula "SUM(" | autosum-cell | cleared | values-kept | formulas-right | lossless | undo-all
//   col-width N | row-height N | rows-hidden | rows-shown | cols-hidden | cols-shown | best-fit
//   frozen | not-frozen | filter-on | filter-off | rows-filtered | dropdown "a,b,c" | no-dropdown
//   note "text" | no-note | sorted asc|desc | moved-down | moved-right | gone-up | sheet-named "name" | sheets N
import assert from "node:assert/strict";

let D, A1, WB;
async function mods() {
  if (!D) {
    D = await import("./story-driver.mjs");
    await D.load();
    A1 = await import("../dist/src/a1.js");
    WB = await import("../dist/src/workbook.js");
  }
}

const DATA = [
  ["Name", "Qty", "Price"],
  ["a", "5", "10"],
  ["b", "3", "20"],
  ["c", "8", "30"],
  ["d", "1", "40"],
  ["e", "4", "50"],
];
function rangeOf(a) {
  const [x, y = x] = a.split(":").map((p) => A1.parseA1(p));
  return { top: x.row, left: x.col, bottom: y.row, right: y.col };
}
const cellsOf = (r) => {
  const out = [];
  for (let row = r.top; row <= r.bottom; row++) for (let col = r.left; col <= r.right; col++) out.push(A1.toA1({ row, col }));
  return out;
};

async function step(st, fn) {
  st.before = st.s.bytes;
  st.last = await fn();
  st.steps++;
}

async function base(sheet = "Sheet1") {
  const s = await D.openSession(await D.blank());
  await s.paste(sheet, "B1", DATA.map((r) => r.join("\t")).join("\n"));
  return s;
}

/** Starting states: where the selection is and what is around it. */
const CONTEXTS = {
  cell: async () => ({ s: await base(), sheet: "Sheet1", target: "C2" }),
  range: async () => ({ s: await base(), sheet: "Sheet1", target: "C2:D4" }),
  merged: async () => {
    const s = await base();
    for (const r of ["D2", "C3", "D3"]) await s.edit("Sheet1", r, "");
    await s.merge("Sheet1", rangeOf("C2:D3"));
    return { s, sheet: "Sheet1", target: "C2:D3" };
  },
  filtered: async () => {
    const s = await base();
    await s.autoFilter("Sheet1", rangeOf("B1:D6"));
    await s.filterColumn("Sheet1", 2, ["a", "c", "e"]);
    return { s, sheet: "Sheet1", target: "C2:D4" };
  },
  "formulas-in": async () => {
    const s = await base();
    await s.edit("Sheet1", "F2", "=SUM(C2:D4)");
    await s.edit("Sheet1", "F3", "=C2*2");
    await s.edit("Sheet2", "A1", "=Sheet1!C3+1");
    return { s, sheet: "Sheet1", target: "C2:D4" };
  },
  "other-sheet": async () => ({ s: await base("Sheet2"), sheet: "Sheet2", target: "C2:D4" }),
  frozen: async () => {
    const s = await base();
    await s.freeze("Sheet1", 1, 1);
    return { s, sheet: "Sheet1", target: "C2:D4" };
  },
  "hidden-row": async () => {
    const s = await base();
    await s.setRowsHidden("Sheet1", 5, 5, true);
    return { s, sheet: "Sheet1", target: "C2:D4" };
  },
};

async function setup(_env, _row, name) {
  await mods();
  const st = await CONTEXTS[name]();
  st.name = name;
  st.t = rangeOf(st.target);
  st.origin = st.s.bytes;
  st.start = await snapshot(st.s.bytes);
  st.steps = 0;
  return st;
}
export const contexts = Object.fromEntries(Object.keys(CONTEXTS).map((k) => [k, { setup, teardown: (st) => st.s.dispose() }]));

/** Every cell value of every sheet: "Sheet!A1" -> {type, value, f}. */
async function snapshot(bytes) {
  const wb = await WB.readWorkbook(await (await import("@ooxml-editor/opc-patch")).openPackage(bytes));
  const out = new Map();
  for (const sh of wb.sheets) for (const c of sh.cells.values()) out.set(`${sh.name}!${c.ref}`, { ...WB.cachedValue(c, wb.sst), f: c.f?.text ?? null });
  return { wb, cells: out };
}
const arg1 = (a) => (a.trim().startsWith('"') ? JSON.parse(a.trim()) : a.trim());
const args2 = (a) => [...a.matchAll(/"((?:\\.|[^"\\])*)"/g)].map((m) => JSON.parse(`"${m[1]}"`));
const tl = (st) => A1.toA1({ row: st.t.top, col: st.t.left });
const rows = (st) => st.t.bottom - st.t.top + 1;
const cols = (st) => st.t.right - st.t.left + 1;

export const actions = {
  bold: (st) => step(st, () => st.s.setStyle(st.sheet, st.t, { bold: true })),
  italic: (st) => step(st, () => st.s.setStyle(st.sheet, st.t, { italic: true })),
  underline: (st) => step(st, () => st.s.setStyle(st.sheet, st.t, { font: { underline: true } })),
  "font-name": (st, a) => step(st, () => st.s.setStyle(st.sheet, st.t, { font: { name: arg1(a) } })),
  "font-size": (st, a) => step(st, () => st.s.setStyle(st.sheet, st.t, { font: { size: Number(a) } })),
  "font-color": (st, a) => step(st, () => st.s.setStyle(st.sheet, st.t, { font: { color: "FF" + a.trim() } })),
  fill: (st, a) => step(st, () => st.s.setStyle(st.sheet, st.t, { fill: "FF" + a.trim() })),
  "no-fill": (st) => step(st, () => st.s.setStyle(st.sheet, st.t, { fill: null })),
  border: (st, a) => step(st, () => st.s.setStyle(st.sheet, st.t, { border: { preset: a.trim(), style: "thin", color: "FF000000" } })),
  halign: (st, a) => step(st, () => st.s.setStyle(st.sheet, st.t, { align: { horizontal: a.trim() } })),
  valign: (st, a) => step(st, () => st.s.setStyle(st.sheet, st.t, { align: { vertical: a.trim() } })),
  wrap: (st) => step(st, () => st.s.setStyle(st.sheet, st.t, { align: { wrap: true } })),
  indent: (st, a) => step(st, () => st.s.setStyle(st.sheet, st.t, { align: { indent: Number(a) } })),
  numfmt: (st, a) => step(st, () => st.s.setStyle(st.sheet, st.t, { format: a.trim() })),
  merge: (st) => step(st, () => st.s.merge(st.sheet, st.t)),
  /** Clear every selected cell but the upper-left one (Excel would ask to drop those values). */
  async "clear-rest"(st) {
    for (const r of cellsOf(st.t).slice(1)) if ((await D.savedCell(st.s.bytes, st.sheet, r)).type !== "empty") await step(st, () => st.s.edit(st.sheet, r, ""));
  },
  unmerge: (st) => step(st, () => st.s.unmerge(st.sheet, st.t)),
  async painter(st) {
    await step(st, () => st.s.setStyle(st.sheet, rangeOf("B1"), { bold: true, fill: "FFFFFF00" }));
    await step(st, () => st.s.copyFormat(st.sheet, rangeOf("B1"), st.t));
  },
  async delete(st) {
    for (const r of cellsOf(st.t)) await step(st, () => st.s.edit(st.sheet, r, ""));
  },
  /** Paste tab-separated text with its top-left at the selection's top-left. */
  paste: (st, a) => step(st, () => st.s.paste(st.sheet, tl(st), arg1(a))),
  /** Home > Increase / Decrease Font Size: the next size in Excel's list from the top-left cell's size. */
  "font-grow": (st) => fontStep(st, 1),
  "font-shrink": (st) => fontStep(st, -1),
  /**
   * AutoSum as Excel documents it, in the empty cell under the selection's column of data (row 7):
   * SUM of the numbers right above it, else left of it.
   */
  async autosum(st) {
    st.autosumAt = A1.toA1({ row: 7, col: st.t.left });
    const a = A1.parseA1(st.autosumAt);
    const num = async (r, c) => r >= 1 && c >= 1 && (await D.savedCell(st.s.bytes, st.sheet, A1.toA1({ row: r, col: c }))).type === "number";
    let range = null;
    for (const [dr, dc] of [[-1, 0], [0, -1]]) {
      let r = a.row + dr, c = a.col + dc, k = 0;
      while (await num(r, c)) (r += dr), (c += dc), k++;
      if (k) {
        range = `${A1.toA1({ row: r - dr, col: c - dc })}:${A1.toA1({ row: a.row + dr, col: a.col + dc })}`;
        break;
      }
    }
    await step(st, () => st.s.edit(st.sheet, st.autosumAt, range ? `=SUM(${range})` : "=SUM()"));
  },
  "in-target": (st, a) => step(st, () => st.s.edit(st.sheet, tl(st), arg1(a))),
  type: (st, a) => step(st, () => st.s.edit(st.sheet, tl(st), arg1(a))),
  "fill-down": (st) => step(st, () => st.s.fill(st.sheet, st.t, "down")),
  "fill-right": (st) => step(st, () => st.s.fill(st.sheet, st.t, "right")),
  "insert-rows": (st) => step(st, () => st.s.structural({ axis: "row", sheet: st.sheet, at: st.t.top, count: rows(st), delete: false })),
  "delete-rows": (st) => step(st, () => st.s.structural({ axis: "row", sheet: st.sheet, at: st.t.top, count: rows(st), delete: true })),
  "insert-cols": (st) => step(st, () => st.s.structural({ axis: "col", sheet: st.sheet, at: st.t.left, count: cols(st), delete: false })),
  "delete-cols": (st) => step(st, () => st.s.structural({ axis: "col", sheet: st.sheet, at: st.t.left, count: cols(st), delete: true })),
  "col-width": (st, a) => step(st, () => st.s.setColumnWidth(st.sheet, st.t.left, st.t.right, Number(a))),
  "row-height": (st, a) => step(st, () => st.s.setRowHeight(st.sheet, st.t.top, st.t.bottom, Number(a))),
  "autofit-cols": (st) => step(st, () => st.s.autoFitColumns(st.sheet, st.t.left, st.t.right)),
  "autofit-rows": (st) => step(st, () => st.s.autoFitRows(st.sheet, st.t.top, st.t.bottom)),
  "hide-rows": (st) => step(st, () => st.s.setRowsHidden(st.sheet, st.t.top, st.t.bottom, true)),
  "unhide-rows": (st) => step(st, () => st.s.setRowsHidden(st.sheet, st.t.top, st.t.bottom, false)),
  "hide-cols": (st) => step(st, () => st.s.setColumnsHidden(st.sheet, st.t.left, st.t.right, true)),
  "unhide-cols": (st) => step(st, () => st.s.setColumnsHidden(st.sheet, st.t.left, st.t.right, false)),
  "sort-asc": (st) => step(st, () => st.s.sort(st.sheet, rangeOf("B1:D6"), { col: 3, header: true })),
  "sort-desc": (st) => step(st, () => st.s.sort(st.sheet, rangeOf("B1:D6"), { col: 3, header: true, descending: true })),
  "filter-on": (st) => step(st, () => st.s.autoFilter(st.sheet, rangeOf("B1:D6"))),
  "filter-off": (st) => step(st, () => st.s.autoFilter(st.sheet, null)),
  async "filter-qty"(st, a) {
    if (!(await st.s.filterRangeOf(st.sheet))) await step(st, () => st.s.autoFilter(st.sheet, rangeOf("B1:D6")));
    await step(st, () => st.s.filterColumn(st.sheet, 3, [a.trim()]));
  },
  "clear-filter": (st) => step(st, () => st.s.clearFilters(st.sheet)),
  freeze: (st) => step(st, () => st.s.freeze(st.sheet, st.t.top - 1, st.t.left - 1)),
  unfreeze: (st) => step(st, () => st.s.freeze(st.sheet, 0, 0)),
  dropdown: (st, a) => step(st, () => st.s.addValidation(st.sheet, st.t, arg1(a))),
  "dropdown-remove": (st) => step(st, () => st.s.removeValidation(st.sheet, tl(st))),
  note: (st, a) => step(st, () => st.s.note(st.sheet, { kind: "add", ref: tl(st), text: arg1(a), author: "Tester" })),
  "note-edit": (st, a) => step(st, () => st.s.note(st.sheet, { kind: "edit", ref: tl(st), text: arg1(a) })),
  "note-delete": (st) => step(st, () => st.s.note(st.sheet, { kind: "delete", ref: tl(st) })),
  async replace(st, a) {
    const [f, w] = args2(a);
    await step(st, async () => {
      const r = await st.s.replaceAll(st.sheet, f, w);
      st.replaced = r.replaced;
      return r;
    });
  },
  undo: async (st) => assert.ok(await st.s.undo(), "nothing to undo"),
  redo: async (st) => assert.ok(await st.s.redo(), "nothing to redo"),
  rename: (st, a) =>
    step(st, async () => {
      const r = await st.s.sheetAction({ kind: "rename", sheet: st.sheet, to: arg1(a) });
      st.renamed = { from: st.sheet, to: arg1(a) };
      st.sheet = arg1(a);
      return r;
    }),
  "add-sheet": (st) => step(st, () => st.s.sheetAction({ kind: "add" })),
  "move-first": (st) => step(st, () => st.s.sheetAction({ kind: "move", sheet: "Sheet2", to: 0 })),
};

const SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];
async function fontStep(st, dir) {
  const s = await D.openSession(st.s.bytes);
  const now = (await s.cellFormat(st.sheet, tl(st)))?.font?.size ?? 11;
  s.dispose();
  const next = dir > 0 ? SIZES.find((x) => x > now) ?? now : [...SIZES].reverse().find((x) => x < now) ?? now;
  await step(st, () => st.s.setStyle(st.sheet, st.t, { font: { size: next } }));
}

// ---- checks ---------------------------------------------------------------------------------
async function fresh(st) {
  return D.openSession(st.s.bytes);
}
async function styleXml(st) {
  const opc = await import("@ooxml-editor/opc-patch");
  const pkg = await opc.openPackage(st.s.bytes);
  const wb = await WB.readWorkbook(pkg);
  const xml = await pkg.readText(wb.stylesPart);
  // Each <xf>/<border> element of a list, in order (an element is self-closed or has a body).
  const sect = (list, el) => (new RegExp(`<${list}\\b[^>]*>([\\s\\S]*?)</${list}>`).exec(xml)?.[1] ?? "").match(new RegExp(`<${el}\\b(?:[^>]*/>|[\\s\\S]*?</${el}>)`, "g")) ?? [];
  const xfs = sect("cellXfs", "xf");
  const borders = sect("borders", "border");
  const sheet = wb.sheets.find((s) => s.name === st.sheet);
  return { wb, sheet, xfs, borders, xf: (ref) => xfs[sheet.cells.get(ref)?.s ?? 0] ?? "" };
}
const each = async (st, fn) => {
  for (const r of cellsOf(st.t)) await fn(r);
};
async function sheetXml(st) {
  const opc = await import("@ooxml-editor/opc-patch");
  const pkg = await opc.openPackage(st.s.bytes);
  const wb = await WB.readWorkbook(pkg);
  const sh = wb.sheets.find((s) => s.name === st.sheet);
  return { xml: await pkg.readText(sh.part), sh, wb };
}
const rowAttr = (xml, r, a) => new RegExp(`<row r="${r}"[^>]*\\b${a}="([^"]*)"`).exec(xml)?.[1];
const colOf = (xml, c) => [...xml.matchAll(/<col\b[^>]*>/g)].map((m) => m[0]).find((t) => Number(/min="(\d+)"/.exec(t)[1]) <= c && Number(/max="(\d+)"/.exec(t)[1]) >= c) ?? "";

export const expects = {
  async bold(st) {
    const s = await fresh(st);
    await each(st, async (r) => assert.equal((await s.fontFlags(st.sheet, r)).bold, true, `${r} not bold`));
    s.dispose();
  },
  async italic(st) {
    const s = await fresh(st);
    await each(st, async (r) => assert.equal((await s.fontFlags(st.sheet, r)).italic, true, `${r} not italic`));
    s.dispose();
  },
  async underline(st) {
    const s = await fresh(st);
    await each(st, async (r) => assert.equal((await s.cellFormat(st.sheet, r)).font.underline, true, `${r} not underlined`));
    s.dispose();
  },
  async font(st, a) {
    const [k, v] = a.trim().split("=");
    const s = await fresh(st);
    await each(st, async (r) => assert.equal(String((await s.cellFormat(st.sheet, r)).font[k]), v, `${r} font ${k}`));
    s.dispose();
  },
  async fill(st, a) {
    const want = a.trim() === "none" ? null : a.trim();
    const s = await fresh(st);
    await each(st, async (r) => assert.equal((await s.cellFormat(st.sheet, r)).fill, want, `${r} fill`));
    s.dispose();
  },
  async align(st, a) {
    const [k, v] = a.trim().split("=");
    const s = await fresh(st);
    await each(st, async (r) => assert.equal(String((await s.cellFormat(st.sheet, r)).align[k]), v, `${r} ${k}`));
    s.dispose();
  },
  async numfmt(st, a) {
    const x = await styleXml(st);
    await each(st, async (r) => assert.equal(/numFmtId="(\d+)"/.exec(x.xf(r))?.[1] ?? "0", a.trim(), `${r} number format`));
  },
  async border(st, a) {
    const x = await styleXml(st);
    const sides = (r) => {
      const b = x.borders[Number(/borderId="(\d+)"/.exec(x.xf(r))?.[1] ?? 0)] ?? "";
      return Object.fromEntries(["left", "right", "top", "bottom"].map((s) => [s, new RegExp(`<${s}\\b[^>]*\\bstyle="`).test(b)]));
    };
    await each(st, async (r) => {
      const p = A1.parseA1(r);
      const got = sides(r);
      const edge = { left: p.col === st.t.left, right: p.col === st.t.right, top: p.row === st.t.top, bottom: p.row === st.t.bottom };
      for (const s of ["left", "right", "top", "bottom"]) {
        const want = a.trim() === "all" ? true : a.trim() === "none" ? false : edge[s];
        assert.equal(got[s], want, `${r} ${s} border`);
      }
    });
  },
  async merged(st) {
    const { sh } = await sheetXml(st);
    assert.ok(sh.merges.some((m) => m.top === st.t.top && m.left === st.t.left && m.bottom === st.t.bottom && m.right === st.t.right), `${st.target} not merged`);
  },
  async "not-merged"(st) {
    const { sh } = await sheetXml(st);
    assert.ok(!sh.merges.some((m) => m.top <= st.t.bottom && m.bottom >= st.t.top && m.left <= st.t.right && m.right >= st.t.left), `${st.target} still merged`);
  },
  async "top-left"(st, a) {
    const v = await D.savedCell(st.s.bytes, st.sheet, tl(st));
    assert.equal(String(v.value ?? ""), arg1(a), `${tl(st)}`);
  },
  /** The top-left cell holds a formula whose text contains the given text. */
  async "top-left-formula"(st, a) {
    const v = await D.savedCell(st.s.bytes, st.sheet, tl(st));
    assert.ok(v.f && v.f.text.toUpperCase().includes(arg1(a).toUpperCase()), `${tl(st)} holds ${v.f ? "=" + v.f.text : JSON.stringify(v.value)}`);
  },
  /** The AutoSum cell holds a SUM formula (its value: formulas-right). */
  async "autosum-cell"(st) {
    const v = await D.savedCell(st.s.bytes, st.sheet, st.autosumAt);
    assert.ok(v.f && /^SUM\(/i.test(v.f.text), `${st.autosumAt} holds ${v.f ? "=" + v.f.text : JSON.stringify(v.value)}`);
    assert.equal(v.type, "number", `${st.autosumAt} = ${JSON.stringify(v.value)}`);
  },
  async cleared(st) {
    for (const r of cellsOf(st.t)) {
      const v = await D.savedCell(st.s.bytes, st.sheet, r);
      assert.equal(v.type, "empty", `${r} still holds ${JSON.stringify(v.value)}`);
    }
  },
  /** Every value the steps did not mean to change is as it was (formula results may move). */
  async "values-kept"(st) {
    const now = await snapshot(st.s.bytes);
    for (const [k, v] of st.start.cells) {
      if (v.f) continue;
      const [sh, ref] = k.split("!");
      const n = now.cells.get(`${st.renamed && sh === st.renamed.from ? st.renamed.to : sh}!${ref}`);
      assert.deepEqual(n ? { type: n.type, value: n.value } : { type: "empty", value: null }, { type: v.type, value: v.value }, `${k} changed`);
    }
  },
  /** Every formula's saved value is what the engine computes when it opens the saved file afresh. */
  async "formulas-right"(st) {
    const m = await D.load();
    const snap = await snapshot(st.s.bytes);
    const cells = [...snap.cells].map(([k, v]) => ({ sheet: k.split("!")[0], ref: k.split("!")[1], formula: !!v.f }));
    const core = m.core.IronCalcCore.open(st.s.bytes, cells);
    try {
      const vals = core.values(cells.filter((c) => c.formula));
      for (const [k, v] of snap.cells) {
        if (!v.f || st.s.untrusted.has(k)) continue;
        const e = vals[k];
        // Both an error: the engine names some errors its own way (#ERROR! for #REF! in a reference).
        if (v.type === "error" && e.type === "error") continue;
        assert.deepEqual({ type: v.type, value: v.value }, { type: e.type, value: e.value }, `${k} =${v.f} saved ${JSON.stringify(v.value)}, the engine computes ${JSON.stringify(e.value)}`);
      }
    } finally {
      core.dispose();
    }
  },
  /** The last step changed only what it declared (the round-trip harness every editor test uses). */
  async lossless(st) {
    assert.ok(st.last?.editSet, "no step to check");
    const fails = await D.lossless(st.before, st.last);
    assert.deepEqual(fails.map((f) => `${f.rule ?? ""} ${f.detail ?? f.message ?? ""}`.trim()), []);
  },
  async "undo-all"(st) {
    for (let i = 0; i < st.steps; i++) await st.s.undo();
    assert.deepEqual(st.s.bytes, st.origin, "undo to the start does not give the starting file");
  },
  async "col-width"(st, a) {
    const { xml } = await sheetXml(st);
    for (let c = st.t.left; c <= st.t.right; c++) assert.equal(Number(/width="([\d.]+)"/.exec(colOf(xml, c))?.[1]), Number(a), `column ${c} width`);
  },
  async "row-height"(st, a) {
    const { xml } = await sheetXml(st);
    for (let r = st.t.top; r <= st.t.bottom; r++) assert.equal(Number(rowAttr(xml, r, "ht")), Number(a), `row ${r} height`);
  },
  async "best-fit"(st) {
    const { xml } = await sheetXml(st);
    for (let c = st.t.left; c <= st.t.right; c++) assert.match(colOf(xml, c), /bestFit="1"|customWidth="1"/, `column ${c} not fitted`);
  },
  async "rows-hidden"(st) {
    const { xml } = await sheetXml(st);
    for (let r = st.t.top; r <= st.t.bottom; r++) assert.equal(rowAttr(xml, r, "hidden"), "1", `row ${r} shown`);
  },
  async "rows-shown"(st) {
    const { xml } = await sheetXml(st);
    for (let r = st.t.top; r <= st.t.bottom; r++) assert.notEqual(rowAttr(xml, r, "hidden"), "1", `row ${r} hidden`);
  },
  async "cols-hidden"(st) {
    const { xml } = await sheetXml(st);
    for (let c = st.t.left; c <= st.t.right; c++) assert.match(colOf(xml, c), /hidden="1"/, `column ${c} shown`);
  },
  async "cols-shown"(st) {
    const { xml } = await sheetXml(st);
    for (let c = st.t.left; c <= st.t.right; c++) assert.doesNotMatch(colOf(xml, c), /hidden="1"/, `column ${c} hidden`);
  },
  async frozen(st) {
    const f = await st.s.frozen(st.sheet);
    assert.deepEqual(f, { rows: st.t.top - 1, cols: st.t.left - 1 });
  },
  async "not-frozen"(st) {
    assert.deepEqual(await st.s.frozen(st.sheet), { rows: 0, cols: 0 });
  },
  async "filter-on"(st) {
    assert.ok(await st.s.filterRangeOf(st.sheet), "no filter");
  },
  async "filter-off"(st) {
    assert.equal(await st.s.filterRangeOf(st.sheet), null, "the filter is still on");
  },
  /** Rows whose Qty is not the one filtered on are hidden, the others shown. */
  async "rows-filtered"(st, a) {
    const { xml, sh, wb } = await sheetXml(st);
    for (let r = 2; r <= 6; r++) {
      const c = sh.cells.get(`C${r}`);
      const q = c ? String(WB.cachedValue(c, wb.sst).value) : "";
      assert.equal(rowAttr(xml, r, "hidden") === "1", q !== a.trim(), `row ${r} (Qty ${q})`);
    }
  },
  async dropdown(st, a) {
    for (const r of cellsOf(st.t)) {
      const v = await st.s.validationAt(st.sheet, r);
      assert.ok(v, `${r} has no list`);
      assert.match(JSON.stringify(v), new RegExp(arg1(a).split(",")[0]), `${r} list`);
    }
  },
  async "no-dropdown"(st) {
    assert.equal(await st.s.validationAt(st.sheet, tl(st)), null);
  },
  async note(st, a) {
    assert.equal((await st.s.notes(st.sheet)).get(tl(st)), arg1(a));
  },
  async "no-note"(st) {
    assert.equal((await st.s.notes(st.sheet)).has(tl(st)), false);
  },
  /** Qty (column C, rows 2-6) in order, each row's Name and Price moved with it. */
  async sorted(st, a) {
    const pairs = [];
    for (let r = 2; r <= 6; r++) {
      const b = await D.savedCell(st.s.bytes, st.sheet, `B${r}`);
      const c = await D.savedCell(st.s.bytes, st.sheet, `C${r}`);
      const d = await D.savedCell(st.s.bytes, st.sheet, `D${r}`);
      pairs.push([b.value, c.value, d.value]);
    }
    const q = pairs.map((p) => Number(p[1]));
    const want = [...q].sort((x, y) => (a.trim() === "desc" ? y - x : x - y));
    assert.deepEqual(q, want, `Qty ${q.join(",")}`);
    const orig = new Map(DATA.slice(1).map((r) => [r[0], [Number(r[1]), Number(r[2])]]));
    for (const p of pairs) if (orig.has(p[0]) && typeof p[1] === "number" && typeof p[2] === "number" && st.name !== "merged") assert.deepEqual([p[1], p[2]], orig.get(p[0]), `row of ${p[0]} split`);
    const h = await D.savedCell(st.s.bytes, st.sheet, "C1");
    assert.equal(h.value, "Qty", "the header moved");
  },
  async "moved-down"(st) {
    const r = await D.savedCell(st.s.bytes, st.sheet, A1.toA1({ row: st.t.top + rows(st), col: st.t.left }));
    const was = st.start.cells.get(`${st.sheet}!${tl(st)}`);
    assert.deepEqual({ type: r.type, value: r.value }, { type: was?.type ?? "empty", value: was?.value ?? null });
  },
  async "moved-right"(st) {
    const r = await D.savedCell(st.s.bytes, st.sheet, A1.toA1({ row: st.t.top, col: st.t.left + cols(st) }));
    const was = st.start.cells.get(`${st.sheet}!${tl(st)}`);
    assert.deepEqual({ type: r.type, value: r.value }, { type: was?.type ?? "empty", value: was?.value ?? null });
  },
  /** After deleting the selection's rows, the row below it is where the selection was. */
  async "gone-up"(st) {
    const r = await D.savedCell(st.s.bytes, st.sheet, tl(st));
    const was = st.start.cells.get(`${st.sheet}!${A1.toA1({ row: st.t.bottom + 1, col: st.t.left })}`);
    assert.deepEqual({ type: r.type, value: r.value }, { type: was?.type ?? "empty", value: was?.value ?? null });
  },
  async "gone-left"(st) {
    const r = await D.savedCell(st.s.bytes, st.sheet, tl(st));
    const was = st.start.cells.get(`${st.sheet}!${A1.toA1({ row: st.t.top, col: st.t.right + 1 })}`);
    assert.deepEqual({ type: r.type, value: r.value }, { type: was?.type ?? "empty", value: was?.value ?? null });
  },
  /** Fill down / right: every cell of the selection holds the first row's (column's) value. */
  async "filled-down"(st) {
    for (let c = st.t.left; c <= st.t.right; c++) {
      const top = await D.savedCell(st.s.bytes, st.sheet, A1.toA1({ row: st.t.top, col: c }));
      for (let r = st.t.top + 1; r <= st.t.bottom; r++) {
        const v = await D.savedCell(st.s.bytes, st.sheet, A1.toA1({ row: r, col: c }));
        assert.deepEqual([v.type, v.value], [top.type, top.value], `${A1.toA1({ row: r, col: c })}`);
      }
    }
  },
  async "filled-right"(st) {
    for (let r = st.t.top; r <= st.t.bottom; r++) {
      const first = await D.savedCell(st.s.bytes, st.sheet, A1.toA1({ row: r, col: st.t.left }));
      for (let c = st.t.left + 1; c <= st.t.right; c++) {
        const v = await D.savedCell(st.s.bytes, st.sheet, A1.toA1({ row: r, col: c }));
        assert.deepEqual([v.type, v.value], [first.type, first.value], `${A1.toA1({ row: r, col: c })}`);
      }
    }
  },
  async "all-rows-shown"(st) {
    const { xml } = await sheetXml(st);
    for (let r = 2; r <= 6; r++) assert.notEqual(rowAttr(xml, r, "hidden"), "1", `row ${r} hidden`);
  },
  async "not-bold"(st) {
    const s = await fresh(st);
    await each(st, async (r) => assert.equal((await s.fontFlags(st.sheet, r)).bold, false, `${r} bold`));
    s.dispose();
  },
  /** What the top-left cell of the selection stores: `stored number 0.5`, `stored text "3/4"`, `stored bool true`. */
  async stored(st, a) {
    const m = /^(\w+)\s+([\s\S]*)$/.exec(a.trim());
    const v = await D.savedCell(st.s.bytes, st.sheet, tl(st));
    assert.equal(v.type, m[1], `${tl(st)} holds ${v.type} ${JSON.stringify(v.value)}`);
    if (m[1] === "number") assert.ok(Math.abs(v.value - Number(m[2])) <= Math.abs(Number(m[2])) * 1e-12 + 1e-9, `${tl(st)} holds ${v.value}, not ${m[2]}`);
    else if (m[1] === "bool") assert.equal(v.value, m[2] === "true");
    else assert.equal(v.value, arg1(m[2]));
  },
  async "sheet-named"(st, a) {
    assert.ok((await st.s.sheetNames()).includes(arg1(a)));
  },
  async sheets(st, a) {
    assert.equal((await st.s.sheetNames()).length, Number(a));
  },
  async replaced(st, a) {
    assert.equal(st.replaced, Number(a));
  },
};
