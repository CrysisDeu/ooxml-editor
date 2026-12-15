// s1 property tests (docs/stories/properties.md): random edit sequences through the real
// XLSX session on public fixtures. After every step the round-trip harness (L1-L7, L11-L13;
// L8-L10 need LibreOffice and a browser, the e2e runs them) must PASS with the step's own
// declaration, and every cell reference in the file must stay valid. At the end, undo back
// to the start gives the original bytes, redo gives the last bytes again, and saving our own
// output again changes no byte. fast-check (MIT) draws the sequences from a fixed seed, so a
// run is repeatable; OOXML_FC_SEED and OOXML_FC_RUNS widen it.
//
// Review 13, finding 9: every step is also checked against a model of the expected result, the
// sheet's merged ranges: a merge adds its range, an unmerge removes the ranges it touches, undo
// and redo step through the models, a row or column insert or delete re-reads them (shortcut: how
// a structural step moves merges is checked by the harness and referencesValid, not modelled). The
// review's seeded bug (a merge one column wider, evidence/seed13.sh S3) must be found.
//
// Review 14, finding 11: the model also holds the cells' values (a typed number is a number cell
// with that value, a text is that text, a formula keeps a formula), and a row or column insert or
// delete moves the model's merges and cells by itself instead of re-reading the result. The review's
// seeds T4 (a typed number stored as text) and T5 (a row or column insert leaves the merges where they
// were) run through the same property on a seeded copy of the built editor and must be found.
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { test } from "node:test";
import assert from "node:assert/strict";
import fc from "fast-check";
import { indexXml, openPackage } from "@ooxml-editor/opc-patch";
import { checkRoundtrip } from "@ooxml-editor/roundtrip-harness/dist/src/check.js";
import { InputRecorder, XLSX_READS } from "@ooxml-editor/input-recorder";
import { XlsxEditSession, type EditResult } from "../src/session.js";
import { RefusedEdit } from "../src/refused.js";
import { InProcessEngine, CORPUS, read, exists } from "./helpers.js";

const SEED = Number(process.env.OOXML_FC_SEED ?? 20261211);
const RUNS = Number(process.env.OOXML_FC_RUNS ?? 6);
const FILES = ["xlsx-012-formulas-names.xlsx", "xlsx-003-merged-cells-widths.xlsx", "xlsx-014-sheets-tabs.xlsx", "xlsx-001-number-formats.xlsx"].map((f) => `${CORPUS}/${f}`);

type Range = { top: number; left: number; bottom: number; right: number };
type Cmd =
  | { k: "edit"; row: number; col: number; input: string }
  | { k: "rows" | "cols"; at: number; count: number; del: boolean }
  | { k: "style"; r: Range; what: "bold" | "italic" | "fill" }
  | { k: "merge" | "unmerge"; r: Range }
  | { k: "undo" | "redo" };

const A1 = (row: number, col: number) => {
  let s = "";
  for (let c = col; c > 0; c = Math.floor((c - 1) / 26)) s = String.fromCharCode(65 + ((c - 1) % 26)) + s;
  return `${s}${row}`;
};
const range = fc.record({ top: fc.integer({ min: 1, max: 14 }), left: fc.integer({ min: 1, max: 8 }), h: fc.integer({ min: 0, max: 2 }), w: fc.integer({ min: 0, max: 2 }) }).map(({ top, left, h, w }) => ({ top, left, bottom: top + h, right: left + w }));
const input = fc.oneof(
  fc.integer({ min: -100000, max: 100000 }).map(String),
  fc.double({ min: -1e6, max: 1e6, noNaN: true, noDefaultInfinity: true }).map((d) => String(Math.round(d * 1000) / 1000)),
  fc.string({ unit: fc.constantFrom("a", "Z", " ", "&", "<", ">", "\"", "'", "中", "文", "é", "1") , minLength: 1, maxLength: 8 }),
  fc.constantFrom("=SUM(C7:C8)", "=A1*2", "=B2&\"x\"", "15%", "", "TRUE", "=1/0"),
);
const cmd: fc.Arbitrary<Cmd> = fc.oneof(
  { weight: 5, arbitrary: fc.record({ k: fc.constant("edit" as const), row: fc.integer({ min: 1, max: 16 }), col: fc.integer({ min: 1, max: 9 }), input }) },
  { weight: 2, arbitrary: fc.record({ k: fc.constantFrom("rows" as const, "cols" as const), at: fc.integer({ min: 1, max: 14 }), count: fc.integer({ min: 1, max: 2 }), del: fc.boolean() }) },
  { weight: 2, arbitrary: fc.record({ k: fc.constant("style" as const), r: range, what: fc.constantFrom("bold" as const, "italic" as const, "fill" as const) }) },
  { weight: 1, arbitrary: fc.record({ k: fc.constantFrom("merge" as const, "unmerge" as const), r: range }) },
  { weight: 2, arbitrary: fc.record({ k: fc.constantFrom("undo" as const, "redo" as const) }) },
);

/** Every cell, row, merge and dimension reference of every worksheet is a valid A1 reference, in order and without overlap. */
async function referencesValid(bytes: Uint8Array): Promise<string[]> {
  const pkg = await openPackage(bytes);
  const out: string[] = [];
  const CELL = /^([A-Z]{1,3})([1-9][0-9]{0,6})$/;
  const colOf = (s: string) => [...s].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
  const local = (n: string) => n.slice(n.indexOf(":") + 1);
  for (const part of pkg.entries.map((e) => e.name).filter((n) => /^xl\/worksheets\/[^/]+\.xml$/.test(n))) {
    const idx = indexXml(await pkg.readText(part));
    let lastRow = 0;
    const merges: Range[] = [];
    for (const el of idx.elements) {
      const name = local(el.name);
      if (name === "row") {
        const r = el.attributes.r === undefined ? lastRow + 1 : Number(el.attributes.r);
        if (!(r > lastRow && r <= 1048576)) out.push(`${part}: row ${el.attributes.r} after ${lastRow}`);
        lastRow = r;
        let lastCol = 0;
        for (const c of idx.children(el).filter((x) => local(x.name) === "c")) {
          const ref = c.attributes.r;
          if (ref === undefined) {
            lastCol++;
            continue;
          }
          const m = CELL.exec(ref);
          if (!m) {
            out.push(`${part}: cell r="${ref}"`);
            continue;
          }
          const col = colOf(m[1]!);
          if (Number(m[2]) !== r) out.push(`${part}: cell ${ref} in row ${r}`);
          if (!(col > lastCol && col <= 16384)) out.push(`${part}: cell ${ref} after column ${lastCol}`);
          lastCol = col;
        }
      } else if (name === "mergeCell" || name === "dimension") {
        const ref = el.attributes.ref ?? "";
        const [a, b = a] = ref.split(":");
        const ma = CELL.exec(a ?? ""), mb = CELL.exec(b ?? "");
        if (!ma || !mb) {
          out.push(`${part}: ${name} ref="${ref}"`);
          continue;
        }
        const g: Range = { top: Number(ma[2]), left: colOf(ma[1]!), bottom: Number(mb[2]), right: colOf(mb[1]!) };
        if (g.top > g.bottom || g.left > g.right) out.push(`${part}: ${name} ref="${ref}" is reversed`);
        if (name === "mergeCell") {
          if (g.top === g.bottom && g.left === g.right) out.push(`${part}: mergeCell ${ref} is one cell`);
          for (const o of merges) if (!(o.bottom < g.top || g.bottom < o.top || o.right < g.left || g.right < o.left)) out.push(`${part}: mergeCell ${ref} overlaps another`);
          merges.push(g);
        }
      }
    }
  }
  return out;
}

async function failures(before: Uint8Array, r: EditResult): Promise<string[]> {
  const rows = await checkRoundtrip(before, r.bytes, { edits: r.editSet, added: r.addedParts ?? [], removed: r.removedParts ?? [], reopen: false, scratch: process.env.TMPDIR ?? "/tmp" });
  return rows.filter((x) => x.status === "FAIL").map((x) => `${x.id}: ${x.detail.slice(0, 300)}`);
}

/** The session calls a merge uses; the seeded-bug test swaps in a broken one. */
type Ops = { merge(s: XlsxEditSession, sheet: string, r: Range): Promise<EditResult> };
const OPS: Ops = { merge: (s, sheet, r) => s.merge(sheet, r) };

/** The worksheet part of the sheet named `sheet` (workbook, its relationships), or null. */
async function partOf(pkg: Awaited<ReturnType<typeof openPackage>>, sheet: string): Promise<string | null> {
  const wb = await pkg.readText("xl/workbook.xml");
  const attr = sheet.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/"/g, "&quot;");
  const rid = [...wb.matchAll(/<(?:\w+:)?sheet\b[^>]*>/g)].map((m) => m[0]).find((t) => t.includes(` name="${attr}"`));
  const id = rid ? /\sr:id="([^"]+)"/.exec(rid)?.[1] : undefined;
  const rels = await pkg.readText("xl/_rels/workbook.xml.rels");
  const target = [...rels.matchAll(/<(?:\w+:)?Relationship\b[^>]*>/g)].map((m) => m[0]).find((t) => t.includes(`Id="${id}"`));
  const t = target ? /Target="([^"]+)"/.exec(target)?.[1] : undefined;
  if (!t) return null;
  return t.startsWith("/") ? t.slice(1) : `xl/${t}`;
}

/** The merged ranges of the sheet named `sheet`, read from the package. */
async function mergesOf(bytes: Uint8Array, sheet: string): Promise<string[]> {
  const pkg = await openPackage(bytes);
  const part = await partOf(pkg, sheet);
  if (!part) return [];
  return [...(await pkg.readText(part)).matchAll(/<(?:\w+:)?mergeCell\b[^>]*\sref="([^"]+)"/g)].map((m) => m[1]!).sort();
}
const rangeA1 = (r: Range) => `${A1(r.top, r.left)}:${A1(r.bottom, r.right)}`;
const parse = (ref: string): Range => {
  const m = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(ref)!;
  const col = (x: string) => [...x].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
  return { top: Number(m[2]), left: col(m[1]!), bottom: Number(m[4]), right: col(m[3]!) };
};

/** What a typed input must leave in its cell; null when the model does not predict it (an empty input, a boolean, a percent, a number-looking text). */
type Want = { kind: "n"; v: number } | { kind: "s"; v: string } | { kind: "f"; f: string | null };
function want(input: string): Want | null {
  if (input.startsWith("=")) return { kind: "f", f: input.slice(1) };
  if (/^-?\d+(\.\d+)?$/.test(input)) return { kind: "n", v: Number(input) };
  if (/^[\d\s]*$/.test(input) || input.startsWith("'") || input === "TRUE" || input.endsWith("%")) return null;
  return { kind: "s", v: input };
}
const unescape = (t: string) => t.replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&#(\d+);/g, (_, d) => String.fromCodePoint(Number(d))).replace(/&#x([0-9a-f]+);/gi, (_, h) => String.fromCodePoint(parseInt(h, 16))).replace(/&amp;/g, "&");
/** Review 15, finding 11: the cells whose format (styles.xml: cellXfs -> font, fill) does not show what a style step asked for. */
async function lookProblems(bytes: Uint8Array, sheet: string, looks: Map<string, Look>): Promise<string[]> {
  if (!looks.size) return [];
  const pkg = await openPackage(bytes);
  const part = await partOf(pkg, sheet);
  if (!part) return ["no sheet part"];
  const idx = indexXml(await pkg.readText(part));
  const st = indexXml(await pkg.readText("xl/styles.xml"));
  const local = (n: string) => n.slice(n.indexOf(":") + 1);
  const listIn = (outer: string, inner: string) => {
    const o = st.elements.find((e) => local(e.name) === outer);
    return o ? st.children(o).filter((e) => local(e.name) === inner) : [];
  };
  const xfs = listIn("cellXfs", "xf"), fonts = listIn("fonts", "font"), fills = listIn("fills", "fill");
  const on = (el: (typeof st.elements)[number] | undefined, name: string) => !!el && st.elements.some((e) => local(e.name) === name && e.start > el.start && e.end < el.end && !/^(0|false)$/.test(e.attributes.val ?? ""));
  const out: string[] = [];
  for (const [ref, l] of looks) {
    const c = idx.elements.find((e) => local(e.name) === "c" && e.attributes.r === ref);
    if (!c) continue; // shortcut: a cell the editor did not write (a covered merged cell) is not judged here
    const xf = xfs[Number(c.attributes.s ?? 0)];
    const font = fonts[Number(xf?.attributes.fontId ?? 0)], fill = fills[Number(xf?.attributes.fillId ?? 0)];
    if (l.bold && !on(font, "b")) out.push(`${ref}: not bold`);
    if (l.italic && !on(font, "i")) out.push(`${ref}: not italic`);
    if (l.fill && !(fill && /FFFFFF00/i.test(st.text.slice(fill.start, fill.end)))) out.push(`${ref}: no yellow fill`);
  }
  return out;
}

/** The model cells that the saved sheet does not hold as expected. */
async function cellProblems(bytes: Uint8Array, sheet: string, cells: Map<string, Want>): Promise<string[]> {
  if (!cells.size) return [];
  const pkg = await openPackage(bytes);
  const part = await partOf(pkg, sheet);
  if (!part) return ["no sheet part"];
  const idx = indexXml(await pkg.readText(part));
  const local = (n: string) => n.slice(n.indexOf(":") + 1);
  const textOf = (el: (typeof idx.elements)[number]) => unescape(idx.elements.filter((e) => local(e.name) === "t" && e.start > el.start && e.end < el.end && !e.selfClosing && !idx.elements.some((r) => local(r.name) === "rPh" && r.start < e.start && r.end > e.end)).map((e) => idx.text.slice(e.contentStart, e.contentEnd)).join(""));
  let shared: string[] | null = null;
  const out: string[] = [];
  for (const [ref, w] of cells) {
    const c = idx.elements.find((e) => local(e.name) === "c" && e.attributes.r === ref);
    const kid = (n: string) => (c ? idx.children(c).find((k) => local(k.name) === n) : undefined);
    const v = kid("v"), f = kid("f"), is = kid("is");
    const vt = v && !v.selfClosing ? unescape(idx.text.slice(v.contentStart, v.contentEnd)) : null;
    const t = c?.attributes.t ?? "n";
    let got: string;
    if (w.kind === "f") {
      const ft = f && !f.selfClosing ? unescape(idx.text.slice(f.contentStart, f.contentEnd)) : null;
      if (ft !== null && (w.f === null || ft === w.f)) continue;
      got = `formula ${ft}`;
    } else if (w.kind === "n") {
      if (!f && t === "n" && vt !== null && Number(vt) === w.v) continue;
      got = `t=${t} v=${vt}`;
    } else {
      let text: string | null = null;
      if (t === "s" && vt !== null) {
        if (!shared) {
          const si = indexXml(pkg.entries.some((e) => e.name === "xl/sharedStrings.xml") ? await pkg.readText("xl/sharedStrings.xml") : "<sst/>");
          shared = si.elements.filter((e) => local(e.name) === "si").map((e) => {
            const ix = si;
            return unescape(ix.elements.filter((k) => local(k.name) === "t" && k.start > e.start && k.end < e.end && !k.selfClosing && !ix.elements.some((r) => local(r.name) === "rPh" && r.start < k.start && r.end > k.end)).map((k) => ix.text.slice(k.contentStart, k.contentEnd)).join(""));
          });
        }
        text = shared[Number(vt)] ?? null;
      } else if (t === "inlineStr" && is) text = textOf(is);
      else if (t === "str" && vt !== null && !f) text = vt;
      if (!f && text === w.v) continue;
      got = `t=${t} text=${JSON.stringify(text)}`;
    }
    out.push(`${ref}: expected ${JSON.stringify(w)}, the sheet has ${c ? got : "no cell"}`);
  }
  return out;
}

/** Index i after a row or column insert or delete (the model's own rule, as Excel moves cells); null when deleted. */
const moved = (i: number, at: number, n: number, del: boolean): number | null => (!del ? (i >= at ? i + n : i) : i < at ? i : i >= at + n ? i - n : null);
/** A span after the op: an insert inside it grows it, a delete shrinks it; null when all of it is deleted. */
function movedSpan(lo: number, hi: number, at: number, n: number, del: boolean): [number, number] | null {
  if (!del) return [lo >= at ? lo + n : lo, hi >= at ? hi + n : hi];
  const last = at + n - 1;
  if (lo >= at && hi <= last) return null;
  return [lo > last ? lo - n : lo >= at ? at : lo, hi > last ? hi - n : hi >= at ? at - 1 : hi];
}
const colOfRef = (ref: string) => { const m = /^([A-Z]+)(\d+)$/.exec(ref)!; return { row: Number(m[2]), col: [...m[1]!].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) }; };
/** Review 15, finding 11: the formats a style step asked for, per cell (bold, italic, a yellow fill). */
type Look = { bold?: boolean; italic?: boolean; fill?: boolean };
type Model = { merges: string[]; cells: Map<string, Want>; looks: Map<string, Look> };
// The harness's own reference shifter (oracle-xlsx.ts, no editor code): where a row or column op moves a formula's references.
const shifter = (await import("@ooxml-editor/roundtrip-harness/dist/src/oracle-xlsx.js")) as { shiftFormula(f: string, onOpSheet: boolean, sheet: string, op: { row: boolean; at: number; n: number }): string | null };
/** A merged range that covers `ref` but does not start there: the editor writes nothing into such a cell (as Excel). */
const covered = (merges: readonly string[], ref: string) => {
  const a = colOfRef(ref);
  return merges.some((m) => { const g = parse(m); return a.row >= g.top && a.row <= g.bottom && a.col >= g.left && a.col <= g.right && !(a.row === g.top && a.col === g.left); });
};
function shiftModel(m: Model, c: { k: "rows" | "cols"; at: number; count: number; del: boolean }, sheet: string): Model {
  const row = c.k === "rows";
  const merges: string[] = [];
  for (const ref of m.merges) {
    const g = parse(ref);
    const sp = row ? movedSpan(g.top, g.bottom, c.at, c.count, c.del) : movedSpan(g.left, g.right, c.at, c.count, c.del);
    if (!sp) continue;
    const r = row ? { ...g, top: sp[0], bottom: sp[1] } : { ...g, left: sp[0], right: sp[1] };
    if (r.top === r.bottom && r.left === r.right) continue;
    merges.push(rangeA1(r));
  }
  const cells = new Map<string, Want>(), looks = new Map<string, Look>();
  const op = { row, at: c.at, n: c.del ? -c.count : c.count };
  const to = (ref: string) => {
    const a = colOfRef(ref);
    const i = moved(row ? a.row : a.col, c.at, c.count, c.del);
    return i === null ? null : row ? A1(i, a.col) : A1(a.row, i);
  };
  for (const [ref, w] of m.cells) {
    const r = to(ref);
    // Review 15, finding 11: the formula's references move too (the harness's shifter); null: one the op deletes.
    if (r) cells.set(r, w.kind === "f" ? { kind: "f", f: w.f === null ? null : shifter.shiftFormula(w.f, true, sheet, op) } : w);
  }
  for (const [ref, l] of m.looks) {
    const r = to(ref);
    if (r) looks.set(r, l);
  }
  return { merges: merges.sort(), cells, looks };
}

async function step(s: XlsxEditSession, sheet: string, c: Cmd, ops: Ops = OPS): Promise<EditResult | "undo" | "redo" | null> {
  try {
    switch (c.k) {
      case "edit":
        return await s.edit(sheet, A1(c.row, c.col), c.input);
      case "rows":
      case "cols":
        return await s.structural({ axis: c.k === "rows" ? "row" : "col", sheet, at: c.at, count: c.count, delete: c.del });
      case "style":
        return await s.setStyle(sheet, c.r, c.what === "fill" ? { fill: "FFFFFF00" } : { [c.what]: true });
      case "merge":
        return await ops.merge(s, sheet, c.r);
      case "unmerge":
        return await s.unmerge(sheet, c.r);
      case "undo":
        return (await s.undo()) ? "undo" : null;
      case "redo":
        return (await s.redo()) ? "redo" : null;
    }
  } catch (e) {
    // A refusal writes nothing (checked by the caller); anything else is a bug.
    if (e instanceof RefusedEdit || (e as Error).name === "RefusedEdit" || (e as Error).name === "CannotMove" || (e as Error).constructor?.name === "CannotMove") return null;
    throw e;
  }
}

/** Steps done and refused per kind; printed with OOXML_FC_STATS=1, to see that the sequences do work. */
const stats: Record<string, number> = {};
const count = (k: string) => (stats[k] = (stats[k] ?? 0) + 1);

/** The property on one file; `ops` and `cmds` swap in a broken merge and a merge-only sequence for the seeded-bug test. */
async function property(file: string, ops: Ops, runs: number, cmds0: fc.Arbitrary<Cmd[]> = fc.array(cmd, { minLength: 1, maxLength: 6 }), Session: typeof XlsxEditSession = XlsxEditSession): Promise<void> {
  const name = file.split("/").pop()!;
  {
    const orig = read(file);
    // P2: an unedited save changes no part; P5: our own output saved again is byte for byte the same.
    const plain = await (await openPackage(orig)).save();
    assert.deepEqual(await failures(orig, { bytes: plain, editSet: [] } as unknown as EditResult), []);
    assert.deepEqual(await (await openPackage(plain)).save(), plain);
    const probe = await Session.open(orig, null);
    const sheets = await probe.sheetNames();
    probe.dispose();
    await fc.assert(
      fc.asyncProperty(fc.integer({ min: 0, max: sheets.length - 1 }), cmds0, async (si, cmds) => {
        // Review 16, finding 1: through the shell's input recorder, so every result carries the call that made it (L14).
        const s = new InputRecorder().wrapSession(await Session.open(orig, new InProcessEngine()), XLSX_READS);
        try {
          const sheet = sheets[si]!;
          // The model: merged ranges and typed cells after each done step; `at` is the one the session is on.
          const models: Model[] = [{ merges: await mergesOf(orig, sheet), cells: new Map(), looks: new Map() }];
          let at = 0;
          for (const c of cmds) {
            const before = s.bytes;
            const r = await step(s, sheet, c, ops);
            count(`${c.k} ${r === null ? "refused" : "done"}`);
            if (r === null) {
              assert.deepEqual(s.bytes, before, `a refused ${c.k} changed the bytes`);
              continue;
            }
            if (r === "undo") at--;
            else if (r === "redo") at++;
            else {
              const cur = models[at]!;
              let next: Model = { merges: [...cur.merges], cells: new Map(cur.cells), looks: new Map(cur.looks) };
              if (c.k === "merge") next.merges.push(rangeA1(c.r));
              else if (c.k === "unmerge") next.merges = next.merges.filter((m) => { const g = parse(m); return !(g.top <= c.r.bottom && g.bottom >= c.r.top && g.left <= c.r.right && g.right >= c.r.left); });
              else if (c.k === "rows" || c.k === "cols") next = shiftModel(cur, c, sheet);
              else if (c.k === "edit") {
                const w = want(c.input), ref = A1(c.row, c.col);
                if (covered(cur.merges, ref)) next.cells.delete(ref);
                else if (w) next.cells.set(ref, w);
                else next.cells.delete(ref);
              } else if (c.k === "style")
                for (let y = c.r.top; y <= c.r.bottom; y++)
                  for (let x = c.r.left; x <= c.r.right; x++) {
                    const ref = A1(y, x);
                    next.looks.set(ref, { ...(next.looks.get(ref) ?? {}), [c.what]: true });
                  }
              next.merges.sort();
              models.splice(at + 1, models.length, next);
              at++;
            }
            assert.deepEqual(await mergesOf(s.bytes, sheet), models[at]!.merges, `the merged ranges after ${JSON.stringify(c)} are not the expected ones`);
            assert.deepEqual(await cellProblems(s.bytes, sheet, models[at]!.cells), [], `the cell values after ${JSON.stringify(c)} are not the expected ones`);
            assert.deepEqual(await lookProblems(s.bytes, sheet, models[at]!.looks), [], `the cell formats after ${JSON.stringify(c)} are not the expected ones`);
            if (r === "undo" || r === "redo") continue;
            assert.deepEqual(await failures(before, r), [], `${c.k} ${JSON.stringify(c)}`);
            assert.deepEqual(await referencesValid(r.bytes), [], `${c.k} ${JSON.stringify(c)}`);
          }
          // P1: undo back to the start gives the original bytes; redo to the end gives the last bytes.
          const last = s.bytes;
          let n = 0;
          while (s.canUndo) {
            await s.undo();
            n++;
          }
          assert.deepEqual(s.bytes, orig, "undo all is not the original");
          for (let k = 0; k < n; k++) await s.redo();
          assert.deepEqual(s.bytes, last, "redo all is not the last save");
          // P5: re-saving our own output is stable.
          if (n) assert.deepEqual(await (await openPackage(last)).save(), last, "re-save changed bytes");
        } finally {
          s.dispose();
        }
      }),
      { seed: SEED, numRuns: runs, endOnFailure: !process.env.OOXML_FC_SHRINK },
    );
    if (process.env.OOXML_FC_STATS) console.log(name, JSON.stringify(stats));
  }
}

for (const file of FILES) {
  const name = file.split("/").pop()!;
  test(`properties: random XLSX edit sequences on ${name} stay lossless, keep references valid, undo to the original bytes`, { skip: !exists(file), timeout: 600_000 }, () => property(file, OPS, RUNS));
}

test("properties: review 13's seeded XLSX bug (a merge one column wider) is found", { skip: !exists(FILES[0]!), timeout: 600_000 }, async () => {
  const wider: Ops = { merge: (s, sheet, r) => s.merge(sheet, { ...r, right: r.right + 1 }) };
  const merges = fc.array(fc.record({ k: fc.constant("merge" as const), r: range }), { minLength: 1, maxLength: 4 });
  await assert.rejects(property(FILES[0]!, wider, RUNS, merges), (e: Error) => /are not the expected ones/.test(String((e.cause as Error | undefined)?.message)));
});

/**
 * A seeded copy of the built editor (dist/src, next to it so its package imports resolve), with `old` replaced by
 * `new` in one module, as evidence/seed14.sh seeds the source; removed after the test.
 */
async function seededSession(id: string, file: string, old: RegExp, neu: string): Promise<{ Session: typeof XlsxEditSession; done(): void }> {
  const src = path.dirname(fileURLToPath(import.meta.url)).replace(/test$/, "src");
  const dir = path.join(path.dirname(src), `seed-${id}-${process.pid}`, "src");
  fs.cpSync(src, dir, { recursive: true });
  const f = path.join(dir, file);
  const text = fs.readFileSync(f, "utf8");
  assert.equal([...text.matchAll(new RegExp(old.source, "g"))].length, 1, `the seed text is in ${file} once`);
  fs.writeFileSync(f, text.replace(old, neu));
  const m = (await import(new URL(`file://${path.join(dir, "session.js")}`).href)) as { XlsxEditSession: typeof XlsxEditSession };
  return { Session: m.XlsxEditSession, done: () => fs.rmSync(path.dirname(dir), { recursive: true, force: true }) };
}

test("properties: review 14's seeded XLSX bug T4 (a typed number stored as text) is found", { skip: !exists(FILES[0]!), timeout: 600_000 }, async () => {
  const seeded = await seededSession("T4", "patch.js", /return \{ t: null, v: numText\(v\.value\) \};/, 'return { t: isFormula ? null : "str", v: numText(v.value) };');
  try {
    await assert.rejects(property(FILES[0]!, OPS, Math.max(RUNS, 50), undefined, seeded.Session), (e: Error) => /cell values after .* are not the expected ones/.test(String((e.cause as Error | undefined)?.message)));
  } finally {
    seeded.done();
  }
});

test("properties: review 14's seeded XLSX bug T5 (a row or column insert leaves the merges where they were) is found", { skip: !exists(FILES[1]!), timeout: 600_000 }, async () => {
  const seeded = await seededSession("T5", "structural.js", /if \(n === "dimension"\)\s+continue;/, 'if (n === "dimension" || n === "mergeCell") continue;');
  try {
    await assert.rejects(property(FILES[1]!, OPS, Math.max(RUNS, 50), undefined, seeded.Session), (e: Error) => /merged ranges after .* are not the expected ones|L\d+/.test(String((e.cause as Error | undefined)?.message)));
  } finally {
    seeded.done();
  }
});

test("properties: review 15's seeded XLSX bug K5 (bold writes italic) is found", { skip: !exists(FILES[0]!), timeout: 600_000 }, async () => {
  const seeded = await seededSession("K5", "session.js", /if \(change\.bold !== undefined\)\s+sc\.bold = change\.bold;/, "if (change.bold !== undefined) sc.italic = change.bold;");
  try {
    await assert.rejects(property(FILES[0]!, OPS, Math.max(RUNS, 50), undefined, seeded.Session), (e: Error) => /formats after .* are not the expected ones|L1\d/.test(String((e.cause as Error | undefined)?.message)));
  } finally {
    seeded.done();
  }
});

test("properties: review 15's seeded XLSX bug K6 (a row or column op leaves formula references) is found", { skip: !exists(FILES[0]!), timeout: 600_000 }, async () => {
  const seeded = await seededSession("K6", "refs.js", /export function shiftFormula\(f, op, ctx\) \{/, "export function shiftFormula(f, op, ctx) { return f;");
  try {
    await assert.rejects(property(FILES[0]!, OPS, Math.max(RUNS, 50), undefined, seeded.Session), (e: Error) => /cell values after .* are not the expected ones|L1\d/.test(String((e.cause as Error | undefined)?.message)));
  } finally {
    seeded.done();
  }
});

test("properties: review 15's seeded XLSX bug K7 (a delete leaves a one-cell merge) is found", { skip: !exists(FILES[1]!), timeout: 600_000 }, async () => {
  const seeded = await seededSession("K7", "structural.js", /if \(nv !== null && n === "mergeCell"\) \{/, 'if (nv !== null && n === "mergeCell" && n.length < 0) {');
  try {
    await assert.rejects(property(FILES[1]!, OPS, Math.max(RUNS, 50), undefined, seeded.Session), (e: Error) => /merged ranges after .* are not the expected ones|L1\d/.test(String((e.cause as Error | undefined)?.message)));
  } finally {
    seeded.done();
  }
});

test("properties: review 16's seeded XLSX bug K12 (a reference into deleted rows or columns keeps its address) is found", { skip: !exists(FILES[0]!), timeout: 600_000 }, async () => {
  const seeded = await seededSession("K12", "refs.js", /const text = moved \? p\.prefix \+ fmtRef\(moved\) : `\$\{p\.prefix\}#REF!`;/, "const text = moved ? p.prefix + fmtRef(moved) : p.prefix + fmtRef(p.ref);");
  try {
    await assert.rejects(property(FILES[0]!, OPS, Math.max(RUNS, 50), undefined, seeded.Session), (e: Error) => /cell values after .* are not the expected ones|L1\d/.test(String((e.cause as Error | undefined)?.message ?? e.message)));
  } finally {
    seeded.done();
  }
});
