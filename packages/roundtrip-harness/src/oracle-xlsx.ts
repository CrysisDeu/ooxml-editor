/**
 * Review 15, findings 4 and 11: the expected result of an XLSX row or column insert or delete, computed here from
 * the operation itself (the `shift:<row|col>:<at>:<n>` key structural() writes from the user's arguments: where,
 * how many, insert or delete), with this module's own reference shifter (no xlsx-editor code). What moves with the
 * rows or columns must be where the operation puts it:
 * - every formula on any sheet (a reference to the sheet the op is on moves; others stay): its text;
 * - the conditional formats', data validations' and hyperlinks' ranges of that sheet (and their formulas);
 * - the defined names' references to that sheet;
 * - the notes on that sheet: each keeps its text and author on its moved cell.
 * shortcut: a formula or range a deleted band touches (it would become #REF! or shrink) is not compared, nor a
 * formula with a structured, external or R1C1 reference ([...]); one op per save (the editor saves each op).
 */
import path from "node:path/posix";
import { createRequire } from "node:module";
import { indexXml, type XmlElementSpan, type XmlIndex } from "@ooxml-editor/opc-patch";

const VOLATILE = /\b(NOW|TODAY|RAND|RANDBETWEEN|OFFSET|INDIRECT|CELL|INFO)\s*\(/i;
/** Functions whose value is the cell's place: a row or column op changes it (ROW(D3) is 3, then 5). */
const POSITIONAL = /\b(ROW|ROWS|COLUMN|COLUMNS|ADDRESS|SHEET)\s*\(/i;

type Read = (name: string) => Promise<string | null>;
interface Edit { part: string; changed?: string[] }
interface Op { row: boolean; at: number; n: number }

const local = (n: string) => n.replace(/^[\w.-]+:/, "");
const MAX = { row: 1048576, col: 16384 };
const colNum = (s: string) => [...s.toUpperCase()].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
const colName = (c: number) => {
  let s = "";
  for (let x = c; x > 0; x = Math.floor((x - 1) / 26)) s = String.fromCharCode(65 + ((x - 1) % 26)) + s;
  return s;
};
/** Whether a range of the moved formula takes in the inserted rows or columns (it grows: a lookup or a count of
 * blanks over it may change, as in Excel). */
const grows = (f: string, op: Op): boolean =>
  [...f.matchAll(/\$?([A-Z]{1,3})\$?(\d+):\$?([A-Z]{1,3})\$?(\d+)/g)].some((m) => {
    const [a, b] = op.row ? [Number(m[2]), Number(m[4])] : [colNum(m[1]!), colNum(m[3]!)];
    return Math.min(a, b) < op.at && Math.max(a, b) >= op.at + op.n;
  });
/** Two numbers the same to Excel's 15 significant digits (or to a relative 1e-9, a recalculated float). */
const near = (a: number, b: number) => a === b || (Number.isFinite(a) && Number.isFinite(b) && (Number(a.toPrecision(15)) === Number(b.toPrecision(15)) || Math.abs(a - b) <= 1e-9 * Math.max(Math.abs(a), Math.abs(b))));
/** One index after the op; null when a delete removes it. */
const move = (i: number, op: Op): number | null => (i < op.at ? i : op.n > 0 ? i + op.n : i < op.at - op.n ? null : i + op.n);
/**
 * A span after the op: an insert inside it grows it; a delete it straddles shrinks it (review 16, finding 8, as
 * Excel does); null when the delete takes all of it.
 */
const moveSpan = (lo: number, hi: number, op: Op): [number, number] | null => {
  if (op.n > 0) return [move(lo, op)!, move(hi, op)!];
  const at = op.at, last = op.at - op.n - 1;
  if (lo >= at && hi <= last) return null;
  return [lo > last ? lo + op.n : lo >= at ? at : lo, hi > last ? hi + op.n : hi >= at ? at - 1 : hi];
};

/** Shift one A1 reference or range (no sheet prefix); null: the op deletes or cuts it (not compared). */
export function shiftA1(ref: string, op: Op, refErr = false): string | null {
  const r = shiftA1Raw(ref, op);
  return r === null && refErr && !backwards(ref) ? "#REF!" : r;
}
const backwards = (ref: string) => {
  const m = /^\$?([A-Za-z]{1,3})\$?(\d+):\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(ref);
  return !!m && (Number(m[2]) > Number(m[4]) || colNum(m[1]!) > colNum(m[3]!));
};
function shiftA1Raw(ref: string, op: Op): string | null {
  const one = /^(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})$/;
  const parts = ref.split(":");
  if (parts.length === 1) {
    const m = one.exec(ref);
    if (!m) return ref;
    const v = op.row ? Number(m[4]) : colNum(m[2]!);
    const nv = move(v, op);
    if (nv === null) return null;
    return op.row ? `${m[1]}${m[2]}${m[3]}${nv}` : `${m[1]}${colName(nv)}${m[3]}${m[4]}`;
  }
  if (parts.length !== 2) return ref;
  const [a, b] = parts as [string, string];
  const ma = one.exec(a), mb = one.exec(b);
  if (ma && mb) {
    const lo = op.row ? Number(ma[4]) : colNum(ma[2]!), hi = op.row ? Number(mb[4]) : colNum(mb[2]!);
    // shortcut: a range written backwards (O2:O1) is not compared; the editor may write it in order.
    if (lo > hi) return null;
    const s = moveSpan(lo, hi, op);
    if (!s) return null;
    const put = (m: RegExpExecArray, v: number) => (op.row ? `${m[1]}${m[2]}${m[3]}${v}` : `${m[1]}${colName(v)}${m[3]}${m[4]}`);
    return `${put(ma, s[0])}:${put(mb, s[1])}`;
  }
  // Whole rows (1:3) or whole columns (A:C).
  const rows = /^(\$?)(\d+)$/, cols = /^(\$?)([A-Za-z]{1,3})$/;
  const ra = rows.exec(a), rb = rows.exec(b), ca = cols.exec(a), cb = cols.exec(b);
  if (ra && rb) {
    if (!op.row) return ref;
    const s = moveSpan(Number(ra[2]), Number(rb[2]), op);
    return s ? `${ra[1]}${s[0]}:${rb[1]}${s[1]}` : null;
  }
  if (ca && cb) {
    if (op.row) return ref;
    const s = moveSpan(colNum(ca[2]!), colNum(cb[2]!), op);
    return s ? `${ca[1]}${colName(s[0])}:${cb[1]}${colName(s[1])}` : null;
  }
  return ref;
}

/**
 * A formula's text after the op: each reference to `opSheet` (unqualified ones when the formula is on that sheet)
 * moves. null: not compared (a reference the op deletes, or one this shifter does not read).
 */
export function shiftFormula(f: string, onOpSheet: boolean, opSheet: string, op: Op): string | null {
  if (/\[|\bR\d*C\d*\b/.test(f)) return null;
  const sheetIs = (s: string) => s.replace(/^'|'$/g, "").replace(/''/g, "'").toLowerCase() === opSheet.toLowerCase();
  let out = "";
  let i = 0;
  // A reference: an optional sheet ('quoted name'! or name!), then a cell, a range, whole rows or whole columns.
  const REF = /^(?:('(?:[^']|'')+'|[A-Za-z_\u00a0-\uffff][\w.\u00a0-\uffff]*)!)?(\$?[A-Za-z]{1,3}\$?\d{1,7}(?::\$?[A-Za-z]{1,3}\$?\d{1,7})?|\$?\d{1,7}:\$?\d{1,7}|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3})(?![\w(.!])/;
  while (i < f.length) {
    const ch = f[i]!;
    if (ch === '"') {
      const j = f.indexOf('"', i + 1);
      let k = j;
      while (k >= 0 && f[k + 1] === '"') k = f.indexOf('"', k + 2);
      const end = k < 0 ? f.length : k + 1;
      out += f.slice(i, end);
      i = end;
      continue;
    }
    const prev = i > 0 ? f[i - 1]! : "";
    if (!/[\w.$'\u00a0-\uffff]/.test(prev)) {
      const m = REF.exec(f.slice(i));
      if (m) {
        const sheet = m[1];
        const mine = sheet ? sheetIs(sheet) : onOpSheet;
        // A whole column (A:A) and a sheet-name-like word: only a real reference is shifted.
        if (mine) {
          // Review 16, finding 8: a reference the delete takes becomes #REF!.
          const s = shiftA1(m[2]!, op, true);
          if (s === null) return null;
          out += (sheet ? `${sheet}!` : "") + s;
        } else out += m[0];
        i += m[0].length;
        continue;
      }
    }
    // A name or function: copy the whole word (so LOG10 or a name like A1B is not read as a reference).
    const w = /^[A-Za-z_\u00a0-\uffff][\w.\u00a0-\uffff]*/.exec(f.slice(i));
    if (w && !/[\w.$\u00a0-\uffff]/.test(prev)) {
      out += w[0];
      i += w[0].length;
      continue;
    }
    out += ch;
    i++;
  }
  return out;
}

const unesc = (t: string) => t.replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, "&");
const parse = async (r: Read, n: string): Promise<XmlIndex | null> => {
  const t = await r(n);
  try {
    return t === null ? null : indexXml(t);
  } catch {
    return null;
  }
};
async function rels(r: Read, part: string): Promise<{ type: string; target: string }[]> {
  const t = await r(path.join(path.dirname(part), "_rels", path.basename(part) + ".rels"));
  if (!t) return [];
  return [...t.matchAll(/<(?:\w+:)?Relationship\b[^>]*>/g)].map((m) => {
    const at = (a: string) => new RegExp(`\\s${a}="([^"]*)"`).exec(m[0])?.[1] ?? "";
    const raw = at("Target");
    return { type: at("Type").split("/").pop() ?? "", target: at("TargetMode") === "External" ? "" : raw.startsWith("/") ? raw.slice(1) : path.normalize(path.join(path.dirname(part), raw)) };
  });
}

export async function xlsxShiftProblems(edits: readonly Edit[], readO: Read, readS: Read): Promise<string[]> {
  const out: string[] = [];
  const shifted = edits.filter((e) => /^xl\/worksheets\/[^/]+\.xml$/i.test(e.part.replace(/\\/g, "/")) && (e.changed ?? []).filter((k) => /^shift:/.test(k)).length === 1);
  if (shifted.length !== 1) return out;
  const ed = shifted[0]!;
  const m = /^shift:(row|col):(\d+):(-?\d+)$/.exec((ed.changed ?? []).find((k) => k.startsWith("shift:"))!);
  if (!m) return out;
  const op: Op = { row: m[1] === "row", at: Number(m[2]), n: Number(m[3]) };
  const wb = await parse(readO, "xl/workbook.xml"), wbS = await parse(readS, "xl/workbook.xml");
  if (!wb || !wbS) return out;
  const rid = (a: Record<string, string>) => Object.entries(a).find(([k]) => /:id$/.test(k) && !k.startsWith("xmlns"))?.[1];
  const sheets = wb.elements.filter((e) => local(e.name) === "sheet").map((e) => ({ name: unesc(e.attributes.name ?? ""), id: rid(e.attributes) }));
  const relT = (await readO("xl/_rels/workbook.xml.rels")) ?? "";
  const byId = new Map([...relT.matchAll(/<(?:\w+:)?Relationship\b[^>]*>/g)].map((x) => {
    const at = (a: string) => new RegExp(`\\s${a}="([^"]*)"`).exec(x[0])?.[1] ?? "";
    const t = at("Target");
    return [at("Id"), t.startsWith("/") ? t.slice(1) : path.normalize(path.join("xl", t))] as const;
  }));
  const parts = sheets.map((s) => ({ ...s, part: s.id ? byId.get(s.id) : undefined })).filter((s): s is { name: string; id: string; part: string } => !!s.part);
  const opPart = ed.part.replace(/\\/g, "/");
  const opSheet = parts.find((s) => s.part.toLowerCase() === opPart.toLowerCase());
  if (!opSheet) return out;
  const cellMove = (ref: string, onOp: boolean): string | null => (onOp ? shiftA1(ref, op) : ref);
  const say = (s: string) => out.length < 12 && out.push(s);

  // Formulas on every sheet.
  for (const s of parts) {
    const onOp = s === opSheet;
    const o = await parse(readO, s.part), n = await parse(readS, s.part);
    if (!o || !n) continue;
    const now = new Map<string, string | null>(), vNow = new Map<string, string | null>();
    const vOf = (idx: XmlIndex, c: XmlElementSpan) => {
      const v = idx.children(c).find((k) => local(k.name) === "v");
      return v && !v.selfClosing ? idx.text.slice(v.contentStart, v.contentEnd) : null;
    };
    for (const c of n.elements.filter((e) => local(e.name) === "c")) {
      const f = n.children(c).find((k) => local(k.name) === "f");
      if (c.attributes.r) now.set(c.attributes.r, f && !f.selfClosing ? unesc(n.text.slice(f.contentStart, f.contentEnd)) : null), vNow.set(c.attributes.r, vOf(n, c));
    }
    let bad = 0;
    for (const c of o.elements.filter((e) => local(e.name) === "c")) {
      const f = o.children(c).find((k) => local(k.name) === "f");
      if (!f || f.selfClosing || !c.attributes.r) continue;
      const to = cellMove(c.attributes.r, onOp);
      if (to === null) continue;
      const want = shiftFormula(unesc(o.text.slice(f.contentStart, f.contentEnd)), onOp, opSheet.name, op);
      if (want === null || !now.has(to)) continue;
      const got = now.get(to);
      if (got !== want && (got ?? "").replace(/\s+/g, "") !== want.replace(/\s+/g, "")) {
        if (!bad++) say(`${s.part}: the formula in ${to} is ${JSON.stringify(got)}, the ${m[1]} op moves ${c.attributes.r}'s ${JSON.stringify(unesc(o.text.slice(f.contentStart, f.contentEnd)))} to ${JSON.stringify(want)}`);
      } else if (onOp && op.n > 0 && !VOLATILE.test(want) && !POSITIONAL.test(want) && !grows(want, op)) {
        // Review 16, finding 9: an insert moves a formula with its references and changes no value: its cached value stays.
        const was = vOf(o, c), is = vNow.get(to) ?? null;
        // An error value (#VALUE!, #SPILL!: the engine's own wording) and the last digits of a recalculated float are not compared.
        if (was !== null && is !== null && was !== is && !/^#/.test(was) && !/^#/.test(is) && !near(Number(was), Number(is))) if (!bad++) say(`${s.part}: the formula in ${to} moved with its references, but its cached value went from ${JSON.stringify(was)} to ${JSON.stringify(is)}`);
      }
    }
    if (bad > 1) say(`${s.part}: ${bad} formulas are not where and what the ${m[1]} op makes them`);
  }

  // Ranges on the op's sheet: conditional formats, validations, hyperlinks (with their formulas).
  const o = await parse(readO, opSheet.part), n = await parse(readS, opSheet.part);
  if (o && n) {
    const listOf = (idx: XmlIndex, name: string, attr: string) =>
      idx.elements.filter((e) => local(e.name) === name).map((e) => ({
        ref: e.attributes[attr] ?? "",
        f: idx.elements.filter((k) => /^(formula|formula1|formula2)$/.test(local(k.name)) && k.start > e.start && k.end < e.end && !k.selfClosing).map((k) => unesc(idx.text.slice(k.contentStart, k.contentEnd).replace(/<[^>]*>/g, ""))),
      }));
    for (const [name, attr] of [["conditionalFormatting", "sqref"], ["dataValidation", "sqref"], ["hyperlink", "ref"]] as const) {
      const was = listOf(o, name, attr), now = listOf(n, name, attr);
      const want: string[] = [];
      let unsure = false;
      for (const w of was) {
        const refs = w.ref.split(/\s+/).filter(Boolean).map((r) => shiftA1(r, op));
        const fs = w.f.map((x) => shiftFormula(x, true, opSheet.name, op));
        if (refs.some((r) => r === null) || fs.some((x) => x === null)) {
          unsure = true;
          continue;
        }
        want.push(`${refs.join(" ")}|${fs.join("|")}`);
      }
      if (unsure) continue;
      const got = now.map((x) => `${x.ref.split(/\s+/).filter(Boolean).join(" ")}|${x.f.join("|")}`);
      if (JSON.stringify(want.sort()) !== JSON.stringify(got.sort())) say(`${opSheet.part}: the ${name} ranges are ${JSON.stringify(got.slice(0, 3))}, the ${m[1]} op moves them to ${JSON.stringify(want.slice(0, 3))}`);
    }
  }

  // Review 16, finding 9: column widths move with a column op (each <col> span wholly before or after it).
  if (!op.row && o && n) {
    const cols = (idx: XmlIndex) => idx.elements.filter((e) => local(e.name) === "col").map((e) => ({ min: Number(e.attributes.min), max: Number(e.attributes.max), w: `${e.attributes.width ?? ""}|${e.attributes.customWidth ?? ""}|${e.attributes.hidden ?? ""}` }));
    const got = cols(n);
    for (const c of cols(o)) {
      if (c.min <= op.at - 1 + Math.max(0, -op.n) && c.max >= op.at) continue; // the op is inside it (or deletes some of it)
      const lo = move(c.min, op), h = move(c.max, op);
      // A span pushed past the last column ends there (Excel's column XFD).
      const hi = h === null ? null : Math.min(MAX.col, h);
      if (lo === null || hi === null || lo > MAX.col) continue;
      if (!got.some((g) => g.min === lo && g.max === hi && g.w === c.w)) say(`${opSheet.part}: the columns ${c.min}-${c.max} (width ${c.w.split("|")[0]}) are not at ${lo}-${hi} after the column op`);
    }
  }

  // Defined names.
  const names = (idx: XmlIndex) => new Map(idx.elements.filter((e) => local(e.name) === "definedName" && !e.selfClosing).map((e) => [`${e.attributes.name}|${e.attributes.localSheetId ?? ""}`, unesc(idx.text.slice(e.contentStart, e.contentEnd))]));
  const nw = names(wbS);
  for (const [k, v] of names(wb)) {
    const want = shiftFormula(v, false, opSheet.name, op);
    if (want === null || !nw.has(k)) continue;
    if (nw.get(k) !== want) say(`xl/workbook.xml: the name ${k.split("|")[0]} is ${JSON.stringify(nw.get(k))}, the ${m[1]} op moves ${JSON.stringify(v)} to ${JSON.stringify(want)}`);
  }

  // Notes: each keeps its text and author, on its moved cell.
  const cm = (await rels(readO, opSheet.part)).find((r) => r.type === "comments")?.target;
  const cmS = (await rels(readS, opSheet.part)).find((r) => r.type === "comments")?.target;
  if (cm && cmS) {
    const notes = async (r: Read, p: string) => {
      const idx = await parse(r, p);
      if (!idx) return null;
      const authors = idx.elements.filter((e) => local(e.name) === "author").map((e) => unesc(idx.text.slice(e.contentStart, e.contentEnd)));
      return new Map(idx.elements.filter((e) => local(e.name) === "comment").map((c) => {
        const text = idx.elements.filter((k) => local(k.name) === "t" && !k.selfClosing && k.start > c.start && k.end < c.end && local(idx.elements[k.parent]?.name ?? "") !== "rPh").map((k) => unesc(idx.text.slice(k.contentStart, k.contentEnd))).join("");
        return [(c.attributes.ref ?? "").toUpperCase(), `${authors[Number(c.attributes.authorId ?? 0)] ?? ""}|${text}`] as const;
      }));
    };
    const was = await notes(readO, cm), now = await notes(readS, cmS);
    if (was && now)
      for (const [ref, v] of was) {
        const to = shiftA1(ref, op);
        if (to === null) continue;
        const got = now.get(to.toUpperCase());
        if (got !== undefined && got !== v) say(`${cmS}: the note on ${to} is ${JSON.stringify(got.slice(0, 60))}, the ${ref} note it moves from was ${JSON.stringify(v.slice(0, 60))}`);
      }
  }
  return out;
}

// ---------- the commands (review 16, findings 7 and 8) ----------

/** Shift every relative reference of a formula by (dr, dc): a formula filled or copied to another cell. */
export function translate(f: string, dr: number, dc: number): string | null {
  if (/\[|\bR\d*C\d*\b/.test(f)) return null;
  const one = (r: string) => r.replace(/^(\$?)([A-Za-z]{1,3})(\$?)(\d+)$/, (_m, ac: string, c: string, ar: string, rw: string) => `${ac}${ac ? c : colName(colNum(c) + dc)}${ar}${ar ? rw : Number(rw) + dr}`);
  let out = "", i = 0;
  const REF = /^((?:'(?:[^']|'')+'|[A-Za-z_\u00a0-\uffff][\w.\u00a0-\uffff]*)!)?(\$?[A-Za-z]{1,3}\$?\d{1,7})(?::(\$?[A-Za-z]{1,3}\$?\d{1,7}))?(?![\w(.!])/;
  while (i < f.length) {
    const ch = f[i]!;
    if (ch === '"') {
      let k = f.indexOf('"', i + 1);
      while (k >= 0 && f[k + 1] === '"') k = f.indexOf('"', k + 2);
      const end = k < 0 ? f.length : k + 1;
      out += f.slice(i, end);
      i = end;
      continue;
    }
    const prev = i > 0 ? f[i - 1]! : "";
    if (!/[\w.$'\u00a0-\uffff]/.test(prev)) {
      const m = REF.exec(f.slice(i));
      if (m) {
        out += (m[1] ?? "") + one(m[2]!) + (m[3] ? ":" + one(m[3]) : "");
        i += m[0].length;
        continue;
      }
      const w = /^[A-Za-z_\u00a0-\uffff][\w.\u00a0-\uffff]*/.exec(f.slice(i));
      if (w) {
        out += w[0];
        i += w[0].length;
        continue;
      }
    }
    out += ch;
    i++;
  }
  return out;
}

const normF = (f: string) => f.replace(/^=/, "").replace(/"(?:[^"]|"")*"|\s+/g, (m) => (m.startsWith('"') ? m : "")).replace(/"(?:[^"]|"")*"|[a-z]+/g, (m) => (m.startsWith('"') ? m : m.toUpperCase()));
/** What a typed input leaves in its cell: a number, a text, a formula, nothing; null when not predicted (a date, a percent, TRUE). */
type Want = { kind: "n"; v: number } | { kind: "s"; v: string } | { kind: "f"; f: string } | { kind: "empty" };
function wantOf(input: string): Want | null {
  if (input === "") return { kind: "empty" };
  if (input.startsWith("=") && input.length > 1) return { kind: "f", f: input.slice(1) };
  if (input.startsWith("'")) return { kind: "s", v: input.slice(1) };
  if (/^[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?$/.test(input.trim())) return { kind: "n", v: Number(input) };
  if (/^(true|false)$/i.test(input) || /%$/.test(input.trim()) || /^[\d\s/.:,$€£¥-]+$/.test(input.trim()) || /^\s|\s$/.test(input)) return null;
  return { kind: "s", v: input };
}
function parseTsv(t: string): string[][] {
  const rows: string[][] = [];
  let row: string[] = [], cell = "", q = false;
  for (let i = 0; i < t.length; i++) {
    const ch = t[i]!;
    if (q) {
      if (ch === '"' && t[i + 1] === '"') (cell += '"'), i++;
      else if (ch === '"') q = false;
      else cell += ch;
    } else if (ch === '"' && cell === "") q = true;
    else if (ch === "\t") row.push(cell), (cell = "");
    else if (ch === "\n" || ch === "\r") {
      if (ch === "\r" && t[i + 1] === "\n") i++;
      row.push(cell), rows.push(row), (row = []), (cell = "");
    } else cell += ch;
  }
  if (cell !== "" || row.length) row.push(cell), rows.push(row);
  return rows;
}
const rc = (ref: string) => {
  const m = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(ref);
  return m ? { row: Number(m[2]), col: colNum(m[1]!) } : null;
};
const a1 = (row: number, col: number) => `${colName(col)}${row}`;
const FormulaParser = createRequire(import.meta.url)("fast-formula-parser") as new (c: { onCell: (r: { row: number; col: number }) => unknown; onRange: (r: { from: { row: number; col: number }; to: { row: number; col: number } }) => unknown[][] }) => { parse(f: string): unknown };

/** The call that made this step (the input recorder's event on the XLSX session) predicts what its cells hold. */
export async function xlsxInputProblems(calls: readonly { m: string; a: unknown[] }[], readO: Read, readS: Read): Promise<string[]> {
  const out: string[] = [];
  const wb = await parse(readO, "xl/workbook.xml");
  if (!wb) return out;
  const relT = (await readO("xl/_rels/workbook.xml.rels")) ?? "";
  const byId = new Map([...relT.matchAll(/<(?:\w+:)?Relationship\b[^>]*>/g)].map((x) => {
    const at = (a: string) => new RegExp(`\\s${a}="([^"]*)"`).exec(x[0])?.[1] ?? "";
    const t = at("Target");
    return [at("Id"), t.startsWith("/") ? t.slice(1) : path.normalize(path.join("xl", t))] as const;
  }));
  const rid = (a: Record<string, string>) => Object.entries(a).find(([k]) => /:id$/.test(k) && !k.startsWith("xmlns"))?.[1];
  const partOf = (name: string) => {
    const e = wb.elements.find((x) => local(x.name) === "sheet" && unesc(x.attributes.name ?? "") === name);
    const id = e && rid(e.attributes);
    return id ? byId.get(id) : undefined;
  };
  const sst = async (r: Read) => {
    const i = await parse(r, "xl/sharedStrings.xml");
    return i ? i.elements.filter((e) => local(e.name) === "si").map((si) => i.elements.filter((k) => local(k.name) === "t" && !k.selfClosing && k.start > si.start && k.end < si.end && local(i.elements[k.parent]?.name ?? "") !== "rPh").map((k) => unesc(i.text.slice(k.contentStart, k.contentEnd))).join("")) : [];
  };
  const sS = await sst(readS);
  const cellsOf = (idx: XmlIndex, strings: string[]) => {
    const m = new Map<string, { t: string; v: string | null; f: string | null; text: string | null }>();
    for (const c of idx.elements.filter((e) => local(e.name) === "c" && e.attributes.r)) {
      const kid = (n: string) => idx.children(c).find((k) => local(k.name) === n);
      const v = kid("v"), f = kid("f"), is = kid("is");
      const vt = v && !v.selfClosing ? unesc(idx.text.slice(v.contentStart, v.contentEnd)) : null;
      const t = c.attributes.t ?? "n";
      const text = t === "s" && vt !== null ? (strings[Number(vt)] ?? null) : t === "inlineStr" && is ? idx.elements.filter((k) => local(k.name) === "t" && !k.selfClosing && k.start > is.start && k.end < is.end).map((k) => unesc(idx.text.slice(k.contentStart, k.contentEnd))).join("") : t === "str" ? vt : null;
      m.set(c.attributes.r!.toUpperCase(), { t, v: vt, f: f && !f.selfClosing ? unesc(idx.text.slice(f.contentStart, f.contentEnd)) : f ? "" : null, text });
    }
    return m;
  };
  const say = (s: string) => out.length < 12 && out.push(s);
  for (const call of calls) {
    const [sheet] = call.a as [string];
    const part = typeof sheet === "string" ? partOf(sheet) : undefined;
    if (!part) continue;
    const n = await parse(readS, part), o = await parse(readO, part);
    if (!n || !o) continue;
    const now = cellsOf(n, sS);
    const before = cellsOf(o, await sst(readO));
    const typed = new Map<string, Want>();
    if (call.m === "edit") {
      const w = wantOf(String(call.a[2] ?? ""));
      if (w) typed.set(String(call.a[1]).toUpperCase(), w);
    } else if (call.m === "paste") {
      const at = rc(String(call.a[1]));
      if (at) parseTsv(String(call.a[2] ?? "")).forEach((row, i) => row.forEach((x, j) => {
        const w = wantOf(x);
        if (w) typed.set(a1(at.row + i, at.col + j), w);
      }));
    } else if (call.m === "fill") {
      const r0 = call.a[1] as { top: number; left: number; bottom: number; right: number }, dir = call.a[2];
      if (!r0) continue;
      const r = { ...r0 };
      if (dir === "down" && r.top === r.bottom) r.top--;
      if (dir === "right" && r.left === r.right) r.left--;
      const srcs = dir === "down" ? Array.from({ length: r.right - r.left + 1 }, (_, i) => ({ row: r.top, col: r.left + i })) : Array.from({ length: r.bottom - r.top + 1 }, (_, i) => ({ row: r.top + i, col: r.left }));
      for (const s of srcs) {
        const src = before.get(a1(s.row, s.col));
        const targets = dir === "down" ? Array.from({ length: r.bottom - r.top }, (_, i) => ({ row: r.top + 1 + i, col: s.col })) : Array.from({ length: r.right - r.left }, (_, i) => ({ row: s.row, col: r.left + 1 + i }));
        for (const t of targets) {
          if (src?.f) {
            const f = translate(src.f, t.row - s.row, t.col - s.col);
            if (f) typed.set(a1(t.row, t.col), { kind: "f", f });
          } else if (src && src.t === "n" && src.v !== null) typed.set(a1(t.row, t.col), { kind: "n", v: Number(src.v) });
          else if (src?.text !== null && src?.text !== undefined) typed.set(a1(t.row, t.col), { kind: "s", v: src.text });
        }
      }
    } else continue;
    // A cell a merge covers (not its top-left) is not typed into: the merge's top-left cell takes the value, as in Excel.
    for (const m of o.elements.filter((e) => local(e.name) === "mergeCell" && e.attributes.ref)) {
      const [x, y] = String(m.attributes.ref).split(":").map((q) => rc(q));
      if (!x || !y) continue;
      for (const [ref, w] of [...typed]) {
        const q = rc(ref);
        if (!q || q.row < x.row || q.row > y.row || q.col < x.col || q.col > y.col || (q.row === x.row && q.col === x.col)) continue;
        typed.delete(ref);
        if (!typed.has(a1(x.row, x.col))) typed.set(a1(x.row, x.col), w);
      }
    }
    for (const [ref, w] of typed) {
      const c = now.get(ref);
      let ok: boolean;
      if (w.kind === "empty") ok = !c || (c.v === null && c.f === null && c.text === null);
      else if (w.kind === "f") ok = !!c && c.f !== null && normF(c.f) === normF(w.f);
      else if (w.kind === "n") ok = !!c && c.f === null && c.t === "n" && c.v !== null && near(Number(c.v), w.v);
      else ok = !!c && c.f === null && c.text === w.v;
      if (!ok) say(`${part}: ${call.m} ${ref}: the cell holds ${c ? JSON.stringify(c.f !== null ? "=" + c.f : (c.text ?? c.v)) : "nothing"}, the command gives ${JSON.stringify(w.kind === "f" ? "=" + w.f : w.kind === "empty" ? "" : w.v)}`);
    }
    // A formula reading a typed cell: its cached value is the old one (no recalculation) or what it evaluates to now.
    if (!typed.size) continue;
    const val = (row: number, col: number) => {
      const c = now.get(a1(row, col));
      if (!c) return null;
      if (c.text !== null) return c.text;
      return c.v === null ? null : c.t === "b" ? c.v === "1" : Number(c.v);
    };
    let parser: { parse(f: string): unknown } | null = null;
    try {
      parser = new FormulaParser({ onCell: ({ row, col }) => val(row, col), onRange: ({ from, to }) => Array.from({ length: to.row - from.row + 1 }, (_, i) => Array.from({ length: to.col - from.col + 1 }, (_, j) => val(from.row + i, from.col + j))) });
    } catch {
      parser = null;
    }
    if (!parser) continue;
    // r18 (review 17, finding 7): what a formula reads, as cells and ranges of this sheet: direct references, ranges,
    // references qualified with this sheet's name, and defined names; a formula reading another sheet is left out.
    type Area = { r0: number; c0: number; r1: number; c1: number };
    const names = new Map<string, string>();
    for (const e of wb.elements.filter((x) => local(x.name) === "definedName" && !x.selfClosing && x.attributes.localSheetId === undefined))
      names.set(String(e.attributes.name).toUpperCase(), unesc(wb.text.slice(e.contentStart, e.contentEnd)));
    const here = String(sheet).toUpperCase();
    const REF = /(?:'((?:[^']|'')+)'|([A-Za-z_][\w.]*))?(!)?\$?([A-Za-z]{1,3})\$?(\d+)(?::\$?([A-Za-z]{1,3})\$?(\d+))?(?![\w(])/g;
    const areas = (f: string, depth = 0): Area[] | null => {
      const out: Area[] = [];
      const body = f.replace(/"(?:[^"]|"")*"/g, '""');
      for (const m of body.matchAll(REF)) {
        const sh = m[3] ? (m[1] ? m[1].replace(/''/g, "'") : m[2]) : null;
        if (!m[3] && m[2]) continue; // a function or name glued to a cell-like word: not a reference here
        if (sh !== null && sh !== undefined && sh.toUpperCase() !== here) return null;
        const r0 = Number(m[5]), c0 = colNum(m[4]!), r1 = m[7] ? Number(m[7]) : r0, c1 = m[6] ? colNum(m[6]) : c0;
        out.push({ r0: Math.min(r0, r1), c0: Math.min(c0, c1), r1: Math.max(r0, r1), c1: Math.max(c0, c1) });
      }
      for (const m of body.matchAll(/(?<![\w.!$'])([A-Za-z_\\][\w.]*)(?![\w(!])/g)) {
        const def = names.get(m[1]!.toUpperCase());
        if (def === undefined) continue;
        if (depth > 3) return null;
        const a = areas(def, depth + 1);
        if (!a) return null;
        out.push(...a);
      }
      return out;
    };
    const inArea = (ref: string, as: Area[]) => {
      const q = rc(ref);
      return !!q && as.some((x) => q.row >= x.r0 && q.row <= x.r1 && q.col >= x.c0 && q.col <= x.c1);
    };
    // The cells the command changed, and every formula reading one of them, then one reading those, and so on.
    const dirty = new Set(typed.keys());
    const deps = new Map<string, Area[] | null>();
    for (const [ref, c] of now) if (c.f !== null) deps.set(ref, areas(c.f));
    for (let grew = true, k = 0; grew && k < 50; k++) {
      grew = false;
      for (const [ref, as] of deps) if (as && !dirty.has(ref) && [...dirty].some((d) => inArea(d, as))) (dirty.add(ref), (grew = true));
    }
    const named = (name: string) => {
      const def = names.get(name.toUpperCase());
      const a = def ? areas(def) : null;
      return a && a.length === 1 ? (a[0]!.r0 === a[0]!.r1 && a[0]!.c0 === a[0]!.c1 ? { sheet: String(sheet), row: a[0]!.r0, col: a[0]!.c0 } : { sheet: String(sheet), from: { row: a[0]!.r0, col: a[0]!.c0 }, to: { row: a[0]!.r1, col: a[0]!.c1 } }) : null;
    };
    // A whole column or row (millions of cells) is not built cell by cell: the formula is not checked.
    const big = (from: { row: number; col: number }, to: { row: number; col: number }): never | null => {
      if ((to.row - from.row + 1) * (to.col - from.col + 1) > 100_000) throw new Error("range too large");
      return null;
    };
    try {
      type RC = { row: number; col: number };
      parser = new FormulaParser({ onCell: ({ row, col }: RC) => val(row, col), onRange: ({ from, to }: { from: RC; to: RC }) => big(from, to) ?? Array.from({ length: to.row - from.row + 1 }, (_, i) => Array.from({ length: to.col - from.col + 1 }, (_, j) => val(from.row + i, from.col + j))), onVariable: (name: string) => named(name) } as never);
    } catch {
      /* the parser above */
    }
    for (const [ref, c] of now) {
      if (c.f === null || typed.has(ref) || !dirty.has(ref) || !deps.get(ref) || VOLATILE.test(c.f)) continue;
      const isText = c.t === "str";
      if (!isText && (c.t !== "n" || c.v === null)) continue;
      let got: unknown;
      try {
        const at = rc(ref);
        got = (parser as unknown as { parse(f: string, pos: { sheet: string; row: number; col: number }): unknown }).parse(c.f.replace(new RegExp(`'?${String(sheet).replace(/[.*+?^${}()|[\]\\]/g, "\\$&").replace(/'/g, "''")}'?!`, "gi"), ""), { sheet: String(sheet), row: at?.row ?? 1, col: at?.col ?? 1 });
      } catch {
        continue;
      }
      const was = before.get(ref);
      if (isText) {
        if (typeof got !== "string") continue;
        if (c.text !== got && !(was && was.text === c.text)) say(`${part}: ${ref} (=${c.f}) reads a cell the ${call.m} changed; its cached text ${JSON.stringify(c.text)} is neither the old one nor ${JSON.stringify(got)}`);
        continue;
      }
      if (typeof got !== "number" || !Number.isFinite(got)) continue;
      const g = got, v = Number(c.v);
      const close = (x: number) => Math.abs(x - g) <= 1e-9 * Math.max(1, Math.abs(g));
      if (!close(v) && !(was?.v !== undefined && was.v !== null && Number(was.v) === v)) say(`${part}: ${ref} (=${c.f}) reads a cell the ${call.m} changed; its cached value ${c.v} is neither the old one nor ${got}`);
    }
  }
  return out;
}
