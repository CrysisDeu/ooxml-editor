/**
 * L13 by block (review 11, findings 1, 2 and 5; review 12, findings 4-6, 8, 11 and 12). libxml2
 * stops checking a parent's content at its first unexpected child, so an error the original part
 * already has can hide every error after it; and comparing messages for the whole part lets a new
 * copy of an old message through. So each block the save changed (UNIT_TYPES in schema.ts: a
 * paragraph, a run, a table row or cell, a cell, a shape, a text paragraph, a style entry, a
 * relationship) is validated on its own, against its own complex type, after Markup Compatibility
 * processing: in every reading of each mc:AlternateContent (the one a processor that knows only
 * the schemas reads, and each mc:Choice in turn); a child of mc:AlternateContent that is neither
 * an mc:Choice nor an mc:Fallback is an error of its own.
 *
 * Each changed block maps to the original blocks it comes from, and may have only their errors:
 *
 * - Blocks of one type are aligned in document order (Myers' diff) by their bytes with the
 *   addresses a row or column op moves masked (a cell's and a row's r), so a row delete pairs each
 *   moved block with itself, not with its neighbour. Past MAX_EDITS differences, blocks pair by
 *   that masked content, one to one. A saved block byte-identical to an original one is a copy and
 *   is not checked. With a declared row or column op (`shift:`), cells and rows instead map by the
 *   address read back through the op: each to its own source (a moved formula's references move
 *   too, so its masked content differs), or to none when the op inserted it.
 * - A block with an identity (a cell's or row's r, a shape's id, a relationship's Id …) maps to
 *   the original block of its hunk with the same identity; the hunk's other blocks share the
 *   errors of its other original blocks, as below; one whose identity is new in a hunk with no
 *   other original block maps to nothing (a pasted cell, a new text box).
 * - Other blocks of a hunk share the errors of the hunk's original blocks: each original error
 *   excuses one saved error with the same element path and message (digits kept), once, so a split
 *   or a paste cannot double it.
 * - A block the save only adds (no identity) maps to the original block of its type that holds
 *   most of its markup (text left out), at least half: the editors add a row or a font by copying one.
 * - Beyond that, an error about an element's own attributes or text is not new when the element
 *   is a byte-for-byte copy of one in the blocks the saved block maps to (the editors copy
 *   properties: Enter copies a paragraph's pPr into both halves, bold copies a font); and an
 *   error about where an element is, when the element holding it is such a copy (a new table row
 *   copies its row's cell properties). Never from anywhere else in the part.
 *
 * The containers (CONTAINERS: w:body, p:spTree, sheetData, worksheet) are checked for the order of
 * their children, each child block a stand-in; an error the original container has is repaired in
 * both (that child left out, or moved to where it was expected) so it cannot hide one after it.
 */
import { execFileSync } from "node:child_process";
import crypto from "node:crypto";
import fs from "node:fs";
import path from "node:path";
import { indexXml, type XmlElementSpan, type XmlIndex } from "@ooxml-editor/opc-patch";
import { scopeAt } from "@ooxml-editor/keys";
import { alignWithin, type Hunk } from "./align.js";
import { alternateContent, GAPS, mcPreprocess, rootUri, SCHEMAS, schemaDir, UNIT_NS, UNIT_TYPES } from "./schema.js";

const localOf = (n: string) => n.slice(n.indexOf(":") + 1);
const prefixOf = (n: string) => (n.includes(":") ? n.slice(0, n.indexOf(":")) : "");
const escAttr = (v: string) => v.replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/</g, "&lt;");

interface Unit {
  /** "typeNs|type" */
  type: string;
  text: string;
  idx: XmlIndex;
  el: XmlElementSpan;
  w?: Wrapped;
}
interface Wrapped {
  /** The block as a wrapper child, one element start per line. */
  wrapped: string;
  /** Element paths inside the block, one per line of `wrapped`. */
  paths: string[];
  /** Each of those elements' own text. */
  texts: string[];
  /** The text of the element whose content holds each one (the block itself for its own line). */
  parents: string[];
}
interface Err {
  /** "path: message", digits kept */
  key: string;
  /** An error about the element's own attributes or text, not about where it is. */
  own: boolean;
  /** The element's text (own) or the text of the element whose content is wrong. */
  text: string;
}

/** SpreadsheetML names that mean another type elsewhere (a calcChain c is CT_CalcCell): the parents they are blocks under. */
const SML_PARENT: Record<string, string[]> = { c: ["row"], row: ["sheetData"], col: ["cols"], hyperlink: ["hyperlinks"], xf: ["cellXfs", "cellStyleXfs"], font: ["fonts"], sheet: ["sheets"], si: ["sst"], numFmt: ["numFmts"], definedName: ["definedNames"], mergeCell: ["mergeCells"], dataValidation: ["dataValidations"], conditionalFormatting: ["worksheet"], dimension: ["worksheet"], calcPr: ["workbook"], sheetData: ["worksheet"], worksheet: [""] };
const LOCALS = new Set([...UNIT_TYPES.keys()].map((k) => k.slice(k.indexOf("|") + 1)));
/** Review 12, finding 11: blocks checked for the order of their children only. */
const CONTAINERS = new Set(["body", "spTree", "sheetData", "worksheet"]);

function units(text: string): Unit[] {
  let idx: XmlIndex;
  try {
    idx = indexXml(text);
  } catch {
    return [];
  }
  const out: Unit[] = [];
  for (const el of idx.elements) {
    if (!LOCALS.has(localOf(el.name))) continue;
    const t = UNIT_TYPES.get(`${scopeAt(idx, el).get(prefixOf(el.name)) ?? ""}|${localOf(el.name)}`);
    const need = t && /spreadsheetml/.test(t[0]) ? SML_PARENT[localOf(el.name)] : undefined;
    if (need && !need.includes(localOf(idx.elements[el.parent]?.name ?? ""))) continue;
    if (t) out.push({ type: `${t[0]}|${t[1]}`, text: idx.text.slice(el.start, el.end), idx, el });
  }
  return out;
}
const typeOf = (idx: XmlIndex, k: XmlElementSpan) => UNIT_TYPES.get(`${scopeAt(idx, k).get(prefixOf(k.name)) ?? ""}|${localOf(k.name)}`)?.[1] ?? "";

/** Block types whose content may be empty but for these (for a stand-in, below). */
const STAND_IN: Record<string, string> = { CT_P: "", CT_R: "", CT_Tc: "p", CT_Tbl: "tblPr tblGrid", CT_Row: "", CT_Cell: "", CT_Rst: "", CT_TextParagraph: "", CT_RegularTextRun: "t", CT_TableCell: "", CT_TableRow: "", CT_SheetData: "" };
const standIn = (idx: XmlIndex, k: XmlElementSpan, stand: string) => {
  const pre = prefixOf(k.name) ? prefixOf(k.name) + ":" : "";
  return k.selfClosing ? idx.text.slice(k.start, k.end) : idx.text.slice(k.start, k.contentStart) + stand.split(" ").filter(Boolean).map((n) => `<${pre}${n}/>`).join("") + `</${k.name}>`;
};
/** The namespace declarations in scope at the block, for its wrapper element. */
const declsOf = (idx: XmlIndex, el: XmlElementSpan) =>
  [...scopeAt(idx, el)].filter(([p]) => p !== "xml" && el.attributes[p ? `xmlns:${p}` : "xmlns"] === undefined).map(([p, v]) => ` ${p ? `xmlns:${p}` : "xmlns"}="${escAttr(v)}"`).join("");
// One element start per line: an error's line names its element. Line breaks already there
// become spaces (whitespace between tags; shortcut: one inside a text value changes it, which no
// schema type here minds).
const flat = (x: string) => x.replace(/\r\n|\r|\n/g, " ");

/**
 * The block as a wrapper child. A changed block inside it (`inner`) is checked on its own, so here
 * it is a stand-in (its start tag, the least content its type takes): each error is then
 * reported, and paid for, once (libxml2 takes seconds to word some errors in large content models).
 */
function wrap(u: Unit, inner?: Set<XmlElementSpan>): Wrapped {
  if (u.w) return u.w;
  const { idx, el } = u;
  const typeName = u.type.slice(u.type.indexOf("|") + 1);
  const kids: XmlElementSpan[] = [];
  for (let k = el.index + 1; k < idx.elements.length && idx.elements[k]!.start < el.end; k++) kids.push(idx.elements[k]!);
  let body = "", at = el.start;
  const shown: XmlElementSpan[] = [];
  for (let i = 0; i < kids.length; i++) {
    const k = kids[i]!;
    body += flat(idx.text.slice(at, k.start)) + "\n";
    shown.push(k);
    const stand = inner?.has(k) ? STAND_IN[typeOf(idx, k)] : undefined;
    if (stand === undefined) {
      at = k.start;
      continue;
    }
    body += standIn(idx, k, stand);
    at = k.end;
    while (i + 1 < kids.length && kids[i + 1]!.start < k.end) i++;
  }
  body += flat(idx.text.slice(at, el.end));
  let wrapped = `<u:${typeName}${declsOf(idx, el)}` + body.slice(el.name.length + 1);
  if (!el.selfClosing) wrapped = wrapped.slice(0, wrapped.length - el.name.length - 3) + `</u:${typeName}>`;
  const pathOf = (e: XmlElementSpan) => {
    const names: string[] = [];
    for (let x: XmlElementSpan | undefined = e; x && x !== el; x = idx.elements[x.parent]) names.unshift(localOf(x.name));
    return [localOf(el.name), ...names].join("/");
  };
  const textOf = (e: XmlElementSpan) => idx.text.slice(e.start, e.end);
  return (u.w = { wrapped, paths: [localOf(el.name), ...shown.map(pathOf)], texts: [el, ...shown].map(textOf), parents: [textOf(el), ...shown.map((k) => textOf(idx.elements[k.parent]!))] });
}

/**
 * xmllint over documents of one schema file: each document's errors as [line, message], digits
 * kept. Results are kept by content: a sweep checks many saves of one original part.
 */
const linted = new Map<string, [number, string][]>();
function lint(f: string, docs: string[], scratch: string): [number, string][][] {
  const keys = docs.map((t) => crypto.createHash("sha256").update(f + "\0" + t).digest("hex"));
  if (linted.size > 2000) linted.clear();
  const ask = docs.map((_, i) => i).filter((i) => !linted.has(keys[i]!));
  if (ask.length) {
    lintNow(f, ask.map((i) => docs[i]!), scratch).forEach((r, k) => linted.set(keys[ask[k]!]!, r));
  }
  return keys.map((k) => linted.get(k)!);
}
function lintNow(f: string, docs: string[], scratch: string): [number, string][][] {
  const d = fs.mkdtempSync(path.join(scratch, "xsdu-"));
  try {
    const files = docs.map((t, k) => (fs.writeFileSync(path.join(d, `u${k}.xml`), t), path.join(d, `u${k}.xml`)));
    let stderr = "";
    try {
      execFileSync("xmllint", ["--noout", "--nonet", "--huge", "--schema", path.join(schemaDir(scratch), `wrapu-${f.replace(/\//g, "-")}`), ...files], { stdio: ["ignore", "ignore", "pipe"], maxBuffer: 256 * 1024 * 1024, encoding: "utf-8" });
    } catch (e) {
      const err = e as { status?: number | null; stderr?: string; code?: string; signal?: string | null };
      if (err.code === "ENOENT") throw new Error("xmllint (libxml2) is not installed");
      if (err.status !== 3) throw new Error(`xmllint failed (${err.status ?? err.signal ?? err.code}): ${String(err.stderr ?? "").slice(0, 200)}`);
      stderr = err.stderr ?? "";
    }
    const out: [number, string][][] = docs.map(() => []);
    for (const raw of stderr.split("\n")) {
      const m = /^(.*?):(\d+): (element [^:]+: Schemas validity error : .*)$/.exec(raw);
      if (!m) continue;
      const msg = m[3]!.slice(0, 400);
      if (GAPS.some((g) => g.test(msg.replace(/\d+/g, "#")))) continue;
      const k = files.indexOf(m[1]!);
      if (k >= 0) out[k]!.push([Number(m[2]), msg]);
    }
    return out;
  } finally {
    fs.rmSync(d, { recursive: true, force: true });
  }
}

const cache = new Map<string, Err[]>();
const BIG = 20_000, MAX_EDITS = 500;
const keyOfUnit = (u: Unit) => crypto.createHash("sha256").update(u.type + "\0" + wrap(u).wrapped).digest("hex");
const POSITION = /is not expected|Missing child/;

/** Errors of each block ("path: message", digits kept), in one xmllint run per schema file. */
function validate(list: Unit[], scratch: string): Err[][] {
  const out: Err[][] = list.map(() => []);
  const groups = new Map<string, number[]>();
  list.forEach((u, i) => {
    const key = keyOfUnit(u);
    if (cache.has(key)) return void (out[i] = cache.get(key)!);
    const f = SCHEMAS.get(u.type.split("|")[0]!);
    if (!f) return void cache.set(key, []);
    groups.set(f, [...(groups.get(f) ?? []), i]);
  });
  for (const [f, ids] of groups) {
    const starts: number[] = [];
    let doc = `<u:units xmlns:u="${UNIT_NS}">\n`, line = 2;
    for (const i of ids) (starts.push(line), (doc += wrap(list[i]!).wrapped + "\n"), (line += wrap(list[i]!).paths.length));
    for (const [ln, msg] of lint(f, [doc + "</u:units>\n"], scratch)[0]!) {
      let k = starts.length - 1;
      while (k > 0 && starts[k]! > ln) k--;
      const w = wrap(list[ids[k]!]!), at = Math.min(Math.max(ln - starts[k]!, 0), w.paths.length - 1);
      const own = !POSITION.test(msg);
      // "not expected" is about the element's place in its parent; "Missing child" about its own content.
      out[ids[k]!]!.push({ key: `${w.paths[at]}: ${msg}`, own, text: own || /Missing child/.test(msg) ? w.texts[at]! : w.parents[at]! });
    }
    ids.forEach((i) => cache.set(keyOfUnit(list[i]!), out[i]!));
  }
  return out;
}

/** Identities a block keeps through an edit (a cell's r, a shape's id …), by type. */
function identity(u: Unit): string | undefined {
  const t = u.type.slice(u.type.indexOf("|") + 1), a = u.el.attributes;
  switch (t) {
    case "CT_Cell":
    case "CT_Row":
      return a.r;
    case "CT_Shape":
    case "CT_Picture":
    case "CT_Connector":
    case "CT_GraphicalObjectFrame":
    case "CT_GroupShape":
      return /<(?:\w+:)?cNvPr\b[^>]*?\sid="([^"]*)"/.exec(u.text)?.[1];
    case "CT_Relationship":
      return a.Id;
    case "CT_Override":
      return a.PartName;
    case "CT_Default":
      return a.Extension;
    case "CT_Sheet":
      return a.sheetId;
    case "CT_NumFmt":
      return a.numFmtId;
    case "CT_DefinedName":
      return `${a.name ?? ""}@${a.localSheetId ?? ""}`;
    default:
      return undefined;
  }
}
/**
 * Review 12, finding 8: a saved cell or row address -> its address before the declared row and
 * column ops (`shift:<row|col>:<at>:<n>`, L11's), so a row delete pairs each moved cell with itself.
 */
function unshift(shifts: readonly string[]): ((r: string) => string) | null {
  const ops = shifts.map((k) => /^shift:(row|col):(\d+):(-?\d+)$/.exec(k)).filter((m): m is RegExpExecArray => !!m).map((m) => ({ row: m[1] === "row", at: Number(m[2]), n: Number(m[3]) }));
  if (!ops.length) return null;
  const colNum = (s: string) => [...s].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
  const colName = (n: number) => {
    let s = "";
    for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
    return s;
  };
  return (r) => {
    const m = /^([A-Z]*)(\d*)$/.exec(r);
    if (!m) return r;
    let col = m[1] ? colNum(m[1]) : 0, row = m[2] ? Number(m[2]) : 0;
    for (const op of [...ops].reverse()) {
      const v = op.row ? row : col;
      if (!v || v < op.at) continue;
      // An insert: a new address has no source; a delete: what came after moved up.
      const was = op.n > 0 ? (v < op.at + op.n ? NaN : v - op.n) : v - op.n;
      if (op.row) row = was;
      else col = was;
    }
    return Number.isNaN(row) || Number.isNaN(col) ? "" : `${m[1] ? colName(col) : ""}${m[2] ? row : ""}`;
  };
}
/** A block with the addresses a row or column op moves left out (review 12, finding 8). */
const masked = (u: Unit) => (/^CT_(Cell|Row)$/.test(u.type.slice(u.type.indexOf("|") + 1)) ? u.text.replace(/\sr="[^"]*"/g, "") : u.text);
/** The block's markup without its text, one entry per element, for "most like". */
const markup = (u: Unit) => wrap(u).texts.map((t) => t.replace(/>[^<]*</g, "><"));

interface Job {
  saved: Unit;
  /** The original blocks it maps to (one when mapped, the hunk's for a group, the likest for an added block). */
  from: Unit[];
  /** A hunk whose original errors the saved blocks share; -1: `from` is the block's own. */
  group: number;
  /** An added block: its source is chosen later, by likeness, when it has errors. */
  added: boolean;
  label: string;
  /** The original blocks of its type the save removed (a join moves one's content into another), shared by the type's blocks. */
  spare: { units: Unit[]; group: number };
}

/** Map each changed saved block of one type to its original blocks. */
function mapType(ou: Unit[], su: Unit[], label: string, nextGroup: () => number, back: ((r: string) => string) | null): Job[] {
  const have = new Set(ou.map((u) => u.text));
  if (su.every((u) => have.has(u.text))) return [];
  const jobs: (Omit<Job, "spare"> & { spare?: Job["spare"] })[] = [];
  // a22 sweep (POI NumberFormatTests.xlsx, a row delete): with a declared row or column op, a
  // moved formula cell's masked content still differs (its references moved too), so alignment
  // pairs it with its neighbour. Cells and rows then map by the address read back through the
  // op: each to its own source, or to none when the op inserted it.
  if (back && su.length && /^CT_(Cell|Row)$/.test(su[0]!.type.slice(su[0]!.type.indexOf("|") + 1))) {
    const byR = new Map(ou.map((u) => [u.el.attributes.r, u] as const));
    const spare = { units: [] as Unit[], group: nextGroup() };
    return su.filter((u) => !have.has(u.text)).map((u) => {
      const r = u.el.attributes.r, o = r === undefined ? undefined : byR.get(back(r));
      return { saved: u, from: o ? [o] : [], group: -1, added: false, label, spare };
    });
  }
  const om = ou.map(masked), sm = su.map(masked);
  const aligned = ou.length + su.length > BIG ? null : alignWithin(om, sm, MAX_EDITS);
  let hunks: Hunk[];
  if (aligned) {
    hunks = aligned.hunks;
    // Masked-equal pairs whose bytes differ (a moved cell): each maps to its own original.
    for (const [i, j] of aligned.pairs) if (!have.has(su[j]!.text)) jobs.push({ saved: su[j]!, from: [ou[i]!], group: -1, added: false, label });
  } else {
    // shortcut: past BIG blocks or MAX_EDITS differences, pair by masked content, one to one;
    // the rest is one hunk. Upgrade if a real edit needs finer hunks there.
    const free = new Map<string, number[]>();
    om.forEach((m, i) => free.set(m, [...(free.get(m) ?? []), i]));
    const rest: number[] = [];
    sm.forEach((m, j) => {
      const i = free.get(m)?.shift();
      if (i === undefined) rest.push(j);
      else if (!have.has(su[j]!.text)) jobs.push({ saved: su[j]!, from: [ou[i]!], group: -1, added: false, label });
    });
    const left = new Set([...free.values()].flat());
    hunks = rest.length ? [{ o: [...left].sort((a, b) => a - b), s: rest, before: -1, after: -1 }] : [];
  }
  const spare = { units: hunks.filter((h) => !h.s.length).flatMap((h) => h.o.map((i) => ou[i]!)), group: nextGroup() };
  for (const h of hunks) {
    const s = h.s.filter((j) => !have.has(su[j]!.text)); // else a copy of an original block
    if (!s.length) continue;
    if (!h.o.length) {
      for (const j of s) jobs.push({ saved: su[j]!, from: [], group: -1, added: identity(su[j]!) === undefined, label });
      continue;
    }
    if (identity(su[s[0]!]!) !== undefined) {
      // By identity within the hunk; what is left on both sides (a row or column op moved it) shares, as a group.
      const byId = new Map(h.o.map((i) => [identity(ou[i]!), i] as const));
      const used = new Set<number>(), rest: number[] = [];
      for (const j of s) {
        const id = identity(su[j]!);
        // A cell or row a declared row or column op moved: its address before the op.
        const i = byId.get(id);
        if (i !== undefined && !used.has(i)) (used.add(i), jobs.push({ saved: su[j]!, from: [ou[i]!], group: -1, added: false, label }));
        else rest.push(j);
      }
      const oLeft = h.o.filter((i) => !used.has(i)), g = nextGroup();
      for (const j of rest) jobs.push({ saved: su[j]!, from: oLeft.map((i) => ou[i]!), group: oLeft.length ? g : -1, added: false, label });
      continue;
    }
    const g = nextGroup();
    for (const j of s) jobs.push({ saved: su[j]!, from: h.o.map((i) => ou[i]!), group: g, added: false, label });
  }
  return jobs.map((x) => ({ ...x, spare }));
}

/** The original block of the type an added block is most like: the one holding most of its markup (text left out), at least half. */
function likest(u: Unit, ou: Unit[]): Unit | undefined {
  const mine = markup(u);
  let best: Unit | undefined, score = 0.5;
  for (const o of ou) {
    if (o.type !== u.type) continue;
    const theirs = new Map<string, number>();
    for (const t of markup(o)) theirs.set(t, (theirs.get(t) ?? 0) + 1);
    let same = 0;
    for (const t of mine) {
      const n = theirs.get(t) ?? 0;
      if (n > 0) (theirs.set(t, n - 1), same++);
    }
    const s = same / mine.length;
    if (s > score || (s === score && !best)) (best = o, (score = s));
  }
  return best;
}

/**
 * New schema errors of an edited part: of the whole part, messages the original part does not
 * have (a19), and of each changed block and container, as above. null: no schema for the part's
 * root namespace.
 */
export function partProblems(was: string, now: string, scratch: string, shifts: readonly string[] = []): string[] | null {
  const rootFile = SCHEMAS.get(rootUri(now) ?? "");
  if (!rootFile) return null;
  const problems: string[] = [];
  // The whole part (a19), as a second net.
  const [wholeWas, wholeNow] = lint(rootFile, [mcPreprocess(was), mcPreprocess(now)], scratch).map((es) => es.map(([, m]) => m.replace(/\d+/g, "#")));
  const old = new Set(wholeWas);
  for (const x of wholeNow!) if (!old.has(x)) problems.push(x);
  // Review 12, finding 12: an mc:AlternateContent child that is neither Choice nor Fallback.
  const acWas = alternateContent(was), acNow = alternateContent(now);
  problems.push(...minus(acNow.strays, acWas.strays).map((s) => `${s}: mc:AlternateContent holds only mc:Choice and mc:Fallback`));
  const choices = Math.max(acWas.choices, acNow.choices);
  const back = unshift(shifts);
  const variants: (number | false)[] = [false, ...Array.from({ length: choices }, (_, k) => k)];
  const jobs: Job[] = [];
  const containers: { o: Unit | undefined; s: Unit; label: string }[] = [];
  let groups = 0;
  const originals = new Map<string, Unit[]>();
  for (const v of variants) {
    const label = v === false ? "" : v === 0 ? "(mc:Choice) " : `(mc:Choice ${v + 1}) `;
    const o = units(mcPreprocess(was, v)), s = units(mcPreprocess(now, v));
    const before = jobs.length;
    const isC = (u: Unit) => CONTAINERS.has(localOf(u.el.name));
    for (const type of new Set(s.filter((u) => !isC(u)).map((u) => u.type))) {
      const ou = o.filter((u) => u.type === type && !isC(u));
      originals.set(`${v}|${type}`, ou);
      // A loop, not push(...): a sheet of 100 000 moved cells overflows the stack (POI bug62181.xlsx).
      for (const j of mapType(ou, s.filter((u) => u.type === type && !isC(u)), label, () => groups++, back)) jobs.push(j);
    }
    const changed = new Set(jobs.slice(before).map((x) => x.saved.el));
    for (const x of jobs.slice(before)) wrap(x.saved, changed);
    for (const name of CONTAINERS) {
      const oc = o.filter((u) => localOf(u.el.name) === name), sc = s.filter((u) => localOf(u.el.name) === name);
      sc.forEach((u, i) => containers.push({ o: oc[i], s: u, label }));
    }
  }
  const first = validate(jobs.map((x) => x.saved), scratch);
  // An added block with errors: its source, by likeness.
  jobs.forEach((x, k) => {
    if (x.added && first[k]!.length) {
      const like = likest(x.saved, originals.get(`${variantOf(x.label)}|${x.saved.type}`) ?? []);
      if (like) x.from = [like];
    }
  });
  const need = [...new Set(jobs.flatMap((x, k) => (first[k]!.length ? [...x.from, ...x.spare.units] : [])))];
  const needErrs = validate(need, scratch);
  const errs = new Map(need.map((u, i) => [u, needErrs[i]!] as const));
  // Each group's original errors, shared; each mapped block's, its own.
  const budget = new Map<number, string[]>();
  jobs.forEach((x, k) => {
    if (!first[k]!.length) return;
    let left: string[];
    if (x.group >= 0) {
      if (!budget.has(x.group)) budget.set(x.group, x.from.flatMap((u) => errs.get(u)!.map((e) => e.key)));
      left = budget.get(x.group)!;
    } else left = x.added ? [] : x.from.flatMap((u) => errs.get(u)!.map((e) => e.key));
    if (!budget.has(x.spare.group)) budget.set(x.spare.group, x.spare.units.flatMap((u) => errs.get(u)!.map((e) => e.key)));
    const spare = budget.get(x.spare.group)!;
    const extra = first[k]!.filter((e) => {
      for (const pool of [left, spare]) {
        const i = pool.indexOf(e.key);
        if (i >= 0) return pool.splice(i, 1), false;
      }
      return ![...x.from, ...x.spare.units].some((u) => u.text.includes(e.text));
    });
    if (extra.length && problems.length < 5) problems.push(`${x.label}${extra[0]!.key.replace(/\{[^}]*\}/g, (m) => (m.length > 40 ? "{…}" : m))}`);
  });
  for (const c of containers) problems.push(...containerProblems(c.o, c.s, scratch).slice(0, 1).map((p) => c.label + p));
  return [...new Set(problems)];
}
const variantOf = (label: string) => (label === "" ? "false" : label === "(mc:Choice) " ? "0" : String(Number(/\d+/.exec(label)![0]) - 1));

/** `a` less `b`, counted. */
function minus(a: string[], b: string[]): string[] {
  const left = [...b];
  return a.filter((x) => {
    const i = left.indexOf(x);
    return i >= 0 ? (left.splice(i, 1), false) : true;
  });
}

/** A container: its start tag (with the namespaces in scope), each child on one line (a block child a stand-in), its end tag. */
function render(u: Unit): { head: string; kids: string[]; tail: string } {
  const { idx, el } = u;
  const t = u.type.slice(u.type.indexOf("|") + 1);
  const head = `<u:${t}${declsOf(idx, el)}` + flat(idx.text.slice(el.start + el.name.length + 1, el.selfClosing ? el.end - 2 : el.contentStart - 1)) + ">";
  const kids = el.selfClosing ? [] : idx.children(el).map((k) => {
    const stand = STAND_IN[typeOf(idx, k)];
    return flat(stand === undefined ? idx.text.slice(k.start, k.end) : standIn(idx, k, stand));
  });
  return { head, kids, tail: `</u:${t}>` };
}

/** Review 12, finding 11: order errors of a changed container the original container does not have. */
function containerProblems(o: Unit | undefined, s: Unit, scratch: string): string[] {
  const f = SCHEMAS.get(s.type.split("|")[0]!);
  if (!f) return [];
  const rs = render(s), ro = o ? render(o) : null;
  if (ro && ro.head === rs.head && ro.kids.length === rs.kids.length && ro.kids.every((k, i) => k === rs.kids[i])) return [];
  const name = localOf(s.el.name);
  const errors = (r: { head: string; kids: string[]; tail: string }[]) =>
    lint(f, r.map((x) => `<u:units xmlns:u="${UNIT_NS}">\n${x.head}\n${x.kids.join("\n")}\n${x.tail}\n</u:units>\n`), scratch).map((es, k) =>
      es.filter(([, m]) => POSITION.test(m)).map(([ln, m]) => ({ kid: ln - 3, key: `${name}${ln - 3 >= 0 && ln - 3 < r[k]!.kids.length ? "/" + (/^<([\w.:-]+)/.exec(r[k]!.kids[ln - 3]!)?.[1] ?? "") : ""}: ${m}` })),
    );
  let sk = [...rs.kids], ok = ro ? [...ro.kids] : [];
  let eo = ro ? errors([{ ...ro, kids: ok }])[0]! : [];
  // An original error hides the rest of the content. Repair it in both, the same way, a few
  // times. A child "not expected" where nothing more is (no "Expected is"): the child before it
  // is the misplaced one (a w:sectPr before the last paragraph), leave that out. Otherwise leave
  // the child out, or, when its parent requires it (the next error expects it), move it to just
  // before the child the validator then expected it at. (libxml2 takes seconds to word an error in
  // a large content model such as w:body's, so each repair is one more run, not a search.)
  const nameOf = (k: string) => localOf(/^<([\w.:-]+)/.exec(k)?.[1] ?? "");
  const without = (kids: string[], c: string) => {
    const j = kids.indexOf(c);
    return j < 0 ? null : kids.filter((_, i) => i !== j);
  };
  for (let round = 0; round < 3 && eo.length; round++) {
    const e = eo[0]!, k = e.kid;
    if (k < 0 || k >= ok.length) break;
    const after = !/Expected is/.test(e.key);
    if (after && k === 0) break;
    const c = ok[after ? k - 1 : k]!;
    let o2 = without(ok, c)!, s2 = without(sk, c);
    if (!s2) break;
    if (!after) {
      const [e2] = errors([{ ...ro!, kids: o2 }])[0]!;
      if (e2 && e2.kid >= 0 && e2.kid < o2.length && new RegExp(`\\}${nameOf(c)}\\b`).test(e2.key.split("Expected is")[1] ?? "")) {
        const at = o2[e2.kid]!, b = s2.indexOf(at);
        if (b < 0) break;
        o2 = [...o2.slice(0, e2.kid), c, ...o2.slice(e2.kid)];
        s2 = [...s2.slice(0, b), c, ...s2.slice(b)];
      }
    }
    (ok = o2), (sk = s2);
    eo = errors([{ ...ro!, kids: ok }])[0]!;
  }
  // The saved container, repaired the same way, once.
  const es = errors([{ ...rs, kids: sk }])[0]!;
  return minus(es.map((e) => e.key), eo.map((e) => e.key));
}
