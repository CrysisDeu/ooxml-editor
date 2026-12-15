import fs from "node:fs";
import path from "node:path";
import os from "node:os";
import crypto from "node:crypto";
import { execFileSync } from "node:child_process";
import { configure, Uint8ArrayReader, Uint8ArrayWriter, ZipReader, type Entry, type FileEntry } from "@zip.js/zip.js";
import { decodeXmlText, indexXml, readEntryData, type XmlIndex, type XmlElementSpan } from "@ooxml-editor/opc-patch";
import { compareDocx, compareRenders, compareXlsx, type Viewer } from "./viewer.js";
import { docxBudget, pagesFit, viewerPagesFree, type DocxBudget } from "./docx-rules.js";
import { checkInside } from "./inside.js";
import { structureProblems } from "./structure.js";
import { sheetStructure } from "./sheet-structure.js";
import { unpreservedSpace } from "./ws.js";
import { asWPrefix, mainPart } from "./main-part.js";
import { relId, undeclaredPrefixes, unknownNames } from "@ooxml-editor/keys";
import { keyedNamespaces, REL_NS } from "./docx-features.js";
import { contentTypeProblems, contentTypes, familyProblems, kindOf, mediaTypeProblems, relationships, rootUri } from "./added.js";
import { declaredNoteCells } from "./xlsx-notes.js";
import { newErrors, schemaErrors } from "./schema.js";
import { partProblems } from "./schema-units.js";
import { formulaProblems, shapeProblems, slideSize } from "./cell-checks.js";
import { pictureBoxes, pictureImages, slideNumberBoxes, slidePlan } from "./pptx-slides.js";
import { referenceProblems } from "./references.js";
import { mergeShiftProblems, newSlideProblems, noteProblems } from "./op-results.js";
import { OPLOG_PART, oracleProblems } from "./oracle.js";
import { INPUT_PART, inputOps, type InputEvent } from "./input-ops.js";
import { xlsxInputProblems, xlsxShiftProblems } from "./oracle-xlsx.js";

configure({ useWebWorkers: false });

/** PARTIAL (L14 only): no difference found, but part of what the user did was not followed; the detail says what. */
export type Status = "PASS" | "FAIL" | "N/A" | "PARTIAL";
export interface RuleResult {
  id: string;
  status: Status;
  detail: string;
}
export interface DeclaredEdit {
  part: string;
  element: string;
  /** Keys of the children inside `element` that changed (L11), e.g. "shape:4", "cell:C7", "shape:4/txBody". */
  changed?: string[];
  /** The element only gains content at its end (shared strings, content types, rels). */
  append?: boolean;
}
export interface CheckOptions {
  edits: DeclaredEdit[];
  /** Entries the save adds or removes on purpose (a new or deleted sheet). L1 accepts exactly these. */
  added?: string[];
  removed?: string[];
  /**
   * f1: added PPTX slide parts that are a pasted slide (`--pasted part`; review 14: from another deck or this one).
   * Their names may come from another deck, so L5 does not hold them to this deck's slides; nor are they held to a
   * new slide's empty placeholders (op-results.ts); everything else
   * (well-formed, prefixes, L12, and L13 with no schema error at all) still applies.
   */
  pasted?: string[];
  /**
   * Review 13, finding 3: added parts that are a copy of an original part (Duplicate Slide: the slide and
   * its notes page), as [added, source]. A copy the save does not also declare edited equals its source
   * byte for byte, and its relationships are the source's (the ones to its own notes page or slide aside).
   */
  copies?: [string, string][];
  /** Run L8-L10 (LibreOffice and OOXML Viewer). */
  reopen: boolean;
  viewer?: Viewer;
  soffice?: string;
  scratch?: string;
}

/** `part#element`, `part#element{key,key}` (changed children) or `part#element+` (append-only). */
export function parseEdit(s: string): DeclaredEdit {
  const i = s.indexOf("#");
  if (i <= 0 || i === s.length - 1) throw new Error(`--edit wants part#element, got ${s}`);
  let el = s.slice(i + 1);
  const out: DeclaredEdit = { part: s.slice(0, i), element: el };
  const m = /^([^{]*)\{(.*)\}$/.exec(el); // keys may hold braces themselves (ext:{GUID})
  if (m) {
    out.element = el = m[1]!;
    out.changed = m[2]!.split(",").map((k) => k.trim()).filter(Boolean);
  }
  if (el.endsWith("+")) {
    out.element = el.slice(0, -1);
    out.append = true;
  }
  return out;
}

/** The written form parseEdit reads. */
export function formatEdit(e: DeclaredEdit): string {
  return `${e.part}#${e.element}${e.append ? "+" : ""}${e.changed ? `{${e.changed.join(",")}}` : ""}`;
}

async function readZip(bytes: Uint8Array): Promise<Entry[]> {
  return new ZipReader(new Uint8ArrayReader(bytes)).getEntries();
}
const files = (es: Entry[]) => new Map(es.filter((e): e is FileEntry => !e.directory).map((e) => [e.filename, e]));
const inflate = (e: FileEntry) => readEntryData(e, { checkCrc32: true });
/** Sheets listed in an XLSX package's workbook part (LibreOffice prints one page each). */
async function xlsxSheetCount(es: Entry[], wbPart: string | null): Promise<number> {
  const wb = wbPart ? files(es).get(wbPart) : undefined;
  if (!wb) return -1;
  return (decodeXmlText(await inflate(wb)).match(/<(\w+:)?sheet\s/g) ?? []).length;
}
const raw = (e: FileEntry) => readEntryData(e, { passThrough: true });
const eq = (a: Uint8Array, b: Uint8Array) => Buffer.compare(a, b) === 0;
/** `now` less `was`, counted (review 11, finding 3: a new copy of an old problem is new). */
const minusAll = (now: string[], was: string[]) => {
  const left = new Map<string, number>();
  for (const x of was) left.set(x, (left.get(x) ?? 0) + 1);
  return now.filter((x) => {
    const n = left.get(x) ?? 0;
    return n > 0 ? (left.set(x, n - 1), false) : true;
  });
};
const isXmlName = (n: string) => /\.(xml|rels|vml)$/i.test(n);

/** Start tags per name and attributes per name, outside [skipStart, skipEnd). */
export function countTags(idx: XmlIndex, skip?: { start: number; end: number }): Map<string, number> {
  const m = new Map<string, number>();
  for (const el of idx.elements) {
    if (skip && el.start >= skip.start && el.start < skip.end) continue;
    m.set("<" + el.name, (m.get("<" + el.name) ?? 0) + 1);
    for (const a of Object.keys(el.attributes)) m.set("@" + a, (m.get("@" + a) ?? 0) + 1);
  }
  return m;
}
export function countDelta(a: Map<string, number>, b: Map<string, number>): [string, number][] {
  const keys = new Set([...a.keys(), ...b.keys()]);
  const out: [string, number][] = [];
  for (const k of keys) {
    const d = (b.get(k) ?? 0) - (a.get(k) ?? 0);
    if (d !== 0) out.push([k, d]);
  }
  return out.sort((x, y) => Math.abs(y[1]) - Math.abs(x[1]));
}
const fmtDelta = (d: [string, number][], n = 4) => d.slice(0, n).map(([k, v]) => `${k} ${v > 0 ? "+" : ""}${v}`).join(", ");

function innermost(idx: XmlIndex, from: number, to: number): XmlElementSpan | undefined {
  let best: XmlElementSpan | undefined;
  for (const el of idx.elements) {
    // A pure insertion at an element's start or end edge is outside it (H5: the
    // element that just ended is not the one that changed).
    if (from === to && (from === el.start || from === el.end)) continue;
    if (el.start <= from && to <= el.end && (!best || el.depth > best.depth)) best = el;
  }
  return best;
}

export async function checkRoundtrip(original: Uint8Array, saved: Uint8Array, opt: CheckOptions): Promise<RuleResult[]> {
  // Review 16, finding 1: the user's input, recorded outside the editors (input-recorder), rides with the declaration
  // as one pseudo edit; it is not an edit. An op log an editor wrote (review 15's `[ops]`) is not read any more.
  const inputLog = opt.edits.filter((e) => e.part === INPUT_PART).flatMap((e) => e.changed ?? []).map((k) => JSON.parse(decodeURIComponent(k)) as InputEvent);
  if (opt.edits.some((e) => e.part === INPUT_PART || e.part === OPLOG_PART)) opt = { ...opt, edits: opt.edits.filter((e) => e.part !== INPUT_PART && e.part !== OPLOG_PART) };
  const out: RuleResult[] = [];
  const add = (id: string, ok: boolean | null, detail: string) => out.push({ id, status: ok === null ? "N/A" : ok ? "PASS" : "FAIL", detail });
  const oe = await readZip(original);
  const se = await readZip(saved);

  // L1 entries
  const on = oe.map((e) => e.filename), sn = se.map((e) => e.filename);
  const dupS = sn.length - new Set(sn).size;
  const declAdded = new Set(opt.added ?? []), declRemoved = new Set(opt.removed ?? []);
  {
    const missing = on.filter((n) => !sn.includes(n)), added = sn.filter((n) => !on.includes(n));
    const undeclaredMissing = missing.filter((n) => !declRemoved.has(n)), undeclaredAdded = added.filter((n) => !declAdded.has(n));
    const notRemoved = [...declRemoved].filter((n) => sn.includes(n)), notAdded = [...declAdded].filter((n) => !sn.includes(n));
    // Entries both files keep must keep their relative order.
    const keptO = on.filter((n) => sn.includes(n)), keptS = sn.filter((n) => on.includes(n));
    const orderOk = keptO.length === keptS.length && keptO.every((n, i) => n === keptS[i]);
    const ok = dupS === 0 && orderOk && !undeclaredMissing.length && !undeclaredAdded.length && !notRemoved.length && !notAdded.length;
    const problems = [
      undeclaredMissing.length && `undeclared missing ${undeclaredMissing.length} [${undeclaredMissing.slice(0, 3).join(" ")}]`,
      undeclaredAdded.length && `undeclared added ${undeclaredAdded.length} [${undeclaredAdded.slice(0, 3).join(" ")}]`,
      notRemoved.length && `declared removed but present [${notRemoved.slice(0, 3).join(" ")}]`,
      notAdded.length && `declared added but absent [${notAdded.slice(0, 3).join(" ")}]`,
      !orderOk && "order differs",
      dupS && `${dupS} duplicates`,
    ].filter(Boolean);
    const declaredNote = declAdded.size + declRemoved.size ? `; declared +${declAdded.size} -${declRemoved.size}` : "";
    add("L1 entries", ok, ok ? `${sn.length} entries, kept ones in the same order${declaredNote}` : problems.join(", ") + declaredNote);
  }

  // L2-L4
  const of = files(oe), sf = files(se);
  const textOf = (m: Map<string, FileEntry>) => async (n: string) => (m.has(n) ? decodeXmlText(await inflate(m.get(n)!)) : null);
  // p-xlsx: the main part found as OPC names parts (case-insensitive, "\\" read as "/": POI 49609.xlsx), named as the ZIP has it.
  const opcName = (n: string) => (of.has(n) ? n : [...of.keys()].find((k) => k.replace(/\\/g, "/").toLowerCase() === n.toLowerCase()));
  const found = await mainPart(on.map((n) => n.replace(/\\/g, "/")), async (n) => {
    const k = opcName(n);
    return k ? textOf(of)(k) : null;
  });
  const main = { ...found, part: found.part ? (opcName(found.part) ?? found.part) : found.part };
  const declared = new Set(opt.edits.map((e) => e.part));
  const changed: string[] = [];
  const notDeclaredChanged: string[] = [];
  const rawDiff: string[] = [];
  const deltas: string[] = [];
  for (const [name, o] of of) {
    const s = sf.get(name);
    if (!s) continue; // reported by L1
    const [ob, sb] = [await inflate(o), await inflate(s)];
    const same = eq(ob, sb);
    if (!same) changed.push(name);
    if (declared.has(name)) continue;
    if (!same) {
      notDeclaredChanged.push(name);
      if (isXmlName(name) && deltas.length < 3) {
        try {
          const d = countDelta(countTags(indexXml(decodeXmlText(ob))), countTags(indexXml(decodeXmlText(sb))));
          if (d.length) deltas.push(`${name}: ${fmtDelta(d)}`);
        } catch {
          /* not XML we can read; L2 still fails */
        }
      }
    }
    const rawSame = o.compressionMethod === s.compressionMethod && (o.signature ?? 0) === (s.signature ?? 0) && eq(await raw(o), await raw(s));
    if (!rawSame) rawDiff.push(name);
  }
  const outsideCount = [...of.keys()].filter((n) => !declared.has(n) && sf.has(n)).length;
  add("L2 parts-identical", notDeclaredChanged.length === 0, notDeclaredChanged.length === 0 ? `${outsideCount} parts identical` : `${notDeclaredChanged.length} undeclared parts changed, e.g. ${notDeclaredChanged.slice(0, 3).join(" ")}${deltas.length ? `; count delta ${deltas.join(" | ")}` : ""}`);
  add("L3 raw-copy", rawDiff.length === 0, rawDiff.length === 0 ? `${outsideCount} parts copied compressed` : `${rawDiff.length} parts recompressed or changed, e.g. ${rawDiff.slice(0, 3).join(" ")}`);
  const unchangedDeclared = [...declared].filter((p) => !changed.includes(p) && !declAdded.has(p));
  add("L4 changed-parts", notDeclaredChanged.length === 0 && unchangedDeclared.length === 0, `changed ${changed.length} (declared ${declared.size})${unchangedDeclared.length ? `; declared but unchanged: ${unchangedDeclared.join(" ")}` : ""}`);

  // L12 (reported last): the package hangs together; only problems the original does not have count.
  const structO = await structureProblems(on, async (n) => inflate(of.get(n)!));
  const structS = await structureProblems(sn, async (n) => inflate(sf.get(n)!));
  const newStruct = minusAll(structS, structO);
  if (main.ext === ".xlsx") {
    const xmlOf = (m: Map<string, FileEntry>) => async (n: string) => indexXml(decodeXmlText(await inflate(m.get(n)!)));
    const so = await sheetStructure(on, xmlOf(of)), ss = await sheetStructure(sn, xmlOf(sf));
    newStruct.push(...minusAll(ss.problems, so.problems));
    // A sheet-local name stays on its sheet (by r:id) through sheet moves, renames and deletes.
    const moved = ss.localNames.filter((x) => !so.localNames.includes(x));
    if (moved.length) newStruct.push(`definedName ${moved[0]!.split("@")[0]} now belongs to another sheet (localSheetId not renumbered)`);
    // Review 8, finding 4: a pivot cache still reads the sheet it read (by r:id), whatever its name now.
    const repointed = ss.pivotSources.filter((x) => !so.pivotSources.includes(x));
    if (repointed.length) newStruct.push(`${repointed[0]!.split("#")[0]}: a pivot cache now reads another sheet`);
  }
  // Review 13 (findings 2, 4, 7, 10, 12): references between parts name items that are there (references.ts).
  {
    const rd = (m: Map<string, FileEntry>) => async (n: string) => (m.has(n) ? inflate(m.get(n)!) : null);
    // Review 14, finding 2: the rows are held to the filter only when the save sets or changes it and moves no rows.
    const filterSheets = new Set(opt.edits.filter((e) => (e.changed ?? []).includes("autoFilter") && !(e.changed ?? []).some((k) => k.startsWith("shift:"))).map((e) => e.part));
    newStruct.push(...minusAll(await referenceProblems(main.ext, sn, rd(sf), rd(of), { filterSheets }), await referenceProblems(main.ext, on, rd(of), undefined, { filterSheets })));
    // Review 14, findings 4-7: what the operations made or moved is what they declared (op-results.ts), and a kept
    // DOCX picture shows the same image with the same look.
    const opcText = (m: Map<string, FileEntry>) => async (n: string) => {
      const k = m.has(n) ? n : [...m.keys()].find((x) => x.replace(/\\/g, "/").toLowerCase() === n.replace(/\\/g, "/").toLowerCase());
      return k ? textOf(m)(k) : null;
    };
    newStruct.push(...(await noteProblems(opt.edits, opcText(sf))), ...(await mergeShiftProblems(opt.edits, opcText(of), opcText(sf))));
    // Review 15, finding 4: what a row or column op moves (formulas, ranges, names, notes), from the op itself.
    if (main.ext === ".xlsx") newStruct.push(...(await xlsxShiftProblems(opt.edits, opcText(of), opcText(sf))));
    // Review 16, findings 7 and 8: what the recorded command (input-recorder) puts in its cells.
    if (main.ext === ".xlsx" && inputLog.length) newStruct.push(...(await xlsxInputProblems(inputLog.filter((e) => e.t === "c").map((e) => ({ m: String(e.m), a: (e.a as unknown[]) ?? [] })), opcText(of), opcText(sf))));
    if (main.ext === ".pptx") {
      const fresh = [...declAdded].filter((n) => /^ppt\/slides\/[^/]+\.xml$/.test(n) && sf.has(n) && !(opt.copies ?? []).some(([c]) => c === n) && !opt.pasted?.includes(n));
      newStruct.push(...(await newSlideProblems(fresh, opt.edits, textOf(sf))));
    }
    if (main.ext === ".docx")
      for (const p of changed.filter((n) => /^word\/[^/]+\.xml$/.test(n))) {
        const [a, b] = [await pictureImages(original, p), await pictureImages(saved, p)];
        for (const [id, h] of a) if (b.has(id) && b.get(id) !== h) newStruct.push(`${p}: picture ${id} shows another image or another look`);
      }
  }
  // Review 13, finding 4: the slide order the editor's model holds (`order:<r:id> <r:id> …` on presentation.xml) is the saved one.
  for (const ed of opt.edits.filter((e) => e.part === "ppt/presentation.xml"))
    for (const k of (ed.changed ?? []).filter((x) => x.startsWith("order:"))) {
      const t = (await textOf(sf)(ed.part)) ?? "";
      const now = [...t.matchAll(/<p:sldId\b[^>]*>/g)].map((m) => /\sr:id="([^"]*)"/.exec(m[0])?.[1] ?? "").join(" ");
      if (now !== k.slice(6)) newStruct.push(`${ed.part}: the slides are in the order ${now}, not ${k.slice(6)} (the operations' order)`);
    }
  for (const [n, src] of opt.copies ?? []) {
    // A copy the same save also edits is compared with its source in the L5-L11 loop below (review 14, finding 4).
    if (!declAdded.has(n) || declared.has(n) || !sf.has(n)) continue;
    if (!of.has(src)) newStruct.push(`${n}: declared a copy of ${src}, which the original does not have`);
    else if (!eq(await inflate(of.get(src)!), await inflate(sf.get(n)!))) newStruct.push(`${n}: not the same as ${src}, of which it is a copy`);
    const relsName = (x: string) => path.posix.join(path.posix.dirname(x), "_rels", path.posix.basename(x) + ".rels");
    const rels = async (m: Map<string, FileEntry>, x: string) =>
      [...((await textOf(m)(relsName(x))) ?? "").matchAll(/<(?:\w+:)?Relationship\b[^>]*>/g)].map((r) => {
        const at = (a: string) => new RegExp(`\\s${a}="([^"]*)"`).exec(r[0])?.[1] ?? "";
        return `${at("Id")} ${at("Type")} ${/\/(notesSlide|slide)$/.test(at("Type")) ? "" : at("Target")} ${at("TargetMode")}`;
      }).sort().join("\n");
    if (of.has(src) && (await rels(of, src)) !== (await rels(sf, n))) newStruct.push(`${n}: its relationships are not those of ${src}, of which it is a copy`);
  }
  const mainText = main.part ? await textOf(of)(main.part) : null;
  const strict = !!mainText && /^[\s\S]*?<[^?!][^>]*\sxmlns(?::[\w.-]+)?="http:\/\/purl\.oclc\.org\/ooxml\//.test(mainText.slice(0, 2000));
  // Review 11, findings 4 and 6: the formulas a save writes parse; a slide's shapes have a size
  // and lie on the slide (cell-checks.ts; counted, original problems aside).
  if (main.ext === ".xlsx") {
    const xml = changed.filter(isXmlName), olds = await Promise.all(xml.map((p) => textOf(of)(p)));
    for (const [i, p] of xml.entries()) newStruct.push(...(await formulaProblems(p, olds[i]!, await textOf(sf)(p), olds.filter((_, k) => k !== i))));
  }
  if (main.ext === ".pptx") {
    const size = slideSize(main.part ? await textOf(sf)(main.part) : null);
    for (const p of changed.filter(isXmlName)) newStruct.push(...minusAll(shapeProblems(p, await textOf(sf)(p), size), shapeProblems(p, await textOf(of)(p), size)));
    // Review 13, finding 5: no editor operation swaps a kept picture's image (a new picture is a new shape).
    for (const p of changed.filter((n) => /^ppt\/slides\/[^/]+\.xml$/.test(n))) {
      const [a, b] = [await pictureImages(original, p), await pictureImages(saved, p)];
      for (const [id, h] of a) if (b.has(id) && b.get(id) !== h) newStruct.push(`${p}: picture ${id} shows another image or another look`);
    }
  }
  // Review 9, finding 8: a Strict package names its relationships in the Strict namespace (and a
  // Transitional one in the Transitional): a relationship Type the original does not use must agree.
  {
    const TRANS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/", PURL = "http://purl.oclc.org/ooxml/officeDocument/relationships/";
    const types = async (names: string[], m: Map<string, FileEntry>) => {
      const out = new Set<string>();
      for (const n of names.filter((x) => x.endsWith(".rels") && m.has(x)))
        for (const t of decodeXmlText(await inflate(m.get(n)!)).matchAll(/\sType="([^"]*)"/g)) out.add(t[1]!);
      return out;
    };
    const to = await types(on, of), ts = await types(sn, sf);
    const wrong = [...ts].filter((t) => !to.has(t) && (strict ? t.startsWith(TRANS) : t.startsWith(PURL)));
    if (wrong.length) newStruct.push(`a relationship Type ${wrong[0]} in a ${strict ? "Strict" : "Transitional"} package`);
  }
  // Review 10, findings 3-5: an added part is of a kind the package already has (its content
  // type, its relationship's type and its root namespace agree with the original's parts of that
  // kind), and no edited or added part takes up the other conformance class (added.ts).
  const addedXml = [...declAdded].filter((n) => isXmlName(n) && sf.has(n));
  const ctO = await contentTypes(on, textOf(of)), ctS = await contentTypes(sn, textOf(sf));
  newStruct.push(...(await mediaTypeProblems([...declAdded].filter((n) => !isXmlName(n) && sf.has(n)), ctS, async (n) => (sf.has(n) ? inflate(sf.get(n)!) : null))));
  newStruct.push(...contentTypeProblems(addedXml, ctO, await relationships(on, textOf(of)), ctS, await relationships(sn, textOf(sf)), main.ext === ".docx"));
  /** Added part -> the original part of its kind and that part's text. */
  const kinds = new Map<string, { part: string; text: string }>();
  for (const n of addedXml) {
    // Review 15, finding 2: a declared copy is compared with its own source, not the first part of its kind.
    const src = opt.copies?.find(([c]) => c === n)?.[1];
    const k = src && of.has(src) ? src : kindOf(n, ctS, on, ctO);
    const kt = k ? await textOf(of)(k) : null;
    const nt = (await textOf(sf)(n)) ?? "";
    if (k && kt !== null) {
      kinds.set(n, { part: k, text: kt });
      const [a, b] = [rootUri(kt), rootUri(nt)];
      if (a !== null && b !== null && a !== b) newStruct.push(`${n}: root element in ${b ? `namespace ${b}` : "no namespace"}, but ${k} (the same content type) is in ${a || "no namespace"}`);
    }
    newStruct.push(...familyProblems(n, null, nt, strict));
  }
  for (const p of declared) if (changed.includes(p) && isXmlName(p)) newStruct.push(...familyProblems(p, await textOf(of)(p), (await textOf(sf)(p)) ?? "", strict));
  const l12: RuleResult = { id: "L12 package-structure", status: newStruct.length ? "FAIL" : "PASS", detail: newStruct.length ? `${newStruct.length} new problems: ${newStruct.slice(0, 4).join("; ")}` : `content types, relationships and reachability ok${structO.length ? ` (${structO.length} problems already in the original)` : ""}` };
  const isDocx = oe.some((e) => e.filename === "word/document.xml");
  let l11: RuleResult = { id: "L11 inside-declared", status: "N/A", detail: "no edit declared" };
  const r11: string[] = [];
  let ok11 = true;
  /** part -> shape ids (PPTX) or cell refs (XLSX) the edit touched, for L10 masks; null = cannot tell. */
  const touched = new Map<string, string[] | null>();

  // L13 (reported last; review 10, findings 1-3): edited and added parts against the ECMA-376 schemas.
  const shiftsOf = (p: string) => opt.edits.filter((e) => e.part === p).flatMap((e) => e.changed ?? []).filter((k) => k.startsWith("shift:"));
  // Review 15, finding 3: an added copy or pasted slide is its source edited: errors its source already has are not new.
  const sourceOf = (n: string) => {
    const src = opt.copies?.find(([c]) => c === n)?.[1];
    if (src && of.has(src)) return src;
    return opt.pasted?.includes(n) ? (kinds.get(n)?.part ?? null) : null;
  };
  const l13 = await schemaRule([...declared].filter((p) => changed.includes(p) && isXmlName(p)), addedXml, textOf(of), textOf(sf), opt.scratch ?? os.tmpdir(), shiftsOf, sourceOf);
  // L14 (review 15): the saved text bodies and created slides are what the recorded operations give (oracle.ts).
  let l14: RuleResult | null = null;
  if (inputLog.length && (main.ext === ".pptx" || main.ext === ".docx")) {
    const f = main.ext === ".pptx" ? "pptx" : "docx";
    const io = await inputOps(inputLog, f, textOf(of), textOf(sf));
    const opLog = io.ops;
    const r = await oracleProblems(opLog, f, textOf(of), textOf(sf), opt.edits);
    r.problems.unshift(...io.problems);
    // An image the user inserted (its bytes' SHA-256 is in the input log): each added image is one of them.
    const inserted = new Set(opLog.flatMap((o) => (o.k === "insert-picture" ? [o.sha] : [])));
    if (inserted.size)
      for (const n of [...declAdded].filter((x) => /\/media\/[^/]+$/.test(x) && sf.has(x))) {
        const h = crypto.createHash("sha256").update(await inflate(sf.get(n)!)).digest("hex");
        if (!inserted.has(h)) r.problems.push(`${n}: the added image is not one the user inserted`);
      }
    const cover = `${r.checked} text bodies compared, ${r.opaque} not followed, ${r.unknown} paragraphs not followed${r.gaveUp ? `; stopped: ${r.gaveUp}` : ""}`;
    // r18 (review 17, finding 3): what the oracle did not follow is its own status, never a silent PASS.
    const partial = !!r.gaveUp || r.opaque > 0 || r.unknown > 0;
    l14 = { id: "L14 expected-result", status: r.problems.length ? "FAIL" : partial ? "PARTIAL" : "PASS", detail: r.problems.length ? `${r.problems.length} differences from what the ${inputLog.length} recorded inputs give: ${r.problems.slice(0, 3).join("; ")} (${cover})` : `what the ${inputLog.length} recorded inputs give: ${cover}` };
  }
  const finish = () => {
    out.push(l11, l12, l13);
    if (l14) out.push(l14);
    return out;
  };

  // L5-L7
  /** L5 for an added part: well-formed, prefixes declared, and (review 10, finding 3) names its kind has or the editors write. */
  const addedProblem = async (n: string): Promise<string | null> => {
    try {
      const idx = indexXml(decodeXmlText(await inflate(sf.get(n)!)));
      const und = undeclaredPrefixes(idx);
      if (und.length) return `undeclared namespace prefix ${und.slice(0, 3).join(", ")}`;
      const k = kinds.get(n);
      const pasted = !!opt.pasted?.includes(n) && declAdded.has(n) && /^ppt\/slides\/[^/]+\.xml$/.test(n) && k?.part.startsWith("ppt/slides/");
      const moved = k && !pasted ? unknownNames(indexXml(k.text), idx) : [];
      if (moved.length) return `names ${k!.part} (its kind) does not have there and the editors do not write: ${moved.slice(0, 3).join(", ")}`;
      return null;
    } catch (e) {
      return (e as Error).message.slice(0, 60);
    }
  };
  if (opt.edits.length === 0) {
    if (addedXml.length) {
      const bad: string[] = [];
      for (const n of addedXml) {
        const p = await addedProblem(n);
        if (p) bad.push(`${n}: ${p}`);
      }
      add("L5 well-formed", bad.length === 0, bad.length ? bad.join("; ") : `${addedXml.length} added parts ok`);
    } else add("L5 well-formed", null, "no edit declared");
    for (const id of ["L6 one-element", "L7 counts-outside"]) add(id, null, "no edit declared");
  } else {
    const r5: string[] = [], r6: string[] = [], r7: string[] = [];
    const spaceChecked = new Set<string>();
    let ok5 = true, ok6 = true, ok7 = true;
    // Review 14, findings 1 and 4: a declared copy that its own declaration edits is compared with its source, as an
    // edited part is with its original (so the copy of an edited slide carries that edit's keys); an added part that
    // is not a copy (a new slide) is held by newSlideProblems.
    const copyOf = new Map(opt.copies ?? []);
    for (const ed of opt.edits) {
      const o = of.get(ed.part) ?? (copyOf.has(ed.part) ? of.get(copyOf.get(ed.part)!) : undefined), s = sf.get(ed.part);
      if (!o && declAdded.has(ed.part) && !copyOf.has(ed.part)) continue;
      if (!o || !s) {
        ok5 = ok6 = ok7 = false;
        r5.push(`${ed.part} missing`);
        continue;
      }
      let ot = decodeXmlText(await inflate(o));
      let st: string, si: XmlIndex;
      try {
        st = decodeXmlText(await inflate(s));
        si = indexXml(st);
        // Review 6, finding 2: every prefix used is declared (new problems only).
        const oIdx = indexXml(ot);
        const was = new Set(undeclaredPrefixes(oIdx));
        const now = undeclaredPrefixes(si).filter((x) => !was.has(x));
        // Review 9, findings 1-3 (the class of r7 #1, r8 #1-3): every name is the original's, under
        // the same parent and in the same namespaces, or one the editors write (ooxml-keys names.ts).
        // f3 (A5, A6): namespaces a declared link:/drawing: key brings, in DOCX packages only.
        // p-xlsx: a declared legacyDrawing (the first note on a sheet with no r: namespace, POI 49609) brings the
        // relationships namespace into an XLSX sheet; L11 still holds the change to that one element.
        const xlsxNs = main.ext !== ".docx" && main.ext !== ".pptx" && (ed.changed ?? []).includes("legacyDrawing") ? new Set([REL_NS]) : new Set<string>();
        const moved = unknownNames(oIdx, si, main.ext === ".docx" ? keyedNamespaces(ed.changed ?? []) : xlsxNs);
        if (now.length) {
          ok5 = false;
          r5.push(`${ed.part}: undeclared namespace prefix ${now.slice(0, 3).join(", ")}`);
        } else if (moved.length) {
          ok5 = false;
          r5.push(`${ed.part}: names the original does not have there and the editors do not write: ${moved.slice(0, 3).join(", ")}`);
        } else r5.push(`${ed.part} ok`);
      } catch (e) {
        ok5 = ok6 = ok7 = false;
        r5.push(`${ed.part}: ${(e as Error).message.slice(0, 80)}`);
        continue;
      }
      // Review 8, finding 15: the DOCX rules read WordprocessingML as w:, whatever prefix
      // the part binds it to (pandoc's ns0:); both sides are read the same way.
      if (main.ext === ".docx") {
        const n = asWPrefix(ot, st);
        if (n) [ot, st, si] = [n[0], n[1], indexXml(n[1])];
      }
      const oi = indexXml(ot);
      let p = 0;
      while (p < ot.length && p < st.length && ot[p] === st[p]) p++;
      let sfx = 0;
      while (sfx < ot.length - p && sfx < st.length - p && ot[ot.length - 1 - sfx] === st[st.length - 1 - sfx]) sfx++;
      if (p === ot.length && p === st.length) {
        ok6 = false;
        r6.push(`${ed.part} unchanged`);
        continue;
      }
      const inner = innermost(oi, p, ot.length - sfx);
      let target: XmlElementSpan | undefined;
      for (let el = inner; el; el = el.parent >= 0 ? oi.elements[el.parent] : undefined) if (el.name === ed.element) { target = el; break; }
      if (!target) {
        ok6 = ok7 = false;
        r6.push(`${ed.part}: change [${p}, ${ot.length - sfx}) ${inner ? `is inside <${inner.name}>` : "starts before the root element"}, not inside a <${ed.element}>`);
        const whole = countDelta(countTags(oi), countTags(si));
        r7.push(`${ed.part}: no edited element; whole-part delta ${whole.length ? fmtDelta(whole) : "none"}`);
        continue;
      }
      r6.push(`${ed.part}: inside <${ed.element}> #${target.index}`);
      const sTarget = si.elements.find((e) => e.start === target.start && e.name === target.name);
      if (!sTarget) {
        ok7 = false;
        r7.push(`${ed.part}: edited element not found at the same offset`);
        continue;
      }
      const d = countDelta(countTags(oi, target), countTags(si, sTarget));
      if (d.length) ok7 = false;
      r7.push(d.length ? `${ed.part}: ${fmtDelta(d)}` : `${ed.part}: counts equal outside <${ed.element}>`);
      {
        // What L10 may mask: the shapes/cells named by the keys; "xfrm" (or no keys)
        // means the shape around the declared element; any other key: cannot tell.
        const around = (): string | null => {
          for (let el: XmlElementSpan | undefined = target; el; el = el.parent >= 0 ? oi.elements[el.parent] : undefined) {
            if (/^p:(sp|cxnSp|pic|graphicFrame|grpSp)$/.test(el.name)) {
              const nv = oi.children(el)[0];
              const c = nv ? oi.children(nv).find((k) => k.name === "p:cNvPr") : undefined;
              return c?.attributes.id ?? null;
            }
          }
          return null;
        };
        let ids: string[] | null = [];
        for (const k of ed.changed ?? [""]) {
          if (k.startsWith("shape:")) ids?.push(k.slice(6).split("/")[0]!);
          else if (k.startsWith("cell:")) ids?.push(k.slice(5));
          // A paragraph key (p:<n>, p:+<k>) belongs to the shape around the declared text body.
          // ... and so does a table cell key (tc:<r>:<c>, tc:<r>:<c>/txBody, tc:<r>:<c>/p:<n>): the table around it.
          // f1: a format key (fmt) too: it changes that body's text properties.
          else if (k === "xfrm" || k === "txBody" || k === "fmt" || k.startsWith("fmt@") || k === "" || /^p:\+?\d+$/.test(k) || k.startsWith("tc:")) {
            const a = around();
            if (a && ids) ids.push(a);
            else ids = null;
          } else if (k !== "dimension" && !k.startsWith("rowTag:")) ids = null; // a row's start tag: its cells carry their own keys
        }
        const prev = touched.get(ed.part);
        touched.set(ed.part, prev === null || ids === null ? null : [...(prev ?? []), ...ids]);
      }
      {
        const probs = checkInside(oi, target, si, sTarget, ed);
        if (!spaceChecked.has(ed.part)) {
          spaceChecked.add(ed.part);
          const was = unpreservedSpace(oi), now = unpreservedSpace(si);
          const left = [...was], extra = now.filter((x) => (left.includes(x) ? (left.splice(left.indexOf(x), 1), false) : true));
          if (now.length > was.length) probs.push(`${now.length - was.length} text elements with leading or trailing spaces and no xml:space="preserve" (Word and Excel drop the spaces), e.g. ${extra[0] ?? now[now.length - 1]}`);
        }
        if (probs.length) ok11 = false;
        r11.push(`${ed.part}#${ed.element}${ed.changed ? `{${ed.changed.length} keys}` : ed.append ? "+" : ""}: ${probs.length ? probs.join("; ") : "only declared children changed"}`);
      }
    }
    l11 = { id: "L11 inside-declared", status: ok11 && ok6 ? "PASS" : "FAIL", detail: r11.length ? r11.join("; ") : "not checked: the declared element was not found (L6)" };
    for (const n of addedXml) {
      const p = await addedProblem(n);
      if (p) ok5 = false;
      r5.push(`${n} (added) ${p ?? "ok"}`);
    }
    add("L5 well-formed", ok5, r5.join("; "));
    add("L6 one-element", ok6, r6.join("; "));
    add("L7 counts-outside", ok7, r7.join("; "));
  }

  // L8-L10
  if (!opt.reopen) {
    for (const id of ["L8 libreoffice-opens", "L9 viewer-opens", "L10 pixels-unedited"]) add(id, null, "reopen checks skipped");
    return finish();
  }
  const ext = main.ext;
  const pages = (b: Uint8Array, sheets = false) => libreofficePages(b, ext, opt.soffice ?? process.env.OOXML_SOFFICE ?? "/usr/local/bin/soffice", opt.scratch ?? os.tmpdir(), sheets);
  let po = pages(original), ps = pages(saved);
  let via = "";
  if (ext === ".xlsx" && (po.timedOut || ps.timedOut)) {
    po = pages(original, true);
    ps = pages(saved, true);
    via = " (sheets of a flat ODS export: the PDF export timed out)";
  }
  // XLSX exports one page per sheet (SinglePageSheets), so the count is the
  // sheet count, whatever the content size; declared sheet parts move it.
  // A sheet part is what the workbook lists, wherever it is (calamine: /sheet1.xml).
  const listed = ext === ".xlsx" ? new Set([...(await xlsxSheetParts(original).catch(() => [])), ...(await xlsxSheetParts(saved).catch(() => []))]) : new Set<string>();
  const isSheet = (n: string) => listed.has(n) || /^xl\/(worksheets|chartsheets)\/[^/]+\.xml$/.test(n);
  const sheetDelta = ext === ".xlsx" ? [...declAdded].filter(isSheet).length - [...declRemoved].filter(isSheet).length : 0;
  // f1: declared added / removed slide parts move the PPTX page and slide counts (pptx-slides.ts).
  const plan = ext === ".pptx" ? await slidePlan(original, saved, declAdded, declRemoved) : null;
  const slideDelta = plan?.delta ?? 0;
  const expected = po.pages === null ? null : po.pages + sheetDelta + (plan?.pageDelta ?? 0);
  // DOCX repaginates: a declared edit to the text flow may move the page count, within a budget (docx-rules.ts).
  let budget: DocxBudget | null = null;
  if (ext === ".docx") {
    const ofs = files(oe), sfs = files(se);
    const raw: Record<string, { o: Uint8Array | null; s: Uint8Array | null }> = {};
    for (const p of declared) {
      const o = ofs.get(p), s2 = sfs.get(p);
      raw[p] = { o: o ? await inflate(o) : null, s: s2 ? await inflate(s2) : null };
    }
    // p-docx: a layout-wide part the save adds (a list's new word/numbering.xml) counts as one it edits.
    budget = docxBudget(new Set([...declared, ...[...declAdded].filter((p) => /^word\/(styles|numbering|settings|fontTable)\.xml$/.test(p))]), (p) => raw[p] ?? { o: null, s: null });
  }
  if (po.pages === null) {
    // Review 7, findings 6 and 13: LibreOffice cannot open the original, so there is nothing to compare with (as L9).
    add("L8 libreoffice-opens", null, `N/A: LibreOffice does not convert the original (${po.error ?? "no reason given"}); the save ${ps.pages === null ? "does not either" : `prints ${ps.pages} pages`}`);
  } else if (budget) {
    const ok = ps.pages !== null && po.pages !== null && pagesFit(budget, po.pages, ps.pages);
    add("L8 libreoffice-opens", ok, ps.pages === null ? `saved failed: ${ps.error}` : `pages ${po.pages ?? "orig failed"} -> ${ps.pages}; ${budget.kind === "none" ? "must be equal (no flow part edited)" : budget.kind === "global" ? `any count accepted: ${budget.why}` : budget.why}`);
  } else if (ext === ".xlsx" && po.pages !== null && (await xlsxSheetCount(oe, main.part)) !== po.pages) {
    // Review 5, finding 12: LibreOffice already misreads the original (its page count is not
    // its sheet count), so only a new failure counts: the saved file must open.
    add("L8 libreoffice-opens", ps.pages !== null, ps.pages === null ? `saved failed: ${ps.error}` : `pages ${po.pages} -> ${ps.pages}; the original prints ${po.pages} pages for ${await xlsxSheetCount(oe, main.part)} sheets, so only opening is checked`);
  } else
  add("L8 libreoffice-opens", ps.pages !== null && ps.pages === expected, ps.pages === null ? `saved failed: ${ps.error}` : `pages ${po.pages} -> ${ps.pages}${sheetDelta ? ` (expected ${expected}: ${sheetDelta > 0 ? "+" : ""}${sheetDelta} declared sheets)` : ""}${slideDelta ? ` (expected ${expected}: ${slideDelta > 0 ? "+" : ""}${slideDelta} declared slides)` : ""}${ext === ".xlsx" ? (via || ", one page per sheet") : ""}`);
  if (budget && opt.viewer) {
    await checkDocxViewer(original, saved, opt.viewer, budget, add, viewerPagesFree(opt.edits ?? [], po.pages, ps.pages));
    return finish();
  }
  if (ext === ".xlsx" && opt.viewer) {
    await checkXlsxViewer(original, saved, opt, declared, sheetDelta, add, touched);
    return finish();
  }
  if (ext !== ".pptx" || !opt.viewer) {
    add("L9 viewer-opens", null, "no viewer");
    add("L10 pixels-unedited", null, "no viewer");
    return finish();
  }
  let cmp;
  try {
    const order0 = await slideOrder(original);
    const masks: Record<number, string[]> = {};
    const pads: Record<number, number> = {};
    for (const [i, part] of order0.entries()) {
      const ids = touched.get(part);
      // f1: touched pictures are masked by their frames (pptx-slides.ts pictureBoxes).
      if (ids) (masks[i] = [...ids, ...(await pictureBoxes(original, saved, part, ids))]), (pads[i] = await effectReach(original, part));
    }
    // f1: a slide that moved shows another number: its slide-number boxes are masked (pptx-slides.ts).
    for (const [ia, ib] of plan?.pairs ?? []) if (ia !== ib && order0[ia]) masks[ia] = [...(masks[ia] ?? []), ...(await slideNumberBoxes(original, order0[ia]!)), ...(await slideNumberBoxes(saved, order0[ia]!))];
    cmp = await compareRenders(opt.viewer, original, saved, masks, pads, plan?.pairs ?? undefined);
    // f1: a slide lost or gained without a declared part is missing (L9 and L10 FAIL).
    for (const j of plan?.missing.b ?? []) cmp.slides.push({ i: j, missing: true });
    for (const k of plan?.missing.a ?? []) cmp.slides.push({ i: -1 - k, missing: true });
  } catch (e) {
    await loadFailed(add, e, () => compareRenders(opt.viewer!, original, original, {}));
    return finish();
  }
  const newFailures = cmp.b.partFailures.filter((f) => !cmp.a.partFailures.includes(f));
  const errs = cmp.slides.filter((s) => s.errorB || s.missing);
  add("L9 viewer-opens", cmp.a.slideCount + slideDelta === cmp.b.slideCount && errs.length === 0 && newFailures.length === 0, `slides ${cmp.a.slideCount} -> ${cmp.b.slideCount}${slideDelta ? ` (${slideDelta > 0 ? "+" : ""}${slideDelta} declared)` : ""}, render errors ${errs.length}, new part failures ${newFailures.length}${newFailures.length ? ` [${String(newFailures[0]).slice(0, 120)}]` : ""}`);
  const sl = await slideOrder(saved);
  const editedSlides = new Set<number>();
  for (const ed of opt.edits) {
    const i = sl.indexOf(ed.part);
    // A new slide (an added part, typed into after it was added) has no original to compare: it is listed as new.
    if (i >= 0 && !(plan?.added ?? []).includes(i)) editedSlides.add(i);
  }
  // Edited slides are compared outside the touched shapes (frames and text); without shape keys, not at all.
  const maskedSlides = new Set(cmp.slides.filter((s) => s.masked !== undefined).map((s) => s.i));
  const skipped = [...editedSlides].filter((i) => !maskedSlides.has(i));
  const bad = cmp.slides.filter((s) => !skipped.includes(s.i) && s.diffPixels !== 0);
  const compared = cmp.slides.length - skipped.length;
  const editedInfo = [...[...editedSlides].map((i) => (maskedSlides.has(i) ? `slide ${i + 1} edited: compared outside ${cmp.slides.find((s) => s.i === i)?.masked} masked areas` : `slide ${i + 1} edited: not compared (no shape keys)`)), ...(plan?.added ?? []).map((j) => `slide ${j + 1} is new (a declared added part): no original slide`)].join("; ");
  add("L10 pixels-unedited", bad.length === 0, `${compared - bad.length}/${compared} slides pixel-equal${bad.length ? `; differ: ${bad.slice(0, 5).map((s) => `slide ${s.i + 1} (${s.diffPixels ?? s.errorA ?? s.errorB} px)`).join(" ")}` : ""}${editedInfo ? `; ${editedInfo}` : ""}`);
  return finish();
}

/**
 * DOCX L9/L10. L9: the save loads in OOXML Viewer, every page renders, no new
 * part failure, and its page count fits the same budget as L8 (against the
 * viewer's own count of the original). L10: no flow edit -> every page must be
 * pixel-equal; a body edit -> the pages before the page where the first edited
 * paragraph starts (found by its text in the original); a layout-wide edit ->
 * nothing is compared, and the detail says so.
 */
async function checkDocxViewer(original: Uint8Array, saved: Uint8Array, viewer: Viewer, budget: DocxBudget, add: (id: string, ok: boolean | null, detail: string) => void, pagesFree = false): Promise<void> {
  // Review 6 sweep (docx-051): the first CJK text in a document makes the viewer load a CJK
  // font, which changes how other pages draw their East Asian marks; then nothing is compared.
  const { openPackage } = await import("@ooxml-editor/opc-patch");
  const cjk = async (b: Uint8Array) => /[\u3040-\u30ff\u3400-\u9fff\uac00-\ud7af\uff00-\uffef]/.test((await (await openPackage(b)).readText("word/document.xml").catch(() => "")).replace(/<[^>]*>/g, ""));
  const fontChange = budget.kind !== "none" && !(await cjk(original)) && (await cjk(saved));
  const mode = budget.kind === "none" ? "all" : budget.kind === "global" || fontChange ? "none" : "before-needle";
  let r;
  try {
    r = await compareDocx(viewer, original, saved, budget.needle, mode);
  } catch (e) {
    await loadFailed(add, e, () => compareDocx(viewer, original, original, null, "none"));
    return;
  }
  const newFailures = r.b.partFailures.filter((f) => !r.a.partFailures.includes(f));
  // p-docx: a page error the original has too (same message, counted once each) is the renderer's, not the save's.
  const oldErrs = r.rendersA.map((x) => x.error);
  const newRenders = r.renders.filter((x) => {
    const k = oldErrs.indexOf(x.error);
    if (k < 0) return true;
    oldErrs.splice(k, 1);
    return false;
  });
  const oldNote = r.renders.length > newRenders.length ? ` (${r.renders.length - newRenders.length} the original has too)` : "";
  const pagesOk = pagesFit(budget, r.a.pageCount, r.b.pageCount) || pagesFree;
  const freeNote = pagesFree && !pagesFit(budget, r.a.pageCount, r.b.pageCount) ? " (properties only, LibreOffice's count unchanged: the viewer's count is not held to the budget)" : "";
  add("L9 viewer-opens", pagesOk && newRenders.length === 0 && newFailures.length === 0, `pages ${r.a.pageCount} -> ${r.b.pageCount}${freeNote}, render errors ${r.renders.length}${oldNote}${r.renders.length ? ` [${r.renders[0]!.error.slice(0, 60)}]` : ""}, new part failures ${newFailures.length}${newFailures.length ? ` [${String(newFailures[0]).slice(0, 120)}]` : ""}`);
  const bad = r.pages.filter((p) => p.diffPixels !== 0);
  const scope = mode === "all" ? "all pages" : mode === "none" ? `none compared: ${fontChange ? "the edit adds the document's first CJK text, which changes the viewer's fonts" : budget.why}` : r.needlePage < 0 ? "none compared: first edited paragraph not found on a page" : `pages before page ${Math.max(1, r.needlePage)} (the first edited paragraph is on page ${r.needlePage + 1}; text it pulls back changes the page before)`;
  const same = r.pages.filter((p) => p.sameError).length;
  add("L10 pixels-unedited", bad.length === 0, `${r.pages.length - bad.length - same}/${r.pages.length} pages pixel-equal (${scope})${same ? `; ${same} pages neither side draws (same error), not compared` : ""}${bad.length ? `; differ: ${bad.slice(0, 4).map((p) => `page ${p.i + 1} (${p.diffPixels ?? p.errorB ?? p.errorA})`).join(" ")}` : ""}`);
}

/**
 * Review 8, finding 17: a sparkline (x14:sparkline) redraws when a cell it reads changes;
 * the cells it is drawn in (xm:sqref) are masked as changed cells. shortcut: a sparkline
 * on another sheet that reads this one is not followed (it is compared and FAILs safe).
 */
function sparklineCells(idx: XmlIndex, cells: string[]): string[] {
  const at = cells.map((c) => A1.exec(c)).filter((m): m is RegExpExecArray => !!m).map((m) => [colNum(m[1]!), Number(m[2])] as const);
  const out: string[] = [];
  const text = (e: XmlElementSpan | undefined) => (e && !e.selfClosing ? idx.text.slice(e.contentStart, e.contentEnd) : "");
  for (const sp of idx.elements.filter((e) => e.name.replace(/^[\w.-]+:/, "") === "sparkline")) {
    const kids = idx.children(sp);
    const f = text(kids.find((k) => k.name.replace(/^[\w.-]+:/, "") === "f")).replace(/^.*!/, "").replace(/\$/g, "");
    const r = parseRange(f);
    if (r && at.some(([c, n]) => c >= r[0] && c <= r[2] && n >= r[1] && n <= r[3])) out.push(...text(kids.find((k) => k.name.replace(/^[\w.-]+:/, "") === "sqref")).split(/\s+/).filter((x) => A1.test(x)));
  }
  return out;
}

// cellIs and expression rules may compare with other cells (review 6 sweep): their range is masked too.
const VALUE_CF = new Set(["dataBar", "colorScale", "iconSet", "top10", "aboveAverage", "cellIs", "expression", "duplicateValues", "uniqueValues"]);
const A1 = /^([A-Z]+)(\d+)$/;
const colNum = (s: string) => [...s].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
function parseRange(r: string): [number, number, number, number] | null {
  const [p, q = p] = r.split(":");
  const a = A1.exec(p ?? ""), b = A1.exec(q ?? "");
  if (!a || !b) return null;
  return [colNum(a[1]!), Number(a[2]), colNum(b[1]!), Number(b[2])];
}

/** Row bands [r1, r2] of value-dependent conditional formats that contain a changed cell. */
function valueCfRows(idx: XmlIndex, cells: string[]): [number, number][] {
  const out: [number, number][] = [];
  const at = cells.map((c) => A1.exec(c)).filter((m): m is RegExpExecArray => !!m).map((m) => [colNum(m[1]!), Number(m[2])] as const);
  for (const cf of idx.elements.filter((e) => e.name === "conditionalFormatting" || e.name === "x14:conditionalFormatting")) {
    const rules = idx.elements.filter((e) => (e.name === "cfRule" || e.name === "x14:cfRule") && e.start > cf.start && e.end < cf.end);
    if (!rules.some((e) => VALUE_CF.has(e.attributes.type ?? ""))) continue;
    // A rule whose formula names a cell (=$B$2>5) repaints its range when any cell changes.
    const anyCell = rules.some((e) => /^(cellIs|expression)$/.test(e.attributes.type ?? "") && /\$?[A-Z]{1,3}\$?\d+/.test(idx.text.slice(e.start, e.end).replace(/<[^>]*>/g, " ")));
    let sq = cf.attributes.sqref ?? "";
    if (!sq) {
      const ref = idx.elements.find((e) => e.name === "xm:sqref" && e.start > cf.start && e.end < cf.end);
      sq = ref ? idx.text.slice(ref.contentStart, ref.contentEnd) : "";
    }
    for (const r of sq.split(/\s+/).map(parseRange)) {
      if (r && (anyCell || at.some(([c, n]) => c >= r[0] && c <= r[2] && n >= r[1] && n <= r[3]))) out.push([r[1], r[3]]);
    }
  }
  return out;
}

/** Sheet names of the given sheet parts (original workbook). */
async function sheetNamesOf(pkg: Awaited<ReturnType<typeof import("@ooxml-editor/opc-patch").openPackage>>, parts: string[]): Promise<string[]> {
  if (!parts.length) return [];
  const { readRels } = await import("./pptx-parts.js");
  const wb = await workbookOf(pkg);
  const rels = await readRels(pkg, wb);
  const idx = await pkg.indexXml(wb);
  return idx.elements.filter((e) => e.name.replace(/^[\w.-]+:/, "") === "sheet" && parts.includes(rels.get(relId(e.attributes) ?? "")?.target ?? "")).map((e) => e.attributes.name ?? "");
}

/** The c:f / cx:f formulas of every chart a sheet's drawing shows. */
async function chartRefs(pkg: Awaited<ReturnType<typeof import("@ooxml-editor/opc-patch").openPackage>>, sheetPart: string): Promise<{ refs: string[]; rows: [number, number] }[]> {
  const { readRels } = await import("./pptx-parts.js");
  const out: { refs: string[]; rows: [number, number] }[] = [];
  try {
    for (const d of (await readRels(pkg, sheetPart)).values()) {
      if (!d.type.endsWith("/drawing") || !pkg.entries.some((e) => e.name === d.target)) continue;
      const rels = await readRels(pkg, d.target);
      const dr = await pkg.indexXml(d.target);
      const local = (n: string) => n.replace(/^[\w.-]+:/, "");
      for (const anchor of dr.elements.filter((e) => /Anchor$/.test(local(e.name)) && local(dr.elements[e.parent]?.name ?? "") === "wsDr")) {
        // The rows the anchor spans (1-based): from..to, or from and 30 rows for a one-cell anchor.
        const row = (n: string) => {
          const el = dr.children(anchor).find((k) => local(k.name) === n);
          const r = el ? dr.children(el).find((k) => local(k.name) === "row") : undefined;
          return r && !r.selfClosing ? Number(dr.text.slice(r.contentStart, r.contentEnd)) + 1 : NaN;
        };
        const from = row("from"), to = row("to");
        const ids = dr.elements.filter((e) => local(e.name) === "chart" && e.start > anchor.start && e.end < anchor.end).map((e) => Object.entries(e.attributes).find(([k]) => /:id$/.test(k))?.[1] ?? "");
        for (const id of ids) {
          const c = rels.get(id);
          if (!c || !pkg.entries.some((e) => e.name === c.target)) continue;
          const idx = await pkg.indexXml(c.target);
          const refs = idx.elements.filter((e) => /^(c|cx):f$/.test(e.name) && !e.selfClosing).map((e) => idx.text.slice(e.contentStart, e.contentEnd).replace(/&apos;/g, "'"));
          out.push({ refs, rows: [Number.isFinite(from) ? from : 1, Number.isFinite(to) ? to + 1 : Number.isFinite(from) ? from + 30 : 1048576] });
        }
      }
    }
  } catch {
    // unreadable: compared as usual
  }
  return out;
}

/**
 * p-xlsx (POI FormulaEvalTestData: a fill on B2, the anchor of merged B2:M4): a changed cell inside a merged
 * area repaints the whole area, so every cell of it is masked. Areas over 10 000 cells are left as they are.
 */
function mergedAround(idx: XmlIndex, cells: readonly string[]): string[] {
  const col = (s: string) => [...s].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
  const name = (n: number) => {
    let s = "";
    for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
    return s;
  };
  const at = cells.map((c) => /^([A-Z]+)(\d+)$/.exec(c)).filter((m): m is RegExpExecArray => !!m).map((m) => [col(m[1]!), Number(m[2])] as const);
  const out: string[] = [];
  for (const e of idx.elements) {
    if (e.name.replace(/^[\w.-]+:/, "") !== "mergeCell") continue;
    const m = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(e.attributes.ref ?? "");
    if (!m) continue;
    const [c1, r1, c2, r2] = [col(m[1]!), Number(m[2]), col(m[3]!), Number(m[4])];
    if ((c2 - c1 + 1) * (r2 - r1 + 1) > 10_000 || !at.some(([c, r]) => c >= c1 && c <= c2 && r >= r1 && r <= r2)) continue;
    for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) out.push(`${name(c)}${r}`);
  }
  return out;
}

/** The workbook part, by the package's officeDocument relationship. */
async function workbookOf(pkg: Awaited<ReturnType<typeof import("@ooxml-editor/opc-patch").openPackage>>): Promise<string> {
  // As OPC names parts (p-xlsx, POI 49609: "xl\\workbook.xml"), returned as the ZIP names it.
  const key = (n: string) => n.replace(/\\/g, "/").toLowerCase();
  const byKey = new Map(pkg.entries.map((e) => [key(e.name), e.name]));
  const part = (await mainPart(pkg.entries.map((e) => e.name.replace(/\\/g, "/")), async (n) => (byKey.has(key(n)) ? pkg.readText(byKey.get(key(n))!) : null))).part;
  return part ? (byKey.get(key(part)) ?? part) : "xl/workbook.xml";
}

/** Worksheet / chartsheet part of every sheet, in workbook order. */
async function xlsxSheetParts(bytes: Uint8Array): Promise<string[]> {
  const { openPackage } = await import("@ooxml-editor/opc-patch");
  const { readRels } = await import("./pptx-parts.js");
  const pkg = await openPackage(bytes);
  const wb = await workbookOf(pkg);
  const rels = await readRels(pkg, wb);
  const idx = await pkg.indexXml(wb);
  return idx.elements.filter((e) => e.name === "sheet" || e.name.endsWith(":sheet")).map((e) => rels.get(relId(e.attributes) ?? "")?.target ?? "");
}

/**
 * XLSX L9/L10. L9: the saved workbook loads, has the original sheet count plus
 * the declared sheet parts, every sheet renders, no new part failure. L10: a
 * sheet whose part is outside the edit set renders (top-left 40 x 15 cells)
 * pixel-equal to the same part in the original, matched by part, not index,
 * so added, deleted and moved sheets pair up correctly.
 */
async function checkXlsxViewer(original: Uint8Array, saved: Uint8Array, opt: CheckOptions, declared: Set<string>, sheetDelta: number, add: (id: string, ok: boolean | null, detail: string) => void, touched: Map<string, string[] | null>): Promise<void> {
  const pa = await xlsxSheetParts(original), pb = await xlsxSheetParts(saved);
  const pairs: ([number, number] | [number, number, string[]] | [number, number, string[], [number, number][]])[] = [];
  const { openPackage } = await import("@ooxml-editor/opc-patch");
  const pkgA = await openPackage(original);
  const edited: string[] = [];
  const shifted: string[] = [];
  let maskedSheets = 0;
  const pending: { ia: number; ib: number; part: string; cells: string[] }[] = [];
  // Review 6, finding 8: a chart that reads cells of an edited sheet redraws with them; on
  // the sheet that shows it, the rows the chart is anchored on are masked.
  const editedNames = await sheetNamesOf(pkgA, pa.filter((p) => declared.has(p)));
  const chartRows = new Map<string, [number, number][]>();
  if (editedNames.length) for (const part of pb) {
    const bands = (await chartRefs(pkgA, part)).filter((c) => c.refs.some((f) => editedNames.some((n) => f.includes(`${n}!`) || f.includes(`'${n.replace(/'/g, "''")}'!`)))).map((c) => c.rows);
    if (bands.length) chartRows.set(part, bands);
  }
  // p-xlsx: a row or column op moves a sheet's pictures, charts, notes and tables too (their parts declared with
  // shift-like keys: anchors:, chartrefs:, tables:, xmlcells:, or next to a shift: key). A sheet that reaches such a
  // declared part through its relationships cannot be pixel-equal either, even when its own part did not change
  // (POI 53568: a sheet holding only a picture); L11 checks those parts by replaying the op.
  const opKey = (k: string) => /^(shift|anchors|chartrefs|tables|xmlcells):/.test(k);
  const moving = opt.edits.some((e) => e.changed?.some(opKey));
  const reachesMoved = new Set<string>();
  if (moving) {
    const { readRels } = await import("./pptx-parts.js");
    const pkgB = await openPackage(saved);
    for (const part of pb) {
      const seen = new Set([part]);
      let front = [part];
      for (let depth = 0; depth < 3 && front.length; depth++) {
        const next: string[] = [];
        for (const p of front) for (const r of (await readRels(pkgB, p)).values()) if (!seen.has(r.target)) (seen.add(r.target), next.push(r.target));
        front = next;
      }
      if ([...seen].some((p) => p !== part && declared.has(p))) reachesMoved.add(part);
    }
  }
  // f2 allowance N5 (xlsx-notes.ts): cells whose note the save declares are masked on their sheet.
  const notes = await declaredNoteCells(await openPackage(saved), pb, opt.edits, opt.added ?? []);
  pb.forEach((part, ib) => {
    const ia = pa.indexOf(part);
    if (ia < 0) return; // an added sheet: nothing to compare with
    const noteCells = notes.get(part) ?? [];
    if (reachesMoved.has(part)) return void shifted.push(part);
    if (!declared.has(part) && noteCells.length && !chartRows.has(part)) {
      pending.push({ ia, ib, part, cells: noteCells });
      maskedSheets++;
      return;
    }
    if (!declared.has(part) && chartRows.has(part)) {
      maskedSheets++;
      return void pairs.push([ia, ib, [], chartRows.get(part)!]);
    }
    if (!declared.has(part)) return void pairs.push([ia, ib]);
    // Review 4, finding 2: a row or column insert or delete moves everything after it
    // (heights, borders, fills), so the sheet cannot be pixel-equal anywhere; L11's
    // shift rule checks every moved cell instead.
    if (opt.edits.some((e) => e.part === part && e.changed?.some((k) => k.startsWith("shift:")))) return void shifted.push(part);
    // An edited sheet with cell keys only: compare outside those cells' text.
    const cells = noteCells.length ? [...(touched.get(part) ?? []), ...noteCells] : touched.get(part);
    if (cells && cells.length && opt.edits.filter((e) => e.part === part).every((e) => e.changed?.every((k) => k.startsWith("cell:") || k.startsWith("rowTag:") || k === "dimension" || ((k === "legacyDrawing" || k.startsWith("note:")) && noteCells.length > 0)))) {
      pending.push({ ia, ib, part, cells });
      maskedSheets++;
    } else edited.push(part);
  });
  // H4: a changed cell inside a value-dependent conditional format (data bar, colour
  // scale, icon set, top/bottom, above average) repaints the whole range: mask its rows.
  for (const q of pending) {
    let rows: [number, number][] = [];
    try {
      const oi = indexXml(decodeXmlText(await pkgA.readPart(q.part)));
      rows = [...valueCfRows(oi, q.cells), ...(chartRows.get(q.part) ?? [])];
      q.cells = [...q.cells, ...sparklineCells(oi, q.cells), ...mergedAround(oi, q.cells)];
      // Review 6 sweep (POI xssf-enum): a changed cell's style may change its row's height
      // when the row has no custom height (Excel fits it to the fonts), moving every row
      // below; then the sheet is compared above that row only.
      const si = indexXml(decodeXmlText(await (await openPackage(saved)).readPart(q.part)));
      // Rows and cells with no r (POI 59746_NoRowNums) at the address they imply (p-xlsx).
      const lname = (e: XmlElementSpan) => e.name.replace(/^[\w.-]+:/, "");
      const walk = (idx: XmlIndex, row: (r: number, e: XmlElementSpan) => void, cell: (ref: string, e: XmlElementSpan) => void) => {
        let rn = 0;
        for (const e of idx.elements) {
          if (lname(e) !== "row") continue;
          rn = e.attributes.r ? Number(e.attributes.r) : rn + 1;
          row(rn, e);
          let cn = 0;
          for (const c of idx.children(e)) {
            if (lname(c) !== "c") continue;
            const m = /^([A-Z]+)(\d+)$/.exec(c.attributes.r ?? "");
            cn = m ? [...m[1]!].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) : cn + 1;
            let col = "";
            for (let k = cn; k > 0; k = Math.floor((k - 1) / 26)) col = String.fromCharCode(65 + ((k - 1) % 26)) + col;
            cell(m ? c.attributes.r! : `${col}${rn}`, c);
          }
        }
      };
      const styleOf = (idx: XmlIndex) => {
        const m = new Map<string, string>();
        walk(idx, () => {}, (ref, e) => m.set(ref, e.attributes.s ?? "0"));
        return m;
      };
      const so = styleOf(oi), ss = styleOf(si);
      const fitted = new Set<number>();
      walk(oi, (r, e) => e.attributes.customHeight !== "1" && e.attributes.customHeight !== "true" && fitted.add(r), () => {});
      const moved = q.cells.filter((c) => (so.get(c) ?? "0") !== (ss.get(c) ?? "0") && fitted.has(Number(/\d+$/.exec(c)?.[0])));
      if (moved.length) rows.push([moved.map((c) => Number(/\d+$/.exec(c)![0])).reduce((x, y) => (y < x ? y : x)), 1048576]);
      // p-xlsx (POI no_drawing_patriarch): a changed cell in a row the original does not have makes a new row, which
      // Excel and the viewer fit to the cell's font, so the rows below may move: the sheet is compared above it.
      const hadRows = new Set<number>();
      walk(oi, (r) => hadRows.add(r), () => {});
      const newRows = q.cells.map((c) => Number(/\d+$/.exec(c)?.[0])).filter((r) => Number.isInteger(r) && !hadRows.has(r));
      if (newRows.length) rows.push([newRows.reduce((x, y) => (y < x ? y : x)), 1048576]);
      // Review 11, finding 9: a cell in a centerContinuous run (centred across the empty cells
      // beside it) moves the run's text when a cell of it gets a value: mask such rows.
      const stylesName = pkgA.entries.map((e) => e.name).find((n) => /(^|\/)styles\.xml$/.test(n));
      if (stylesName) {
        const st = decodeXmlText(await pkgA.readPart(stylesName));
        const xfs = /<(?:\w+:)?cellXfs\b[^>]*>([\s\S]*?)<\/(?:\w+:)?cellXfs>/.exec(st)?.[1] ?? "";
        const centred = new Set<string>();
        [...xfs.matchAll(/<(?:\w+:)?xf\b[^>]*?(\/>|>[\s\S]*?<\/(?:\w+:)?xf>)/g)].forEach((m, i) => /horizontal="centerContinuous"/.test(m[0]) && centred.add(String(i)));
        if (centred.size) {
          const rowsOf = (m: Map<string, string>) => new Set([...m].filter(([, x]) => centred.has(x)).map(([c]) => Number(/\d+$/.exec(c)?.[0])));
          const cc = new Set([...rowsOf(so), ...rowsOf(ss)]);
          for (const c of q.cells) {
            const r = Number(/\d+$/.exec(c)?.[0]);
            if (cc.has(r)) rows.push([r, r]);
          }
        }
      }
    } catch {
      /* unreadable sheet: no extra mask */
    }
    pairs.push(rows.length ? [q.ia, q.ib, q.cells, rows] : [q.ia, q.ib, q.cells]);
  }
  let r;
  try {
    r = await compareXlsx(opt.viewer!, original, saved, pairs);
  } catch (e) {
    await loadFailed(add, e, () => compareXlsx(opt.viewer!, original, original, []));
    return;
  }
  const errs = r.renders.filter((x) => x.error);
  // Review 8, finding 10: a part failure the original has is the same one with the sheet
  // renamed or its row numbers moved: compared by kind (no sheet names, no numbers).
  const names = [...r.a.names, ...r.b.names].filter(Boolean).sort((x, y) => y.length - x.length);
  const kind = (f: string) => {
    let m = f;
    for (const n of names) m = m.split(n).join("");
    return m.replace(/\d+/g, "#");
  };
  const was = r.a.partFailures.map(kind);
  const newFailures = r.b.partFailures.filter((f) => {
    const i = was.indexOf(kind(f));
    return i < 0 || (was.splice(i, 1), false);
  });
  // ... and a sheet the viewer already reports a failure on in the original is not compared in pixels.
  const failedA = new Set(r.pairs.filter((x) => r.a.partFailures.some((f) => f.startsWith(`${r.a.names[x.ia]}:`))).map((x) => x.ia));
  const expected = r.a.sheetCount + sheetDelta;
  // Review 5, finding 12: sheets the viewer cannot render in the original either are not this save's failure.
  const origBroken = r.a.sheetCount === 0 || r.pairs.some((x) => x.errorA);
  if (origBroken) {
    const badB = r.pairs.filter((x) => !x.errorA && !failedA.has(x.ia) && (x.errorB || x.diffPixels !== 0));
    add("L9 viewer-opens", newFailures.length === 0 && (r.a.sheetCount === 0 || r.b.sheetCount === expected), `sheets ${r.a.sheetCount} -> ${r.b.sheetCount}; the viewer already fails on the original, so only new failures count: new part failures ${newFailures.length}${newFailures.length ? ` [${String(newFailures[0]).slice(0, 120)}]` : ""}`);
    add("L10 pixels-unedited", badB.length === 0, `${r.pairs.length - badB.length}/${r.pairs.length} sheets equal or not rendered in the original either${badB.length ? `; differ: ${badB.slice(0, 4).map((x) => `${r.b.names[x.ib]} (${x.diffPixels ?? x.errorB})`).join(" ")}` : ""}`);
    return;
  }
  add("L9 viewer-opens", r.b.sheetCount === expected && errs.length === 0 && newFailures.length === 0, `sheets ${r.a.sheetCount} -> ${r.b.sheetCount}${sheetDelta ? ` (expected ${expected})` : ""}, render errors ${errs.length}${errs.length ? ` [${errs[0]!.error!.slice(0, 60)}]` : ""}, new part failures ${newFailures.length}${newFailures.length ? ` [${String(newFailures[0]).slice(0, 120)}]` : ""}`);
  const bad = r.pairs.filter((x) => x.diffPixels !== 0 && !failedA.has(x.ia));
  // Review 6, finding 8: say which differing sheet was edited (compared outside its changed cells).
  const tag = (x: (typeof r.pairs)[number]) => (x.masked !== undefined ? ", edited" : "");
  add("L10 pixels-unedited", bad.length === 0, `${r.pairs.length - failedA.size - bad.length}/${r.pairs.length - failedA.size} sheets pixel-equal (${r.pairs.length - maskedSheets} unedited, ${maskedSheets} edited compared outside their changed cells)${bad.length ? `; differ: ${bad.slice(0, 4).map((x) => `${r.b.names[x.ib]} (${x.diffPixels ?? x.errorB ?? x.errorA}${tag(x)})`).join(" ")}` : ""}${edited.length ? `; edited or showing a chart of edited cells, not compared (no cell keys): ${edited.length}` : ""}${shifted.length ? `; edited, not compared (a row/column insert or delete moves the sheet; L11 checks the moved cells): ${shifted.length}` : ""}${failedA.size ? `; not compared, the viewer already reports a failure on them in the original: ${failedA.size}` : ""}`);
}

/**
 * L9/L10 when the viewer threw on the pair. Review 6, finding 6: when it cannot open the
 * original either (an XLSX with no styles part, say), the failure is not this save's: N/A.
 */
async function loadFailed(add: (id: string, ok: boolean | null, detail: string) => void, e: unknown, original: () => Promise<unknown>): Promise<void> {
  let orig: string | null = null;
  try {
    await original();
  } catch (e2) {
    orig = (e2 as Error).message;
  }
  if (orig !== null) {
    add("L9 viewer-opens", null, `the viewer cannot open the original either: ${orig.slice(0, 120)}`);
    add("L10 pixels-unedited", null, "not rendered: the viewer cannot open the original");
    return;
  }
  add("L9 viewer-opens", false, `load failed: ${(e as Error).message.slice(0, 120)}`);
  add("L10 pixels-unedited", false, "not rendered");
}

/**
 * Review 8, finding 8: how far (EMU) a shadow or glow can draw past the text and frame
 * of a shape on this slide: the largest dist + blurRad of an outer or preset shadow, or
 * glow / soft-edge radius, in the slide, its layout, its master and their themes.
 * shortcut: the largest over those parts, not the effect that applies to the touched shape;
 * reflections are not counted.
 */
async function effectReach(bytes: Uint8Array, slidePart: string): Promise<number> {
  const { openPackage } = await import("@ooxml-editor/opc-patch");
  const { readRels, relOfType } = await import("./pptx-parts.js");
  const pkg = await openPackage(bytes);
  const has = (n: string) => pkg.entries.some((e) => e.name === n);
  const parts = [slidePart];
  try {
    const layout = relOfType(await readRels(pkg, slidePart), "slideLayout");
    if (layout && has(layout)) {
      parts.push(layout);
      const master = relOfType(await readRels(pkg, layout), "slideMaster");
      if (master && has(master)) {
        parts.push(master);
        const theme = relOfType(await readRels(pkg, master), "theme");
        if (theme && has(theme)) parts.push(theme);
      }
    }
  } catch {
    /* unreadable: the parts found so far */
  }
  let reach = 0;
  for (const n of parts) {
    if (!has(n)) continue;
    const t = await pkg.readText(n);
    for (const m of t.matchAll(/<(?:[\w.-]+:)?(outerShdw|prstShdw|glow|softEdge)\b([^>]*)>/g)) {
      const num = (a: string) => Number(new RegExp(`\\s${a}="(\\d+)"`).exec(m[2]!)?.[1] ?? 0);
      reach = Math.max(reach, m[1] === "glow" || m[1] === "softEdge" ? num("rad") : num("dist") + num("blurRad"));
    }
  }
  return reach;
}

/** Slide part names in presentation order (used to tie an edited part to a slide index). */
async function slideOrder(bytes: Uint8Array): Promise<string[]> {
  const { openPackage } = await import("@ooxml-editor/opc-patch");
  const { slideParts } = await import("./pptx-parts.js");
  return slideParts(await openPackage(bytes));
}

const pageCache = new Map<string, LoPages>();
type LoPages = { pages: number | null; error?: string; timedOut?: boolean };

/**
 * Pages LibreOffice prints for the file: PDF pages (one per sheet for XLSX), or
 * with `sheets`, the tables of a flat ODS export (review 7, finding 7: a used
 * range out to FOO100009 makes the one-page-per-sheet PDF take minutes; the
 * sheet count does not need the PDF). XLSX's PDF export stops after 60 s.
 */
export function libreofficePages(bytes: Uint8Array, ext: string, soffice: string, scratch: string, sheets = false): LoPages {
  const key = crypto.createHash("sha256").update(bytes).digest("hex") + (sheets ? ":fods" : "");
  const hit = pageCache.get(key);
  if (hit) return hit;
  const dir = fs.mkdtempSync(path.join(scratch, "lo-"));
  const input = path.join(dir, "in" + ext);
  fs.writeFileSync(input, bytes);
  const profile = path.join(scratch, `lo-profile-${process.pid}`);
  let res: LoPages;
  try {
    // Spreadsheets: one PDF page per sheet, so content width or row count cannot change the count.
    const target = sheets ? "fods" : ext === ".xlsx" ? 'pdf:calc_pdf_Export:{"SinglePageSheets":{"type":"boolean","value":"true"}}' : "pdf";
    const run = () => execFileSync(soffice, [`-env:UserInstallation=file://${profile}`, "--headless", "--convert-to", target, "--outdir", dir, input], { stdio: "pipe", timeout: ext === ".xlsx" && !sheets ? 60_000 : 180_000, encoding: "utf-8" });
    // A conversion that fails (not one that times out) is tried once more: on a loaded machine
    // soffice now and then exits with an error on a file it converts on the next try (a17 sweep, POI 45544).
    try {
      run();
    } catch (e) {
      if ((e as NodeJS.ErrnoException).code === "ETIMEDOUT") throw e;
      run();
    }
    const out = path.join(dir, sheets ? "in.fods" : "in.pdf");
    if (!fs.existsSync(out)) res = { pages: null, error: `no ${sheets ? "ODS" : "PDF"} written` };
    else {
      const s = fs.readFileSync(out, "latin1");
      res = { pages: (s.match(sheets ? /<table:table\s/g : /\/Type\s*\/Page(?![a-zA-Z])/g) ?? []).length };
    }
  } catch (e) {
    const timedOut = (e as NodeJS.ErrnoException).code === "ETIMEDOUT";
    // The killed launcher can leave soffice.bin running on this profile: stop it.
    if (timedOut) try { execFileSync("pkill", ["-KILL", "-f", profile], { stdio: "ignore" }); } catch { /* none left */ }
    res = { pages: null, error: (e as Error).message.slice(0, 120), timedOut };
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
  pageCache.set(key, res);
  return res;
}

/**
 * L13 schema-valid (review 10, findings 1-3): each edited part, after Markup Compatibility
 * processing, has no schema error the original part does not have, and each added part none
 * at all (schema.ts). A part whose root namespace has no schema here is not checked.
 */
async function schemaRule(edited: string[], added: string[], was: (n: string) => Promise<string | null>, now: (n: string) => Promise<string | null>, scratch: string, shifts: (n: string) => string[], sourceOf: (n: string) => string | null = () => null): Promise<RuleResult> {
  if (!edited.length && !added.length) return { id: "L13 schema-valid", status: "N/A", detail: "no part edited or added" };
  const bad: string[] = [];
  let checked = 0;
  // Review 11, findings 1 and 2: an edited part's changed blocks one by one (schema-units.ts).
  for (const n of edited) {
    const w = await was(n);
    const extra = w === null ? null : partProblems(w, (await now(n)) ?? "", scratch, shifts(n));
    if (extra === null) continue;
    checked++;
    if (extra.length) bad.push(`${n}: ${extra.length} new schema errors, e.g. ${extra[0]!.replace(/^element [^:]+: Schemas validity error : /, "")}`);
  }
  // The source's errors (the whole part's messages, as schemaErrors gives them) are not new in its copy.
  const fromSource = added.filter((n) => sourceOf(n) !== null);
  if (fromSource.length) {
    const pairs = await Promise.all(fromSource.map(async (n) => [(await was(sourceOf(n)!)) ?? "", (await now(n)) ?? ""] as const));
    const errs = schemaErrors(pairs.flat(), scratch);
    fromSource.forEach((n, k) => {
      const [e0, e1] = [errs[2 * k], errs[2 * k + 1]];
      if (e1 === null || e1 === undefined) return;
      checked++;
      const extra = newErrors(e0 ?? [], e1);
      if (extra.length) bad.push(`${n} (added, from ${sourceOf(n)}): ${extra.length} new schema errors, e.g. ${extra[0]!.replace(/^element [^:]+: Schemas validity error : /, "")}`);
    });
  }
  added = added.filter((n) => sourceOf(n) === null);
  const texts = await Promise.all(added.map(async (n) => (await now(n)) ?? ""));
  schemaErrors(texts, scratch).forEach((e, k) => {
    if (e === null) return;
    checked++;
    if (e.length) bad.push(`${added[k]} (added): ${e.length} new schema errors, e.g. ${e[0]!.replace(/^element [^:]+: Schemas validity error : /, "")}`);
  });
  if (!checked) return { id: "L13 schema-valid", status: "N/A", detail: `no schema for the ${edited.length + added.length} edited or added parts` };
  return { id: "L13 schema-valid", status: bad.length ? "FAIL" : "PASS", detail: bad.length ? bad.slice(0, 3).join("; ") : `${checked} parts: no new schema errors` };
}
