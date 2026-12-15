/**
 * Review 14 (findings 4, 5, 6): what an operation creates or moves is held to what it declared, not only to the
 * references being whole.
 *
 * - XLSX notes: `note:<ref>/<author>/<text>` (author and text URI-encoded; an empty author: kept) on the notes'
 *   comments part or their sheet: the saved note on that cell has that text and that author.
 * - XLSX merges under `shift:<row|col>:<at>:<n>`: every original merged range that no deleted band touches is at its
 *   moved place, and there is no other one (sheet-rules.ts moves cells the same way).
 * - PPTX new slides (added, not a copy, not pasted): every shape is an empty placeholder (as Add Slide writes it),
 *   unless the slide's own declaration names that shape (`shape:<id>…`: typed into, or inserted).
 */
import path from "node:path/posix";
import { indexXml, type XmlIndex } from "@ooxml-editor/opc-patch";
import { cellRc } from "./references.js";

type Read = (name: string) => Promise<string | null>;
interface Edit { part: string; element: string; changed?: string[] }
const local = (n: string) => n.replace(/^[\w.-]+:/, "");
/** A part name as OPC reads it: "\\" as "/" (POI 49609.xlsx); the reader matches names case-insensitively. */
const opc = (n: string) => n.replace(/\\/g, "/");
const unescape = (x: string) => x.replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&#(\d+);/g, (_m, d: string) => String.fromCodePoint(Number(d))).replace(/&#x([0-9a-f]+);/gi, (_m, h: string) => String.fromCodePoint(parseInt(h, 16))).replace(/&amp;/g, "&");
const xml = async (read: Read, n: string): Promise<XmlIndex | null> => {
  const t = await read(n);
  try {
    return t === null ? null : indexXml(t);
  } catch {
    return null;
  }
};
async function relTargets(read: Read, part0: string): Promise<{ type: string; target: string }[]> {
  const part = opc(part0);
  const t = await read(path.join(path.dirname(part), "_rels", path.basename(part) + ".rels"));
  if (!t) return [];
  return [...t.matchAll(/<(?:\w+:)?Relationship\b[^>]*>/g)].map((m) => {
    const at = (a: string) => new RegExp(`\\s${a}="([^"]*)"`).exec(m[0])?.[1] ?? "";
    const raw = at("Target");
    return { type: at("Type").split("/").pop() ?? "", target: at("TargetMode") === "External" ? raw : raw.startsWith("/") ? raw.slice(1) : path.normalize(path.join(path.dirname(part), raw)) };
  });
}

export async function noteProblems(edits: readonly Edit[], saved: Read): Promise<string[]> {
  const out: string[] = [];
  for (const ed of edits)
    for (const k of (ed.changed ?? []).filter((x) => x.startsWith("note:"))) {
      const m = /^note:([A-Z]+\d+)\/([^/]*)\/(.*)$/.exec(k);
      if (!m) {
        out.push(`${ed.part}: a note key that does not read: ${k.slice(0, 60)}`);
        continue;
      }
      const [ref, author, text] = [m[1]!, decodeURIComponent(m[2]!), decodeURIComponent(m[3]!)];
      const part = /comments[^/\\]*\.xml$/i.test(ed.part) ? opc(ed.part) : (await relTargets(saved, ed.part)).find((r) => r.type === "comments")?.target;
      const ci = part ? await xml(saved, part) : null;
      const c = ci?.elements.find((e) => local(e.name) === "comment" && (e.attributes.ref ?? "").toUpperCase() === ref);
      if (!ci || !c) {
        out.push(`${ed.part}: no note on ${ref}, where the operation wrote one`);
        continue;
      }
      const got = ci.elements.filter((e) => local(e.name) === "t" && !e.selfClosing && e.start > c.start && e.end < c.end && local(ci.elements[e.parent]?.name ?? "") !== "rPh").map((e) => unescape(ci.text.slice(e.contentStart, e.contentEnd))).join("");
      if (got.replace(/\r\n?/g, "\n") !== text.replace(/\r\n?/g, "\n")) out.push(`${part}: the note on ${ref} says "${got.slice(0, 40)}", not what was typed`);
      if (author) {
        const names = ci.elements.filter((e) => local(e.name) === "author").map((e) => unescape(ci.text.slice(e.contentStart, e.contentEnd)));
        const who = names[Number(c.attributes.authorId ?? "0")];
        if (who !== author) out.push(`${part}: the note on ${ref} is by ${who ?? "no author"}, not ${author}`);
      }
    }
  return out;
}

export async function mergeShiftProblems(edits: readonly Edit[], original: Read, saved: Read): Promise<string[]> {
  const out: string[] = [];
  for (const ed of edits.filter((e) => /^xl\/worksheets\/[^/]+\.xml$/i.test(opc(e.part)))) {
    const shifts = (ed.changed ?? []).map((k) => /^shift:(row|col):(\d+):(-?\d+)$/.exec(k)).filter((m): m is RegExpExecArray => !!m);
    // shortcut: one row or column op per declaration (a sweep step, an e2e save of one op); a save that
    // declares several ops at once is held by the cell rules only.
    if (shifts.length !== 1) continue;
    const [axis, at, n] = [shifts[0]![1]!, Number(shifts[0]![2]), Number(shifts[0]![3])];
    const move = (i: number): number | null => (i < at ? i : n > 0 ? i + n : i < at - n ? null : i + n);
    const merges = async (r: Read) => {
      const i = await xml(r, ed.part);
      return (i?.elements ?? []).filter((e) => local(e.name) === "mergeCell").map((e) => e.attributes.ref ?? "");
    };
    const was = await merges(original), now = new Set(await merges(saved));
    const want = new Set<string>();
    let unsure = false;
    for (const ref of was) {
      const [a, b = a] = ref.split(":");
      const p = cellRc(a!), q = cellRc(b!);
      if (!p || !q) continue;
      const k = axis === "row" ? 0 : 1;
      const [lo, hi] = [move(p[k] + 1), move(q[k] + 1)];
      // shortcut: a merge a deleted band touches shrinks or goes as the editor decides; it is not held here.
      if (lo === null || hi === null) {
        unsure = true;
        continue;
      }
      const name = (rc: [number, number], v: number) => {
        const [r, c] = k === 0 ? [v, rc[1] + 1] : [rc[0] + 1, v];
        let s = "";
        for (let x = c; x > 0; x = Math.floor((x - 1) / 26)) s = String.fromCharCode(65 + ((x - 1) % 26)) + s;
        return `${s}${r}`;
      };
      const r = `${name(p, lo)}:${name(q, hi)}`;
      want.add(r);
      if (!now.has(r)) out.push(`${ed.part}: the merged range ${ref} is not at ${r} after the ${axis} op`);
    }
    if (!unsure) for (const r of now) if (!want.has(r)) out.push(`${ed.part}: a merged range ${r} the ${axis} op did not move there`);
  }
  return out;
}

/** Shape ids a declaration on a slide names (`shape:<id>…`); null: one shape the declaration cannot name (p:txBody, p:sp). */
function declaredShapes(edits: readonly Edit[], part: string): Set<string> | null {
  const ids = new Set<string>();
  for (const ed of edits.filter((e) => e.part === part)) {
    if (ed.element !== "p:spTree") return null;
    for (const k of ed.changed ?? []) {
      const m = /^shape:([^/]+)/.exec(k);
      if (m) ids.add(m[1]!);
    }
  }
  return ids;
}

export async function newSlideProblems(slides: readonly string[], edits: readonly Edit[], saved: Read): Promise<string[]> {
  const out: string[] = [];
  for (const part of slides) {
    const t = await saved(part);
    if (t === null) continue;
    let idx: XmlIndex;
    try {
      idx = indexXml(t);
    } catch {
      continue; // L5 reports it
    }
    const tree = idx.elements.find((e) => e.name === "p:spTree");
    if (!tree) continue;
    const named = declaredShapes(edits, part);
    let free = named === null ? 1 : 0;
    for (const sp of idx.children(tree).filter((e) => /^p:(sp|pic|graphicFrame|grpSp|cxnSp|contentPart)$/.test(e.name))) {
      const id = idx.elements.find((e) => e.name === "p:cNvPr" && e.start > sp.start && e.end < sp.end)?.attributes.id ?? "";
      if (named?.has(id)) continue;
      const ph = idx.elements.some((e) => e.name === "p:ph" && e.start > sp.start && e.end < sp.end);
      const text = idx.elements.some((e) => e.name === "a:t" && !e.selfClosing && e.start > sp.start && e.end < sp.end && e.contentEnd > e.contentStart);
      if (ph && !text) continue;
      if (free > 0) {
        free--;
        continue;
      }
      out.push(`${part}: a new slide holds ${ph ? "text in placeholder" : "a shape"} ${id} that its declaration does not name`);
    }
  }
  return out;
}
