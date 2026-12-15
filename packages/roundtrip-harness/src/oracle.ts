/**
 * Review 15: the expected-result oracle. From the user's operations as the editor recorded them (the op log:
 * what was typed where, which format was asked for on which characters, Enter, undo, redo, Duplicate Slide,
 * paste, Add Slide), it computes what each edited text body should hold, character by character, and compares
 * the saved file with that. It reads the original package and the op log only: no editor code (it imports
 * nothing from the editor packages), and not the editor's own declaration (`p:<n>`, `fmt@`, `rpr:`).
 *
 * The op log rides with the declaration as one pseudo edit, `[ops]#op-log{<op>,<op>,…}`, each op URI-encoded
 * JSON, so every caller that passes the editor's declarations passes it too. checkRoundtrip takes it out of the
 * edit list and reports the oracle as L14 expected-result.
 *
 * What it predicts, per text body an op touched (PPTX shape txBody, DOCX main story):
 * - the paragraphs' texts (an atom such as a line break, a field or a tab is one character);
 * - each kept character's run properties: the original's, with every format op that covered it applied;
 * - each typed or pasted character's run properties: those of a character next to it, of the text it replaced,
 *   or of its paragraph's end mark (the editors take the format of the run the caret is in);
 * - for slides an op created (Duplicate Slide, paste of a slide copied in this deck, Add Slide): the set of shapes,
 *   each shape outside its text (the source's, as it was when copied; for Add Slide an empty placeholder of the
 *   layout), and each shape's text as above.
 * Undo and redo step through the oracle's own states; the op's `d` (the editor's history depth after it) groups
 * typing the editor merges into one step.
 *
 * shortcut: an edit the op log does not describe (an "opaque" op: a table, a style, a list, a size or colour in
 * DOCX, a table cell's text in PPTX) stops the oracle for that body; the declaration rules still hold it. A paste
 * from another deck is held by the declaration rules only. Paragraph properties are not predicted.
 */
import { indexXml, type XmlElementSpan, type XmlIndex } from "@ooxml-editor/opc-patch";
import { wordChars } from "./docx-scope.js";

export const OPLOG_PART = "[ops]";
export const OPLOG_ELEMENT = "op-log";

export interface Pos {
  p: number;
  o: number;
}
export type Op = { d?: number } & (
  | { k: "replace"; t: string; a: Pos; b: Pos; text: string }
  | { k: "split" | "br"; t: string; a: Pos; b: Pos }
  | { k: "fmt"; t: string; a: Pos; b: Pos; f: { kind: string; on?: boolean; pt?: number; rgb?: string; prop?: string } }
  | { k: "opaque"; t?: string; parts?: string[]; shape?: string }
  | { k: "pfmt"; t?: string; a?: Pos; b?: Pos }
  | { k: "undo" | "redo" }
  | { k: "dup"; from: string; to: string }
  | { k: "copy-slide"; part: string; clip: string }
  | { k: "paste-slide"; to: string; clip: string | null }
  | { k: "add-slide"; to: string; layout: string }
  | { k: "track"; author: string; on?: boolean }
  | { k: "insert-picture"; sha: string; part?: string }
  | { k: "footnote"; id: string; text: string }
  | { k: "reply"; parent: string; id?: string; text: string }
  | { k: "giveup"; why: string }
  /** r18: paragraph p of t is not followed (an input the model cannot place, inside it); "split": Enter at an unknown
   * place in p, so p and the new paragraph after it are both not followed. */
  | { k: "unk"; t: string; p: number; split?: boolean }
);
export type Body = Para[];

/** Encode an op log as the pseudo edit the declaration carries. */
export const opLogEdit = (ops: readonly Op[]): string => `${OPLOG_PART}#${OPLOG_ELEMENT}{${ops.map((o) => encodeURIComponent(JSON.stringify(o))).join(",")}}`;

/** A character: its text and the run properties it may have (canonical, see props()); "*" is any (an atom). */
interface Ch {
  ch: string;
  ok: string[];
  /** Formatted by an op, or new (typed, pasted): a declared format range may cover it. */
  f?: boolean;
  /** DOCX: a break (line, column, page), not counted in positions. */
  z?: boolean;
  /** A line break or a field (PPTX): one position, compared by its format only when an op made it. */
  atom?: boolean;
  made?: boolean;
  /** PPTX: an empty run right after this character (text typed after it goes into that run). */
  after?: string;
  /** DOCX: inside a tracked insertion; with a tracked format change. */
  ins?: boolean;
  rc?: boolean;
}
interface Para {
  chars: Ch[];
  end: string;
  /** After Enter or a delete that empties it: the format text typed into the empty paragraph takes. */
  carry?: string[];
  /** PPTX, a paragraph Enter made: its end mark may also be the format at the split (pptx-editor writes an empty
   * paragraph's a:endParaRPr from that run, and an undo reads it back as the paragraph's own). */
  endOk?: string[];
  /** PPTX: an empty first run; its a:pPr (squeezed), "*" once a paragraph format freed it. */
  lead?: string;
  pPr?: string;
  /** DOCX: the paragraph style. PPTX: the paragraph has an a:endParaRPr. */
  ps?: string;
  endX?: boolean;
  /** r18: not followed (its text and formats are not compared). */
  unk?: boolean;
  /** DOCX: inside a table cell; numbered (w:numPr). */
  cell?: boolean;
  list?: boolean;
}
type Read = (name: string) => Promise<string | null>;

const ATOM = "\ufffc";
const ANY = "*";
const IGNORED_A = new Set(["lang", "altLang", "dirty", "err", "noProof", "smtClean", "smtId", "bmk"]);
const FILLS = new Set(["a:noFill", "a:solidFill", "a:gradFill", "a:blipFill", "a:pattFill", "a:grpFill"]);
const TOGGLES_W = new Set(["w:b", "w:bCs", "w:i", "w:iCs", "w:caps", "w:smallCaps", "w:strike", "w:dstrike", "w:outline", "w:shadow", "w:emboss", "w:imprint", "w:vanish", "w:webHidden"]);

const canon = (m: Map<string, string>) => JSON.stringify([...m].sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0)));
const uncanon = (s: string) => new Map<string, string>(JSON.parse(s) as [string, string][]);
const squeeze = (x: string) => x.replace(/>\s+</g, "><").trim();

/** Run properties as a map: PPTX attributes as `@name`, child elements by name (their XML); DOCX children by name (toggles as 1 / 0). */
function props(idx: XmlIndex, rPr: XmlElementSpan | undefined, word: boolean): string {
  const m = new Map<string, string>();
  if (rPr) {
    if (!word) for (const [k, v] of Object.entries(rPr.attributes)) if (!IGNORED_A.has(k) && !k.startsWith("xmlns")) m.set(`@${k}`, v);
    for (const c of idx.children(rPr)) {
      if (word && (c.name === "w:rPrChange" || c.name === "w:ins" || c.name === "w:del")) continue;
      if (word && TOGGLES_W.has(c.name)) m.set(c.name, /^(0|false|off)$/.test(c.attributes["w:val"] ?? "") ? "0" : "1");
      else if (word && c.attributes["w:val"] !== undefined && Object.keys(c.attributes).length === 1) m.set(c.name, c.attributes["w:val"]!);
      else m.set(c.name, squeeze(idx.text.slice(c.start, c.end)));
    }
  }
  return canon(m);
}
const propsOfXml = (xml: string, word: boolean): string => {
  if (!xml) return canon(new Map());
  const idx = indexXml(xml);
  return props(idx, idx.elements[0], word);
};

// ---------- reading bodies ----------

/** A PPTX shape's p:sp by its p:cNvPr id (top level or in a group), or null (not there, or not a p:sp). */
export function pptxShape(idx: XmlIndex, id: string): XmlElementSpan | null {
  for (const el of idx.elements) {
    if (el.name !== "p:cNvPr" || el.attributes.id !== id) continue;
    const shape = idx.elements[idx.elements[el.parent]!.parent];
    return shape && shape.name === "p:sp" ? shape : null;
  }
  return null;
}
export function pptxTxBody(idx: XmlIndex, id: string): XmlElementSpan | null {
  // r18 (review 17, finding 5): a table cell is "<frame id>@<row>,<column>" (the recorder's hit test on the table).
  const cell = /^(.+)@(\d+),(\d+)$/.exec(id);
  if (cell) return pptxCellTxBody(idx, cell[1]!, Number(cell[2]), Number(cell[3]));
  const sp = pptxShape(idx, id);
  return sp ? (idx.children(sp).find((c) => c.name === "p:txBody") ?? null) : null;
}
/** The a:txBody of cell (row, column) of the table in graphic frame `id`; null when there is none. */
export function pptxCellTxBody(idx: XmlIndex, id: string, row: number, col: number): XmlElementSpan | null {
  for (const el of idx.elements) {
    if (el.name !== "p:cNvPr" || el.attributes.id !== id) continue;
    const frame = idx.elements[idx.elements[el.parent]!.parent];
    if (!frame || frame.name !== "p:graphicFrame") return null;
    const tbl = idx.elements.find((e) => e.name === "a:tbl" && e.start > frame.start && e.end < frame.end);
    const tr = tbl ? idx.children(tbl).filter((c) => c.name === "a:tr")[row] : undefined;
    const tc = tr ? idx.children(tr).filter((c) => c.name === "a:tc")[col] : undefined;
    return tc ? (idx.children(tc).find((c) => c.name === "a:txBody") ?? null) : null;
  }
  return null;
}
/** Whether `id` names a shape, or a cell of a table, on the slide. */
export const pptxTarget = (idx: XmlIndex, id: string): boolean => (/@\d+,\d+$/.test(id) ? pptxTxBody(idx, id) !== null : pptxShape(idx, id) !== null);
export function pptxBody(idx: XmlIndex, tb: XmlElementSpan | null): Body {
  if (!tb) return [{ chars: [], end: canon(new Map()), pPr: "" }];
  return idx.children(tb).filter((c) => c.name === "a:p").map((p) => {
    const chars: Ch[] = [];
    let lead: string | undefined;
    let end = canon(new Map()), pPr = "", endX = false;
    for (const it of idx.children(p)) {
      if (it.name === "a:r") {
        const kids = idx.children(it);
        const pr = props(idx, kids.find((k) => k.name === "a:rPr"), false);
        const t = kids.filter((k) => k.name === "a:t" && !k.selfClosing).map((k) => unescape(idx.text.slice(k.contentStart, k.contentEnd))).join("");
        // An empty run: text typed where it sits goes into it (pptx-editor txbody insertInline: the last run ending there).
        if (!t) {
          if (chars.length) chars[chars.length - 1]!.after = pr;
          else lead = pr;
        }
        for (let u = 0; u < t.length; u++) chars.push({ ch: t[u]!, ok: [pr] });
      } else if (it.name === "a:br" || it.name === "a:fld") {
        const pr = props(idx, idx.children(it).find((k) => k.name === "a:rPr"), false);
        chars.push({ ch: ATOM, ok: [pr], atom: true });
      } else if (it.name === "a:endParaRPr") (end = props(idx, it, false)), (endX = true);
      else if (it.name === "a:pPr") pPr = squeeze(idx.text.slice(it.start, it.end));
    }
    return { chars, end, pPr, endX, ...(lead !== undefined ? { lead } : {}) };
  });
}
const BLOCKS = new Set(["w:sdt", "w:sdtContent", "w:customXml", "w:ins", "w:del", "w:moveTo", "w:moveFrom", "w:smartTag"]);
/** The story's paragraphs in document order, as the editor numbers them: body level, table cells, block wrappers. */
function storyParas(idx: XmlIndex, root: XmlElementSpan): XmlElementSpan[] {
  const out: XmlElementSpan[] = [];
  const visit = (el: XmlElementSpan) => {
    for (const c of idx.children(el)) {
      if (c.name === "w:p") out.push(c);
      else if (c.name === "w:tbl") {
        for (const tr of idx.children(c).filter((x) => x.name === "w:tr"))
          for (const tc of idx.children(tr)) {
            if (tc.name === "w:tc") visit(tc);
            else if (tc.name === "w:sdt") for (const sc of idx.children(tc).filter((x) => x.name === "w:sdtContent")) for (const t of idx.children(sc).filter((x) => x.name === "w:tc")) visit(t);
          }
      } else if (BLOCKS.has(c.name)) visit(c);
    }
  };
  visit(root);
  return out;
}
const W_WRAP = new Set(["w:hyperlink", "w:sdt", "w:sdtContent", "w:smartTag", "w:customXml", "w:ins", "w:moveTo", "w:fldSimple", "w:dir", "w:bdo"]);
const W_ATOMS: Record<string, string> = { "w:tab": "\t", "w:ptab": "\t", "w:noBreakHyphen": "\u2011", "w:sym": "\ufffc" };
/**
 * A DOCX paragraph's characters, counted as positions count them (the text, tabs, non-breaking hyphens, symbols; not
 * deleted text, field codes or hidden runs), plus its line, column and page breaks as zero-width characters (review
 * 16, finding 3) and, per character, whether it sits in a tracked insertion and has a tracked format change (finding 4).
 */
function wordParaChars(idx: XmlIndex, p: XmlElementSpan, meta: { lead?: string; first?: string } = {}): Ch[] {
  const out: Ch[] = [];
  const fields: string[] = [];
  const visit = (el: XmlElementSpan, ins: boolean) => {
    for (const c of idx.children(el)) {
      if (c.name === "w:r") run(c, ins);
      else if (c.name === "w:ruby") {
        const base = idx.children(c).find((x) => x.name === "w:rubyBase");
        if (base) visit(base, ins);
      } else if (W_WRAP.has(c.name)) visit(c, ins || c.name === "w:ins");
    }
  };
  const run = (r: XmlElementSpan, ins: boolean) => {
    const kids = idx.children(r);
    const rp = kids.find((k) => k.name === "w:rPr");
    const pr = props(idx, rp, true);
    const rc = !!rp && idx.children(rp).some((k) => k.name === "w:rPrChange");
    const vanish = rp ? idx.children(rp).some((k) => k.name === "w:vanish" && !/^(0|false|off)$/.test(k.attributes["w:val"] ?? "")) : false;
    for (const t of kids) {
      if (t.name === "w:fldChar") {
        const ty = t.attributes["w:fldCharType"];
        if (ty === "begin") fields.push("code");
        else if (ty === "separate" && fields.length) fields[fields.length - 1] = "result";
        else if (ty === "end") fields.pop();
        continue;
      }
      if (fields.includes("code") || vanish) continue;
      // A paragraph with no text but a run (a picture or chart only): typed text takes that run's look.
      if (meta.first === undefined) meta.first = pr;
      if (t.name === "w:br" || t.name === "w:cr") {
        out.push({ ch: t.attributes["w:type"] === "page" ? "\f" : t.attributes["w:type"] === "column" ? "\v" : "\n", ok: [ANY], z: true, ins });
        continue;
      }
      const s = t.name === "w:t" && !t.selfClosing ? unescape(idx.text.slice(t.contentStart, t.contentEnd)) : (W_ATOMS[t.name] ?? "");
      // An empty w:t before the first character: typing at the paragraph's start goes in there (docx-editor insertText).
      if (t.name === "w:t" && !s && !out.length && meta.lead === undefined) meta.lead = pr;
      for (let i = 0; i < s.length; i++) out.push({ ch: s[i]!, ok: [pr], ins, rc });
    }
  };
  visit(p, false);
  return out;
}
export function docxBody(idx: XmlIndex): Body | null {
  const root = idx.elements.find((e) => e.name === "w:body");
  if (!root) return null;
  return storyParas(idx, root).map((p) => {
    const pPr = idx.children(p).find((c) => c.name === "w:pPr");
    const mark = pPr ? idx.children(pPr).find((c) => c.name === "w:rPr") : undefined;
    const ps = pPr ? idx.children(pPr).find((c) => c.name === "w:pStyle")?.attributes["w:val"] : undefined;
    const meta: { lead?: string; first?: string } = {};
    const chars = wordParaChars(idx, p, meta);
    const lead = chars.length ? meta.lead : meta.first;
    // r18: where Tab goes (a cell: the next cell; a numbered paragraph: its level; else a tab character).
    let up = idx.elements[p.parent], cell = false;
    for (; up; up = up.parent >= 0 ? idx.elements[up.parent] : undefined) if (up.name === "w:tc") cell = true;
    const list = !!pPr && idx.children(pPr).some((c) => c.name === "w:numPr");
    return { chars, end: props(idx, mark, true), pPr: "", ...(ps ? { ps } : {}), ...(lead !== undefined ? { lead } : {}), ...(cell ? { cell } : {}), ...(list ? { list } : {}) };
  });
}
function unescape(t: string): string {
  return t.replace(/&(lt|gt|amp|quot|apos|#x[0-9a-f]+|#\d+);/gi, (_m, e: string) => (e[0] === "#" ? String.fromCodePoint(e[1] === "x" || e[1] === "X" ? parseInt(e.slice(2), 16) : Number(e.slice(1))) : ({ lt: "<", gt: ">", amp: "&", quot: '"', apos: "'" } as Record<string, string>)[e.toLowerCase()]!));
}

/** DOCX styles (review 16, finding 2): whether a paragraph style and a character style show a toggle, through basedOn. */
export interface Styles {
  shows(pStyle: string | undefined, rStyle: string | undefined, prop: string): boolean;
}
export function readStyles(xml: string | null): Styles {
  const map = new Map<string, { based?: string; type?: string; on: Map<string, boolean>; def?: boolean }>();
  const defaults = new Map<string, boolean>();
  if (xml) {
    const idx = indexXml(xml);
    const toggles = (rPr: XmlElementSpan | undefined, m: Map<string, boolean>) => {
      for (const c of rPr ? idx.children(rPr) : []) {
        const v = c.attributes["w:val"] ?? "";
        if (c.name === "w:u") m.set("w:u", v !== "none" && v !== "");
        else if (TOGGLES_W.has(c.name)) m.set(c.name, !/^(0|false|off)$/.test(v));
      }
    };
    const dd = idx.elements.find((e) => e.name === "w:rPrDefault");
    toggles(dd && idx.elements.find((e) => e.name === "w:rPr" && e.start > dd.start && e.end < dd.end), defaults);
    for (const st of idx.elements.filter((e) => e.name === "w:style")) {
      const kids = idx.children(st);
      const on = new Map<string, boolean>();
      toggles(kids.find((k) => k.name === "w:rPr"), on);
      map.set(st.attributes["w:styleId"] ?? "", { based: kids.find((k) => k.name === "w:basedOn")?.attributes["w:val"], type: st.attributes["w:type"], on, def: st.attributes["w:default"] === "1" || st.attributes["w:default"] === "true" });
    }
  }
  const defP = [...map.entries()].find(([, s]) => s.type === "paragraph" && s.def)?.[0];
  const chain = (id: string | undefined, prop: string): boolean | undefined => {
    for (let k = 0, s = id; s && k < 20; k++) {
      const st = map.get(s);
      if (!st) return undefined;
      if (st.on.has(prop)) return st.on.get(prop);
      s = st.based;
    }
    return undefined;
  };
  return { shows: (p, r, prop) => chain(r, prop) ?? chain(p ?? defP, prop) ?? defaults.get(prop) ?? false };
}

// ---------- applying ops ----------

const clone = (b: Body): Body => b.map((p) => ({ ...p, chars: p.chars.map((c) => ({ ...c, ok: [...c.ok] })), ...(p.carry ? { carry: [...p.carry] } : {}) }));
const uniq = (xs: string[]) => [...new Set(xs)];
/** The index in `chars` of position `o` (positions skip zero-width characters). */
function ix(p: Para, o: number): number {
  let n = 0;
  for (let i = 0; i < p.chars.length; i++) {
    if (p.chars[i]!.z) continue;
    if (n === o) return i;
    n++;
  }
  return p.chars.length;
}
export const plen = (p: Para) => p.chars.filter((c) => !c.z).length;
/** Paragraph texts as positions count them. */
export const textsOf = (b: Body) => b.map((p) => p.chars.filter((c) => !c.z).map((c) => c.ch).join(""));

function del(body: Body, a: Pos, b: Pos): Ch[] {
  if (a.p > b.p || (a.p === b.p && a.o > b.o)) [a, b] = [b, a];
  if (a.p === b.p && a.o === b.o) return [];
  const first = body[a.p]!, last = body[b.p]!;
  const ia = ix(first, a.o), ib = ix(last, b.o);
  // Zero-width characters right before b (a break at the boundary) stay.
  let keep = ib;
  while (keep > (a.p === b.p ? ia : 0) && last.chars[keep - 1]!.z) keep--;
  const boundary = last.chars.slice(keep, ib);
  const gone = a.p === b.p ? first.chars.slice(ia, keep) : [...first.chars.slice(ia), ...body.slice(a.p + 1, b.p).flatMap((p) => p.chars), ...last.chars.slice(0, keep)];
  const merged: Para = { ...first, chars: [...first.chars.slice(0, ia), ...boundary, ...last.chars.slice(ib)], end: a.p === b.p ? first.end : last.end };
  // PPTX: a delete over paragraphs may keep the first paragraph's end mark (pptx-editor deleteRange keeps the first).
  if (a.p !== b.p) merged.endOk = uniq([first.end, ...(first.endOk ?? [])]);
  // A paragraph the delete empties keeps the deleted text's format for text typed next (its run stays, empty).
  delete merged.carry;
  if (!plen(merged)) merged.carry = gone.filter((c) => !c.z && !c.atom).slice(0, 1).flatMap((c) => c.ok);
  // Two empty paragraphs joined: the text typed next may take either paragraph mark's format.
  if (!plen(merged) && !merged.carry?.length && a.p !== b.p) merged.carry = uniq([first.end, last.end]);
  else if (first.carry && a.p === b.p) merged.carry = first.carry;
  if (!merged.carry?.length) delete merged.carry;
  body.splice(a.p, b.p - a.p + 1, merged);
  return gone;
}
/**
 * Review 16, finding 11: the one format text typed at `o` takes: the character before it (or an empty run right after
 * that character, which the text goes into); at the paragraph's start an empty first run, else the character after;
 * in an empty paragraph the format it kept (Enter, a delete), else its end mark. Replacing a selection may also take
 * the replaced text's first character's format.
 */
function inherit(p: Para, o: number, gone: Ch[], word: boolean): string[] {
  const i = ix(p, o);
  let prev: Ch | undefined;
  for (let k = i - 1; k >= 0; k--) if (!p.chars[k]!.z) { prev = p.chars[k]; break; }
  let next: Ch | undefined;
  for (let k = i; k < p.chars.length; k++) if (!p.chars[k]!.z) { next = p.chars[k]; break; }
  const g = gone.find((c) => !c.z && !c.atom)?.ok ?? [];
  let base: string[];
  if (prev) base = !word && prev.after !== undefined ? [prev.after] : prev.ok;
  else if (p.lead !== undefined) base = word ? [p.lead, ...(next ? next.ok : [])] : [p.lead];
  else if (next) base = next.ok;
  else base = p.carry?.length ? p.carry : [p.end];
  return uniq([...base, ...g]);
}
export interface Ctx {
  word: boolean;
  styles: Styles;
  /** Track changes on (DOCX): typed text must be a tracked insertion, a format a tracked format change. */
  track: boolean;
}
/** Whether a character shows a toggle now: its own property, else (DOCX) its styles. */
function showsNow(c: Ch, p: Para, prop: string, ctx: Ctx): boolean {
  const m = uncanon(c.ok[0]!);
  if (!ctx.word) {
    const v = m.get(`@${prop}`);
    return prop === "u" ? !!v && v !== "none" : v === "1" || v === "true";
  }
  const v = m.get(prop);
  if (v !== undefined) return prop === "w:u" ? v !== "none" : v === "1";
  return ctx.styles.shows(p.ps, m.get("w:rStyle"), prop);
}
/** A format op applied to one canonical property set: each value it may leave (review 16, finding 2: what shows). */
function formatted(s: string, f: FmtSpec, ctx: Ctx, p: Para): string[] {
  const m = uncanon(s);
  const set = (k: string, vs: (string | null)[]) =>
    vs.map((v) => {
      const n = new Map(m);
      if (v === null) n.delete(k);
      else n.set(k, v);
      return canon(n);
    });
  if (ctx.word) {
    const prop = f.prop ?? `w:${f.kind}`, cur = m.get(prop);
    const style = ctx.styles.shows(p.ps, m.get("w:rStyle"), prop);
    // After "on" the character shows it: its own property on, or none and its style shows it. After "off" it does not.
    if (prop === "w:u") return f.on ? set(prop, cur && cur !== "none" ? [cur] : ["single", ...(style ? [null] : [])]) : set(prop, ["none", ...(!style ? [null] : [])]);
    return set(prop, f.on ? ["1", ...(style ? [null] : [])] : ["0", ...(!style ? [null] : [])]);
  }
  if (f.kind === "b" || f.kind === "i") return set(`@${f.kind}`, [f.on ? "1" : "0"]);
  if (f.kind === "u") return set("@u", [f.on ? "sng" : "none"]);
  if (f.kind === "sz") return set("@sz", [String(Math.round(Math.min(4000, Math.max(1, f.pt ?? 0)) * 100))]);
  if (f.kind === "color") {
    for (const k of FILLS) m.delete(k);
    m.set("a:solidFill", `<a:solidFill><a:srgbClr val="${String(f.rgb).toUpperCase()}"/></a:solidFill>`);
    return [canon(m)];
  }
  return [s];
}
type FmtSpec = { kind: string; on?: boolean; pt?: number; rgb?: string; prop?: string };

function apply(body: Body, op: Op, ctx: Ctx): void {
  const word = ctx.word;
  const ord = (a: Pos, b: Pos): [Pos, Pos] => (a.p < b.p || (a.p === b.p && a.o <= b.o) ? [a, b] : [b, a]);
  if (op.k === "replace") {
    const [a] = ord(op.a, op.b);
    const gone = del(body, op.a, op.b);
    let { p, o } = a;
    let ok = inherit(body[p]!, o, gone, word);
    const lines = op.text.replace(/\r\n?/g, "\n").split("\n");
    const i0 = ix(body[p]!, o), first = p;
    // A break right before where a pasted text with lines goes: which half it ends in is not known (as for split).
    const edgeZ = word && lines.length > 1 && i0 > 0 && !!body[p]!.chars[i0 - 1]!.z;
    lines.forEach((line, k) => {
      if (k > 0) {
        const cur = body[p]!, i = ix(cur, o);
        body.splice(p + 1, 0, { ...cur, chars: cur.chars.slice(i), carry: [...ok], ...(word ? { lead: undefined } : {}) });
        if (word && i > 0 && cur.chars[i - 1]!.z) cur.unk = body[p + 1]!.unk = true; // a break at the edge, as for split
        cur.chars = cur.chars.slice(0, i);
        p++;
        o = 0;
        // DOCX: each later line is typed at the start of the paragraph split off (docx-editor typeAt: split, then
        // insertText at 0), so it takes the format of the text after it there.
        if (word) ok = inherit(body[p]!, 0, [], word);
      }
      const cur = body[p]!, i = ix(cur, o);
      // The empty run the text went into is not empty any more.
      if (!word && i > 0 && cur.chars[i - 1]!.after !== undefined) delete cur.chars[i - 1]!.after;
      if (i === 0) delete cur.lead;
      const add: Ch[] = line.split("").map((ch) => ({ ch, ok: [...ok], f: true, ...(ctx.track ? { ins: true } : {}) }));
      cur.chars.splice(i, 0, ...add);
      if (add.length) delete cur.carry;
      o += add.length;
    });
    if (edgeZ) for (let q = first; q <= p; q++) body[q]!.unk = true;
  } else if (op.k === "split" || op.k === "br") {
    const [at] = ord(op.a, op.b);
    const gone = del(body, op.a, op.b);
    const cur = body[at.p]!, i = ix(cur, at.o);
    // shortcut: DOCX, a break (zero width) right before the split goes to either half by the runs around it
    // (docx-editor splitAt climbs to the highest element that ends there); both halves are not followed. Upgrade: keep
    // each character's run in the model.
    const breakAtEdge = word && op.k === "split" && i > 0 && !!cur.chars[i - 1]!.z;
    // A line break takes the format of the text before it (pptx-editor insertLineBreak), as typed text does.
    if (op.k === "br") cur.chars.splice(i, 0, { ch: ATOM, ok: inherit(cur, at.o, gone, word), atom: true, made: true, f: true });
    else {
      const carry = inherit(cur, at.o, gone, word);
      // The new paragraph's end mark is the old one without its hyperlink (pptx-editor splitParagraph `unlinked`).
      const unlink = (x: string) => {
        if (word || x === ANY) return x;
        const um = uncanon(x);
        um.delete("a:hlinkClick");
        um.delete("a:hlinkMouseOver");
        return canon(um);
      };
      const tail = i === cur.chars.length ? uniq(carry.map(unlink)) : carry;
      body.splice(at.p + 1, 0, { ...cur, chars: cur.chars.slice(i), carry: tail, endOk: [...tail, unlink(cur.end)], lead: undefined });
      if (!word) delete body[at.p + 1]!.lead;
      cur.chars = cur.chars.slice(0, i);
      if (!plen(cur)) cur.carry = carry;
      if (breakAtEdge) cur.unk = body[at.p + 1]!.unk = true;
    }
  } else if (op.k === "fmt") {
    let [a, b] = ord(op.a, op.b);
    // PPTX: a format with the caret only (no selection) goes to the whole paragraph (pptx-editor formatRuns).
    const whole = !word && a.p === b.p && a.o === b.o;
    const f: FmtSpec = { ...op.f };
    if (f.on === undefined && (f.kind === "b" || f.kind === "i" || f.kind === "u")) {
      // A toggle: off when the selection shows it (DOCX: every character; PPTX: its first character), else on.
      const prop = word ? (f.prop ?? `w:${f.kind}`) : f.kind;
      const sel: [Ch, Para][] = [];
      for (let k = a.p; k <= b.p; k++) {
        const p = body[k]!, from = whole || k > a.p ? 0 : ix(p, a.o), to = whole || k < b.p ? p.chars.length : ix(p, b.o);
        for (let i = from; i < to; i++) if (!p.chars[i]!.z && !p.chars[i]!.atom) sel.push([p.chars[i]!, p]);
      }
      // A character whose possible formats (typed text may take either neighbour's) disagree leaves the toggle open.
      const shows = ([c, p]: [Ch, Para]): boolean | null => {
        // shortcut: docx-editor reads underline from the run only, never from a style (renderedHas), so an underline
        // only the style shows leaves the toggle open; reading styles in the editor would close it.
        if (word && prop === "w:u" && c.ok.some((x) => !uncanon(x).has("w:u") && ctx.styles.shows(p.ps, uncanon(x).get("w:rStyle"), "w:u"))) return null;
        const vs = new Set(c.ok.map((x) => showsNow({ ...c, ok: [x] }, p, prop, ctx)));
        return vs.size === 1 ? [...vs][0]! : null;
      };
      const v = word ? sel.map(shows) : sel.slice(0, 1).map(shows);
      if (v.includes(false) || (!word && !v.length)) f.on = true;
      else if (!v.includes(null)) f.on = false;
    }
    const fmts = (x: string, p: Para) => (f.on === undefined && (f.kind === "b" || f.kind === "i" || f.kind === "u") ? [...formatted(x, { ...f, on: true }, ctx, p), ...formatted(x, { ...f, on: false }, ctx, p)] : formatted(x, f, ctx, p));
    for (let k = a.p; k <= b.p; k++) {
      const p = body[k]!;
      const from = whole || k > a.p ? 0 : ix(p, a.o), to = whole || k < b.p ? p.chars.length : ix(p, b.o);
      for (let i = from; i < to; i++) {
        const c = p.chars[i]!;
        c.f = true;
        if (c.z || c.atom) continue;
        c.ok = uniq(c.ok.flatMap((s) => fmts(s, p)));
        if (ctx.track) c.rc = true;
      }
      // The end mark takes the format when the whole paragraph is formatted, or it has no text (PPTX).
      // (pptx-editor formatRuns: the a:endParaRPr there, or a new one when the paragraph has no text.)
      if (!word && from === 0 && to === p.chars.length && (p.endX || !plen(p))) (p.end = fmts(p.end, p)[0]!), (p.endX = true);
    }
  } else if (op.k === "pfmt") {
    const [a, b] = ord(op.a ?? { p: 0, o: 0 }, op.b ?? { p: body.length - 1, o: 0 });
    for (let k = a.p; k <= b.p && k < body.length; k++) body[k]!.pPr = ANY;
  }
}

// ---------- the replay ----------

interface Created {
  kind: "dup" | "paste" | "add";
  /** The original part the slide's shapes come from (dup / paste), or the layout (add). */
  src: string | null;
  /** The source's shapes were edited in ways the log does not describe before the copy: shapes are not compared. */
  opaque: boolean;
  /** Shapes changed later by an opaque op (null: the whole slide). */
  freed: Set<string> | null;
}
interface State {
  bodies: Map<string, Body | "opaque">;
  /** part -> where its shapes come from (created parts), resolved to an original part. */
  created: Map<string, Created>;
  clips: Map<string, { src: string | null; bodies: Map<string, Body | "opaque">; opaque: boolean; freed: Set<string> | null }>;
  /** Original part -> shapes an opaque op changed (null: the whole part). */
  freed: Map<string, Set<string> | null>;
  /** DOCX: footnote id -> the text the user wrote; reply comment id -> its parent comment's id. */
  footnotes: Map<string, string>;
  replies: Map<string, string>;
}
const cloneState = (s: State): State => ({
  bodies: new Map([...s.bodies].map(([k, v]) => [k, v === "opaque" ? v : clone(v)])),
  created: new Map([...s.created].map(([k, v]) => [k, { ...v, freed: v.freed ? new Set(v.freed) : null }])),
  clips: new Map(s.clips),
  freed: new Map([...s.freed].map(([k, v]) => [k, v ? new Set(v) : null])),
  footnotes: new Map(s.footnotes),
  replies: new Map(s.replies),
});

export interface OracleResult {
  problems: string[];
  checked: number;
  /** Review 16, finding 12: the bodies the oracle could not follow, and why it stopped, said out loud. */
  opaque: number;
  /** r18: paragraphs of compared bodies that were not followed (an input the model cannot place, inside them). */
  unknown: number;
  gaveUp?: string;
}

/**
 * Replay the op log on the original and compare the saved file. `fmt` is the package type; `readO` / `readS` read
 * a part's text from the original / the saved package (null when absent).
 */
export async function oracleProblems(log: readonly Op[], fmt: "pptx" | "docx", readO: Read, readS: Read, declared: readonly { part: string; changed?: string[] }[] = []): Promise<OracleResult> {
  const word = fmt === "docx";
  const DOC = "word/document.xml";
  const origCache = new Map<string, XmlIndex | null>();
  const orig = async (part: string) => {
    if (!origCache.has(part)) {
      const t = await readO(part);
      origCache.set(part, t === null ? null : indexXml(t));
    }
    return origCache.get(part)!;
  };
  let state: State = { bodies: new Map(), created: new Map(), clips: new Map(), freed: new Map(), footnotes: new Map(), replies: new Map() };
  const partOf = (t: string) => (word ? t : t.slice(0, t.lastIndexOf("#")));
  const shapeOf = (t: string) => t.slice(t.lastIndexOf("#") + 1);
  /** The body of target `t` now: the state's, or read from where its part comes from. */
  const bodyOf = async (t: string, st: State): Promise<Body | "opaque" | null> => {
    const have = st.bodies.get(t);
    if (have) return have;
    if (word) {
      const i = await orig(DOC);
      return i ? docxBody(i) : null;
    }
    const part = partOf(t), id = shapeOf(t), c = st.created.get(part);
    if (c?.kind === "add") return [{ chars: [], end: canon(new Map()), pPr: "" }];
    const from = c ? c.src : part;
    if (!from) return "opaque";
    if (c?.opaque) return "opaque";
    const i = await orig(from);
    // A shape that is not a p:sp or a table cell (a picture) or is not there: not modelled.
    if (!i || !pptxTarget(i, id)) return "opaque";
    return pptxBody(i, pptxTxBody(i, id));
  };
  /** Copy every body of part `from` (the state's) under part `to`. */
  const copyBodies = (bodies: Map<string, Body | "opaque">, from: string, to: string, into: Map<string, Body | "opaque">) => {
    for (const [k, v] of bodies) if (partOf(k) === from) into.set(`${to}#${shapeOf(k)}`, v === "opaque" ? v : clone(v));
  };
  const resolve = (part: string, st: State): { src: string | null; opaque: boolean; freed: Set<string> | null } => {
    const c = st.created.get(part);
    if (!c) {
      const f = st.freed.has(part) ? st.freed.get(part)! : new Set<string>();
      return { src: part, opaque: f === null, freed: f ? new Set(f) : null };
    }
    if (c.kind === "add") return { src: null, opaque: true, freed: null };
    return { src: c.src, opaque: c.opaque || c.freed === null, freed: c.freed ? new Set(c.freed) : null };
  };

  const groups: { before: State; after: State }[] = [];
  let undone: { before: State; after: State }[] = [];
  const fill = (d: number) => {
    while (groups.length < d) groups.push({ before: cloneState(state), after: cloneState(state) });
  };
  let author: string | null = null;
  const ctx: Ctx = { word, styles: word ? readStyles(await readO("word/styles.xml")) : readStyles(null), track: false };
  let gaveUp: string | undefined;
  for (const op of log) {
    if (op.k === "giveup") {
      gaveUp = op.why;
      break;
    }
    if (op.k === "undo" || op.k === "redo") {
      const d = op.d ?? (op.k === "undo" ? groups.length - 1 : groups.length + 1);
      if (op.k === "undo") {
        fill(d + 1);
        while (groups.length > d) {
          const g = groups.pop()!;
          undone.push(g);
          state = cloneState(g.before);
        }
      } else {
        while (groups.length < d) {
          const g = undone.pop() ?? { before: cloneState(state), after: cloneState(state) };
          groups.push(g);
          state = cloneState(g.after);
        }
      }
      continue;
    }
    if (op.k === "track") {
      ctx.track = op.on !== false;
      if (ctx.track) author = op.author;
      continue;
    }
    if (op.k === "insert-picture") continue; // checked on the added media parts (check.ts)
    if (op.k === "copy-slide") {
      // A copy changes nothing (no history step): the clip keeps the slide as it is now.
      const r = resolve(op.part, state);
      const bodies = new Map<string, Body | "opaque">();
      copyBodies(state.bodies, op.part, "\u0000clip", bodies);
      state.clips.set(op.clip, { src: r.src, bodies, opaque: r.opaque, freed: r.freed });
      continue;
    }
    // A new step (or the same one, for typing the editor merged into it).
    const d = op.d ?? groups.length + 1;
    fill(d - 1);
    if (groups.length < d) groups.push({ before: cloneState(state), after: cloneState(state) });
    undone = [];
    const st = state;
    if (op.k === "unk") {
      const b = await bodyOf(op.t, st);
      if (b && b !== "opaque" && op.p >= 0 && op.p < b.length) {
        b[op.p]!.unk = true;
        if (op.split) b.splice(op.p + 1, 0, { ...b[op.p]!, chars: [], unk: true });
        st.bodies.set(op.t, b);
      } else if (b !== null) st.bodies.set(op.t, "opaque");
      // d 0: a mark on the state an undo went back to, with no step left to carry it (input-ops unsure).
      if (d > 0) groups[d - 1]!.after = cloneState(st);
      continue;
    }
    if ((op.k === "replace" || op.k === "split" || op.k === "br" || op.k === "fmt" || op.k === "pfmt") && word && op.t !== DOC) {
      // Another DOCX story (a footnote, a header): not modelled.
    } else if (op.k === "replace" || op.k === "split" || op.k === "br" || op.k === "fmt" || (op.k === "pfmt" && op.t)) {
      const b = await bodyOf(op.t!, st);
      if (b === null) st.bodies.set(op.t!, "opaque");
      else if (b !== "opaque") {
        try {
          apply(b, op, ctx);
          st.bodies.set(op.t!, b);
        } catch {
          st.bodies.set(op.t!, "opaque");
        }
      }
    } else if (op.k === "opaque") {
      if (op.t) st.bodies.set(op.t, "opaque");
      for (const p of op.parts ?? []) {
        const c = st.created.get(p);
        if (c) {
          if (c.freed !== null) {
            if (op.shape) c.freed.add(op.shape);
            else c.freed = null;
          }
        } else {
          const f = st.freed.has(p) ? st.freed.get(p)! : new Set<string>();
          if (f !== null && op.shape) f.add(op.shape);
          st.freed.set(p, op.shape && f !== null ? f : null);
        }
      }
    } else if (op.k === "footnote") st.footnotes.set(op.id, op.text);
    else if (op.k === "reply") st.replies.set(op.text, op.parent);
    else if (op.k === "dup") {
      const r = resolve(op.from, st);
      st.created.set(op.to, { kind: "dup", src: r.src, opaque: r.opaque, freed: r.freed });
      copyBodies(st.bodies, op.from, op.to, st.bodies);
    } else if (op.k === "paste-slide") {
      const c = op.clip ? st.clips.get(op.clip) : undefined;
      st.created.set(op.to, { kind: "paste", src: c?.src ?? null, opaque: !c || c.opaque, freed: c?.freed ? new Set(c.freed) : null });
      if (c) copyBodies(c.bodies, "\u0000clip", op.to, st.bodies);
    } else if (op.k === "add-slide") st.created.set(op.to, { kind: "add", src: op.layout, opaque: false, freed: new Set() });
    if (d > 0) groups[d - 1]!.after = cloneState(st);
  }

  // ---------- compare ----------
  const problems: string[] = [];
  let checked = 0, unknown = 0;
  if (gaveUp) return { problems: [], checked: 0, opaque: 0, unknown: 0, gaveUp };
  const savedCache = new Map<string, XmlIndex | null>();
  const saved = async (part: string) => {
    if (!savedCache.has(part)) {
      const t = await readS(part);
      try {
        savedCache.set(part, t === null ? null : indexXml(t));
      } catch {
        savedCache.set(part, null);
      }
    }
    return savedCache.get(part)!;
  };
  const compare = (where: string, want: Body, got: Body) => {
    checked++;
    if (want.length !== got.length) return void problems.push(`${where}: ${got.length} paragraphs, the operations leave ${want.length}`);
    for (let k = 0; k < want.length; k++) {
      const W = want[k]!, G = got[k]!;
      if (W.unk) {
        unknown++;
        continue;
      }
      const w = W.chars.filter((c) => !c.z), g = G.chars.filter((c) => !c.z);
      const wt = w.map((c) => c.ch).join(""), gt = g.map((c) => c.ch).join("");
      if (wt !== gt) {
        // Where they first differ, with some text around it.
        let at = 0;
        while (at < wt.length && at < gt.length && wt[at] === gt[at]) at++;
        const cut = (t: string) => (at > 20 ? "…" : "") + t.slice(Math.max(0, at - 20), at + 20);
        return void problems.push(`${where}: paragraph ${k} says "${cut(gt)}", the operations leave "${cut(wt)}"`);
      }
      // Review 16, finding 3: the breaks (line, column, page) the paragraph holds, in order.
      const wz = W.chars.filter((c) => c.z).map((c) => JSON.stringify(c.ch)).join(""), gz = G.chars.filter((c) => c.z).map((c) => JSON.stringify(c.ch)).join("");
      if (wz !== gz) return void problems.push(`${where}: paragraph ${k} holds the breaks ${gz || "(none)"}, the operations leave ${wz || "(none)"}`);
      // Review 16, finding 5: a kept or split paragraph keeps its paragraph properties (unless a paragraph format went there).
      if (W.pPr !== undefined && W.pPr !== ANY && G.pPr !== undefined && W.pPr !== G.pPr) return void problems.push(`${where}: paragraph ${k} has the paragraph properties ${G.pPr.slice(0, 160) || "(none)"}, the operations leave ${W.pPr.slice(0, 160) || "(none)"}`);
      // An empty paragraph (Enter at a paragraph's end) may take its end mark from the format it carries (pptx-editor
      // splitParagraph writes the run's a:rPr there as a:endParaRPr).
      if (!word && W.end !== G.end && !(!plen(W) && W.carry?.includes(G.end)) && !W.endOk?.includes(G.end)) return void problems.push(`${where}: paragraph ${k}'s end mark has the run properties ${G.end.slice(0, 200)}, the operations leave ${W.end.slice(0, 200)}`);
      for (let i = 0; i < w.length; i++) {
        const ok = w[i]!.ok, c = w[i]!, d = g[i]!;
        // Review 16, finding 4: what was typed with Track Changes on is a tracked insertion, a format a tracked change.
        if (c.ins && !d.ins) return void problems.push(`${where}: paragraph ${k}, "${c.ch}" (character ${i}) was typed with Track Changes on, but it is not a tracked insertion`);
        if (c.rc && !d.rc) return void problems.push(`${where}: paragraph ${k}, "${c.ch}" (character ${i}) was formatted with Track Changes on, but it has no tracked format change`);
        if (!c.ins && d.ins && !c.f) return void problems.push(`${where}: paragraph ${k}, "${c.ch}" (character ${i}) is marked as a tracked insertion nobody made`);
        if (c.atom && !c.made) continue;
        if (ok.includes(ANY) || d.ok.includes(ANY)) continue;
        if (!ok.includes(d.ok[0]!)) return void problems.push(`${where}: paragraph ${k}, "${c.ch}" (character ${i}) has run properties ${d.ok[0]!.slice(0, 300)}, the operations give ${ok.map((x) => x.slice(0, 300)).join(" or ")}`);
      }
    }
  };
  if (author !== null && word) {
    const s = await readS(DOC), o = (await readO(DOC)) ?? "";
    const was = new Set([...o.matchAll(/<w:(?:ins|del|rPrChange|pPrChange)\b[^>]*\sw:id="([^"]*)"/g)].map((m) => m[1]));
    for (const m of (s ?? "").matchAll(/<w:(ins|del|rPrChange|pPrChange)\b([^>]*)>/g)) {
      const id = /\sw:id="([^"]*)"/.exec(m[2]!)?.[1], who = /\sw:author="([^"]*)"/.exec(m[2]!)?.[1];
      if (id !== undefined && !was.has(id) && who !== undefined && unescape(who) !== author) {
        problems.push(`${DOC}: a new tracked change (w:${m[1]} ${id}) is by "${unescape(who)}", the changes were tracked as "${author}"`);
        break;
      }
    }
  }
  if (word) problems.push(...(await notesProblems(state, saved)));
  for (const [t, b] of state.bodies) {
    if (b === "opaque") continue;
    if (word) {
      const i = await saved(DOC);
      const g = i ? docxBody(i) : null;
      if (g) compare(DOC, b, g);
      continue;
    }
    const part = partOf(t), i = await saved(part);
    if (!i) continue;
    const tb = pptxTxBody(i, shapeOf(t));
    if (!tb && !b.some((p) => p.chars.length)) continue;
    compare(`${part} shape ${shapeOf(t)}`, b, pptxBody(i, tb));
  }
  if (!word) for (const [part, c] of state.created) problems.push(...(await createdProblems(part, c, state, orig, saved, (t, b, g) => compare(t, b, g))));
  // The declaration agrees with the ops: a PPTX `fmt@<ranges>` (positions in the saved body) covers only
  // characters a format op went to, or new ones; a range over other characters frees what nobody formatted.
  if (!word)
    for (const ed of declared)
      for (const k of ed.changed ?? []) {
        const m = /^(?:shape:([^/]+)\/)?fmt@(.+)$/.exec(k);
        if (!m) continue;
        const ts = [...state.bodies.keys()].filter((t) => partOf(t) === ed.part && (m[1] === undefined || shapeOf(t) === m[1]));
        if (ts.length !== 1) continue;
        const b = state.bodies.get(ts[0]!)!;
        if (b === "opaque") continue;
        for (const r of m[2]!.split(";")) {
          const q = /^(\d+)\.(\d+)-(\d+)\.(\d+)$/.exec(r);
          if (!q) continue;
          const [sp, so, ep, eo] = [Number(q[1]), Number(q[2]), Number(q[3]), Number(q[4])];
          let bad = -1;
          for (let p = sp; p <= ep && p < b.length && bad < 0; p++) {
            const cs = b[p]!.chars, from = p === sp ? so : 0, to = p === ep ? Math.min(eo, cs.length) : cs.length;
            for (let i = from; i < to; i++) if (!cs[i]!.f && !cs[i]!.ok.includes(ANY)) bad = p;
          }
          if (bad >= 0) {
            problems.push(`${ed.part} shape ${shapeOf(ts[0]!)}: the declared format range ${r} covers characters of paragraph ${bad} that no format operation went to`);
            break;
          }
        }
      }
  const opaque = [...state.bodies.values()].filter((b) => b === "opaque").length;
  return { problems, checked, opaque, unknown, ...(gaveUp ? { gaveUp } : {}) };
}

/** Top-level shapes of a slide's p:spTree: id -> element. */
function topShapes(idx: XmlIndex): Map<string, XmlElementSpan> {
  const out = new Map<string, XmlElementSpan>();
  const tree = idx.elements.find((e) => e.name === "p:spTree");
  if (!tree) return out;
  for (const sh of idx.children(tree)) {
    const nv = idx.children(sh).find((c) => /^p:nv\w+Pr$/.test(c.name));
    const c = nv && idx.children(nv).find((x) => x.name === "p:cNvPr");
    if (c) out.set(c.attributes.id ?? "", sh);
  }
  return out;
}
/** A shape's XML without its text body. */
function outsideText(idx: XmlIndex, sh: XmlElementSpan): string {
  const tb = idx.children(sh).find((c) => c.name === "p:txBody");
  const x = tb ? idx.text.slice(sh.start, tb.start) + idx.text.slice(tb.end, sh.end) : idx.text.slice(sh.start, sh.end);
  return squeeze(x);
}
const phOf = (idx: XmlIndex, sh: XmlElementSpan) => {
  for (let k = sh.index + 1; k < idx.elements.length && idx.elements[k]!.start < sh.end; k++) if (idx.elements[k]!.name === "p:ph") return `${idx.elements[k]!.attributes.type ?? "body"}/${idx.elements[k]!.attributes.idx ?? "0"}`;
  return null;
};

async function createdProblems(part: string, c: Created, st: State, orig: (p: string) => Promise<XmlIndex | null>, saved: (p: string) => Promise<XmlIndex | null>, compare: (where: string, want: Body, got: Body) => void): Promise<string[]> {
  const out: string[] = [];
  const s = await saved(part);
  if (!s || c.opaque || !c.src) return out;
  const now = topShapes(s);
  const sld = s.elements.find((e) => e.name === "p:sld");
  const rels = async (r: (p: string) => Promise<XmlIndex | null>, x: string) => {
    const i = await r(x.replace(/([^/]+)$/, "_rels/$1.rels"));
    const l = i?.elements.find((e) => /\/slideLayout$/.test(e.attributes.Type ?? ""));
    return l?.attributes.Target ?? null;
  };
  if (c.kind === "add") {
    // Add Slide: the layout's placeholders (not date, footer, slide number), each once, each inheriting everything.
    const lay = await orig(c.src);
    if (!lay) return out;
    const want = [...topShapes(lay).values()].map((sh) => phOf(lay, sh)).filter((p): p is string => !!p && !/^(dt|ftr|sldNum)\//.test(p)).sort();
    const got = [...now.values()].map((sh) => phOf(s, sh) ?? "(not a placeholder)").sort();
    if (c.freed !== null && JSON.stringify(got) !== JSON.stringify(want)) out.push(`${part} (Add Slide): placeholders ${got.join(" ")}, the layout ${c.src} has ${want.join(" ")}`);
    // Review 16, finding 6: nothing on the slide that the layout does not give: no background, not hidden.
    if (c.freed !== null && (sld?.attributes.show === "0" || s.elements.some((e) => e.name === "p:bg"))) out.push(`${part} (Add Slide): the new slide is hidden or has its own background`);
    for (const [id, sh] of now) {
      const ph = phOf(s, sh);
      if (!ph || ![...want].some((w) => w.split("/")[0] === ph.split("/")[0])) out.push(`${part} (Add Slide): shape ${id} is not a placeholder of ${c.src}`);
      if (c.freed !== null && c.freed.has(id)) continue;
      if (c.freed === null) continue;
      const spPr = s.children(sh).find((x) => x.name === "p:spPr");
      if (spPr && s.children(spPr).length) out.push(`${part} (Add Slide): placeholder ${id} has its own geometry or look (p:spPr), which no operation set`);
      const nv = s.elements.find((e) => e.name === "p:cNvPr" && e.start > sh.start && e.end < sh.end);
      if (nv && Object.keys(nv.attributes).some((k) => k !== "id" && k !== "name")) out.push(`${part} (Add Slide): placeholder ${id} has properties of its own (${Object.keys(nv.attributes).join(", ")})`);
      const tb = s.children(sh).find((x) => x.name === "p:txBody");
      for (const k of tb ? s.children(tb).filter((x) => x.name === "a:bodyPr" || x.name === "a:lstStyle") : [])
        if (Object.keys(k.attributes).length || s.children(k).length) out.push(`${part} (Add Slide): placeholder ${id} has its own ${k.name}, which no operation set`);
      if (!st.bodies.has(`${part}#${id}`)) {
        const tb = s.children(sh).find((x) => x.name === "p:txBody");
        if (tb && pptxBody(s, tb).some((p) => p.chars.length)) out.push(`${part} (Add Slide): placeholder ${id} holds text nobody typed`);
      }
    }
    return out;
  }
  const o = await orig(c.src);
  if (!o) return out;
  const was = topShapes(o);
  const label = `${part} (${c.kind === "dup" ? "Duplicate Slide" : "pasted slide"} of ${c.src})`;
  // Review 16, finding 6: the slide around its shapes (background, hidden, transition) and its layout are the source's.
  const around = (i: XmlIndex) => {
    const tree = i.elements.find((e) => e.name === "p:spTree");
    const t = tree ? i.text.slice(0, tree.start) + i.text.slice(tree.end) : i.text;
    return squeeze(t.replace(/<\?xml[^>]*>/, "").replace(/\s[\w-]*:?id="rId\d+"/g, ""));
  };
  if (c.freed !== null && around(s) !== around(o)) out.push(`${label}: the slide around its shapes (background, visibility, transition) is not the source's`);
  const [ls, lo] = [await rels(saved, part), await rels(orig, c.src)];
  if (ls && lo && ls !== lo) out.push(`${label}: its layout is ${ls}, the source's is ${lo}`);
  if (c.freed !== null) {
    for (const id of now.keys()) if (!was.has(id) && !c.freed.has(id)) out.push(`${label}: shape ${id} is not on the source slide`);
    for (const id of was.keys()) if (!now.has(id) && !c.freed.has(id)) out.push(`${label}: shape ${id} of the source slide is missing`);
  }
  for (const [id, sh] of now) {
    const w = was.get(id);
    if (!w) continue;
    if (c.freed !== null && !c.freed.has(id) && outsideText(s, sh) !== outsideText(o, w)) out.push(`${label}: shape ${id} is not the source's shape outside its text`);
    const frame = (i: XmlIndex, x: XmlElementSpan) => {
      const tb = i.children(x).find((k) => k.name === "p:txBody");
      return tb ? i.children(tb).filter((k) => k.name !== "a:p").map((k) => squeeze(i.text.slice(k.start, k.end))).join("") : "";
    };
    if (c.freed !== null && !c.freed.has(id) && frame(s, sh) !== frame(o, w)) out.push(`${label}: shape ${id}'s text frame (a:bodyPr, a:lstStyle) is not the source's`);
    const t = `${part}#${id}`;
    if (st.bodies.has(t)) continue;
    // Text no op touched since the copy: the source's text when it was copied (the original's, as no op had changed it).
    const tb = s.children(sh).find((x) => x.name === "p:txBody"), tw = o.children(w).find((x) => x.name === "p:txBody");
    if (tb || tw) compare(`${label} shape ${id}`, pptxBody(o, tw ?? null), pptxBody(s, tb ?? null));
  }
  return out;
}

/** DOCX footnotes the user wrote hold that text, in one paragraph; a reply's parent (commentsExtended) is the comment replied to, and the reply is open. */
async function notesProblems(st: State, saved: (p: string) => Promise<XmlIndex | null>): Promise<string[]> {
  const out: string[] = [];
  const text = (idx: XmlIndex, el: XmlElementSpan) => idx.elements.filter((e) => e.name === "w:t" && !e.selfClosing && e.start > el.start && e.end < el.end).map((e) => unescape(idx.text.slice(e.contentStart, e.contentEnd))).join("");
  if (st.footnotes.size) {
    const f = await saved("word/footnotes.xml");
    for (const [id, want] of st.footnotes) {
      const fn = f?.elements.find((e) => e.name === "w:footnote" && e.attributes["w:id"] === id);
      if (!f || !fn) {
        out.push(`word/footnotes.xml: no footnote ${id}, which the user wrote`);
        continue;
      }
      const ps = f.children(fn).filter((e) => e.name === "w:p");
      const got = text(f, fn);
      if (got.trim() !== want.trim() || ps.length !== 1) out.push(`word/footnotes.xml: footnote ${id} says ${JSON.stringify(got.slice(0, 60))} in ${ps.length} paragraphs, the user wrote ${JSON.stringify(want.slice(0, 60))}`);
    }
  }
  if (st.replies.size) {
    const c = await saved("word/comments.xml"), x = await saved("word/commentsExtended.xml");
    if (c && x) {
      const paraId = (id: string) => {
        const cm = c.elements.find((e) => e.name === "w:comment" && e.attributes["w:id"] === id);
        const ps = cm ? c.children(cm).filter((e) => e.name === "w:p") : [];
        return ps[ps.length - 1]?.attributes["w14:paraId"];
      };
      const textOf = (cm: XmlElementSpan) => text(c, cm).trim();
      for (const [said, parent] of st.replies) {
        const cm = c.elements.find((e) => e.name === "w:comment" && e.attributes["w:id"] !== parent && textOf(e) === said.trim());
        const id = cm?.attributes["w:id"];
        if (!id) {
          out.push(`word/comments.xml: no reply saying ${JSON.stringify(said.slice(0, 40))}, which the user wrote`);
          continue;
        }
        const me = paraId(id), up = paraId(parent);
        if (!me || !up) continue;
        const ex = x.elements.find((e) => /(^|:)commentEx$/.test(e.name) && Object.entries(e.attributes).some(([k, v]) => /(^|:)paraId$/.test(k) && v === me));
        const pp = ex && Object.entries(ex.attributes).find(([k]) => /(^|:)paraIdParent$/.test(k))?.[1];
        const done = ex && Object.entries(ex.attributes).find(([k]) => /(^|:)done$/.test(k))?.[1];
        if (pp !== up || done === "1") out.push(`word/commentsExtended.xml: the reply ${id} ${pp !== up ? `has the parent ${pp ?? "(none)"}, not comment ${parent}'s ${up}` : "is marked done"}`);
      }
    }
  }
  return out;
}
