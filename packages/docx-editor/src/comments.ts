/**
 * Comments (f3): the range markers in the story (w:commentRangeStart/End and the
 * w:commentReference run) and the comment parts: word/comments.xml (w:comment, its
 * text) and word/commentsExtended.xml (w15:commentEx: reply parent and resolved).
 * Pure functions on source text; the editor keeps the parts (aux-parts.ts).
 */
import { indexXml, type XmlElementSpan } from "@ooxml-editor/opc-patch";
import { EditRefused, parsePara, type Para } from "./para.js";
import { cutAt } from "./track.js";
import { escapeXmlAttr, escapeXmlText } from "./xml-text.js";

export const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
export const W14 = "http://schemas.microsoft.com/office/word/2010/wordml";
export const W15 = "http://schemas.microsoft.com/office/word/2012/wordml";
const MC = "http://schemas.openxmlformats.org/markup-compatibility/2006";

export const NEW_COMMENTS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<w:comments xmlns:w="${W}" xmlns:w14="${W14}" xmlns:mc="${MC}" mc:Ignorable="w14"></w:comments>`;
export const NEW_COMMENTS_EX = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<w15:commentsEx xmlns:w15="${W15}" xmlns:mc="${MC}" mc:Ignorable="w15"></w15:commentsEx>`;

/** Put `xml` into the paragraph at visible offset o: after the run that ends there ("end") or before the one that starts there ("start"). */
export function insertAt(para: Para, o: number, xml: string, side: "start" | "end"): string {
  const p = cutAt(para, o);
  const left = [...p.segs].reverse().find((s) => s.off + s.len === o);
  const right = p.segs.find((s) => s.off === o);
  const top = (s: { run: XmlElementSpan; wrappers: XmlElementSpan[] }) => s.wrappers.find((w) => w.name === "w:ins" || w.name === "w:del") ?? s.run;
  const at = side === "end" ? (left ? top(left).end : right ? top(right).start : -1) : right ? top(right).start : left ? top(left).end : -1;
  if (at >= 0) return p.src.slice(0, at) + xml + p.src.slice(at);
  if (p.p.selfClosing) return p.src.replace(/\s*\/>$/, ">") + xml + "</w:p>";
  const pos = p.pPr ? p.pPr.end : p.p.contentStart;
  return p.src.slice(0, pos) + xml + p.src.slice(pos);
}

export const rangeStart = (id: string) => `<w:commentRangeStart w:id="${id}"/>`;
export const rangeEnd = (id: string, refStyle: boolean) => `<w:commentRangeEnd w:id="${id}"/><w:r>${refStyle ? '<w:rPr><w:rStyle w:val="CommentReference"/></w:rPr>' : ""}<w:commentReference w:id="${id}"/></w:r>`;

/** The story paragraphs' sources with comment `id`'s markers (and its reference run) removed. */
export function dropMarkers(src: string, ids: ReadonlySet<string>): string {
  const idx = indexXml(src);
  const cut: [number, number][] = [];
  for (const e of idx.elements) {
    if (!/^w:comment(RangeStart|RangeEnd|Reference)$/.test(e.name) || !ids.has(e.attributes["w:id"] ?? "")) continue;
    const run = idx.elements[e.parent];
    // The reference run goes when the reference is all it holds.
    if (e.name === "w:commentReference" && run?.name === "w:r" && idx.children(run).every((k) => k === e || k.name === "w:rPr")) cut.push([run.start, run.end]);
    else cut.push([e.start, e.end]);
  }
  let out = src;
  for (const [a, b] of cut.sort((x, y) => y[0] - x[0])) out = out.slice(0, a) + out.slice(b);
  return out;
}

/** Comment ids whose range starts in the paragraph source. */
export function idsIn(src: string): string[] {
  return [...src.matchAll(/<w:comment(?:RangeStart|Reference)\b[^>]*\sw:id="([^"]*)"/g)].map((m) => m[1]!);
}

export interface CommentInfo {
  id: string;
  author: string;
  date: string;
  initials: string;
  text: string;
  /** w14:paraId of its last paragraph (the commentsExtended key), if any. */
  paraId: string | null;
  /** The comment this one replies to. */
  parent: string | null;
  done: boolean;
}

const pText = (idx: ReturnType<typeof indexXml>, p: XmlElementSpan) => idx.elements.filter((t) => t.name === "w:t" && t.start > p.start && t.end < p.end).map((t) => idx.text.slice(t.contentStart, t.contentEnd)).join("");
const decode = (s: string) => s.replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, "&");

export function listComments(comments: string | null, ex: string | null): CommentInfo[] {
  if (!comments) return [];
  const idx = indexXml(comments);
  const exIdx = ex ? indexXml(ex) : null;
  const exOf = (pid: string | null) => (pid && exIdx ? exIdx.elements.find((e) => /commentEx$/.test(e.name) && Object.entries(e.attributes).some(([k, v]) => /:paraId$/.test(k) && v === pid)) : undefined);
  const attr = (e: XmlElementSpan | undefined, local: string) => (e ? Object.entries(e.attributes).find(([k]) => k.endsWith(`:${local}`))?.[1] : undefined);
  const list = idx.elements.filter((e) => e.name === "w:comment").map((c) => {
    const ps = idx.children(c).filter((k) => k.name === "w:p");
    const last = ps[ps.length - 1];
    const paraId = last ? (attr(last, "paraId") ?? null) : null;
    const x = exOf(paraId);
    return { c, info: { id: c.attributes["w:id"] ?? "", author: decode(c.attributes["w:author"] ?? ""), date: c.attributes["w:date"] ?? "", initials: decode(c.attributes["w:initials"] ?? ""), text: decode(ps.map((p) => pText(idx, p)).join("\n")), paraId, parent: attr(x, "paraIdParent") ?? null, done: attr(x, "done") === "1" } };
  });
  // paraIdParent names the parent's paragraph id; give the parent's comment id.
  for (const { info } of list) if (info.parent) info.parent = list.find((o) => o.info.paraId === info.parent)?.info.id ?? null;
  return list.map((l) => l.info);
}

/** One w:comment element. */
export function commentXml(o: { id: string; author: string; initials: string; date: string; text: string; paraId: string | null; styles: { text: boolean; ref: boolean } }): string {
  const lines = o.text.replace(/\r\n?/g, "\n").split("\n");
  const ps = lines.map((line, k) => {
    const pid = k === lines.length - 1 && o.paraId ? ` w14:paraId="${o.paraId}" w14:textId="77777777"` : "";
    const pPr = o.styles.text ? '<w:pPr><w:pStyle w:val="CommentText"/></w:pPr>' : "";
    const ref = k === 0 ? `<w:r>${o.styles.ref ? '<w:rPr><w:rStyle w:val="CommentReference"/></w:rPr>' : ""}<w:annotationRef/></w:r>` : "";
    const t = line ? `<w:r><w:t xml:space="preserve">${escapeXmlText(line)}</w:t></w:r>` : "";
    return `<w:p${pid}>${pPr}${ref}${t}</w:p>`;
  });
  return `<w:comment w:id="${o.id}" w:author="${escapeXmlAttr(o.author)}" w:date="${o.date}" w:initials="${escapeXmlAttr(o.initials)}">${ps.join("")}</w:comment>`;
}

/** Append an element at the end of the part's root. */
export function appendChild(part: string, xml: string): string {
  const idx = indexXml(part);
  const root = idx.elements[0]!;
  if (root.selfClosing) return part.slice(0, root.start) + part.slice(root.start, root.end).replace(/\s*\/>$/, ">") + xml + `</${root.name}>` + part.slice(root.end);
  return part.slice(0, root.contentEnd) + xml + part.slice(root.contentEnd);
}

/** Replace (or with "" remove) the w:comment with this id. */
export function replaceComment(part: string, id: string, xml: string): string {
  const idx = indexXml(part);
  const c = idx.elements.find((e) => e.name === "w:comment" && e.attributes["w:id"] === id);
  if (!c) throw new EditRefused(`no comment ${id}`);
  return part.slice(0, c.start) + xml + part.slice(c.end);
}

/** A comment's text replaced: its start tag, its first paragraph's start tag and properties, and its reference mark stay. */
export function withText(part: string, id: string, text: string): string {
  const idx = indexXml(part);
  const c = idx.elements.find((e) => e.name === "w:comment" && e.attributes["w:id"] === id);
  if (!c) throw new EditRefused(`no comment ${id}`);
  const ps = idx.children(c).filter((k) => k.name === "w:p");
  const first = ps[0], last = ps[ps.length - 1];
  const lines = text.replace(/\r\n?/g, "\n").split("\n");
  const pOpen = (p: XmlElementSpan | undefined) => (p ? part.slice(p.start, p.selfClosing ? p.end : p.contentStart).replace(/\s*\/>$/, ">") : "<w:p>");
  const kids = (p: XmlElementSpan | undefined) => (p && !p.selfClosing ? idx.children(p) : []);
  const pPr = kids(first).find((k) => k.name === "w:pPr");
  const ref = kids(first).find((k) => k.name === "w:r" && idx.children(k).some((x) => x.name === "w:annotationRef"));
  const keep = (pPr ? part.slice(pPr.start, pPr.end) : "") + (ref ? part.slice(ref.start, ref.end) : "");
  const run = (line: string) => (line ? `<w:r><w:t xml:space="preserve">${escapeXmlText(line)}</w:t></w:r>` : "");
  // The last paragraph keeps its start tag (its w14:paraId is the commentsExtended key).
  const body = lines.map((line, k) => {
    const open = k === lines.length - 1 ? pOpen(last) : k === 0 ? pOpen(first).replace(/\s+[\w.-]+:(paraId|textId)="[^"]*"/g, "") : "<w:p>";
    return `${open}${k === 0 ? keep : pPr ? part.slice(pPr.start, pPr.end) : ""}${run(line)}</w:p>`;
  });
  return part.slice(0, c.contentStart) + body.join("") + part.slice(c.contentEnd);
}

/** commentsExtended: set (or add) the entry for paraId. */
export function setCommentEx(ex: string, paraId: string, o: { parent?: string | null; done?: boolean }): { text: string; key: string } {
  const idx = indexXml(ex);
  const e = idx.elements.find((x) => /commentEx$/.test(x.name) && Object.entries(x.attributes).some(([k, v]) => /:paraId$/.test(k) && v === paraId));
  const root = idx.elements[0]!;
  const p = root.name.includes(":") ? root.name.slice(0, root.name.indexOf(":") + 1) : "";
  if (e) {
    let tag = ex.slice(e.start, e.selfClosing ? e.end : e.contentStart);
    if (o.done !== undefined) tag = /:done=/.test(tag) ? tag.replace(/(\s[\w.-]+:done=")[^"]*"/, `$1${o.done ? 1 : 0}"`) : tag.replace(/\s*(\/?>)$/, ` ${p}done="${o.done ? 1 : 0}"$1`);
    return { text: ex.slice(0, e.start) + tag + ex.slice(e.selfClosing ? e.end : e.contentStart), key: `commentEx:${paraId}` };
  }
  const el = `<${p}commentEx ${p}paraId="${paraId}"${o.parent ? ` ${p}paraIdParent="${o.parent}"` : ""} ${p}done="${o.done ? 1 : 0}"/>`;
  return { text: appendChild(ex, el), key: `commentEx:${paraId}` };
}

export function removeCommentEx(ex: string, paraIds: ReadonlySet<string>): string {
  const idx = indexXml(ex);
  const cut = idx.elements.filter((x) => /commentEx$/.test(x.name) && Object.entries(x.attributes).some(([k, v]) => /:paraId$/.test(k) && paraIds.has(v)));
  let out = ex;
  for (const e of cut.reverse()) out = out.slice(0, e.start) + out.slice(e.end);
  return out;
}

/** A paragraph id (8 hex digits below 80000000) not used in any of the texts. */
export function freshParaId(seed: number, ...texts: string[]): string {
  const used = new Set(texts.flatMap((t) => [...t.matchAll(/:paraId="([0-9A-Fa-f]{8})"/g)].map((m) => m[1]!.toUpperCase())));
  for (let n = (0x10c00000 + seed * 7919) % 0x7fffffff; ; n = (n + 1) % 0x7fffffff) {
    const id = n.toString(16).toUpperCase().padStart(8, "0");
    if (n > 0 && !used.has(id)) return id;
  }
}

export { parsePara };
