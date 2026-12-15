/**
 * Cell notes (Excel's "comments": the comments part, its VML shapes and the sheet's
 * <legacyDrawing>). Add, edit, delete. A sheet with no notes gets a new comments part,
 * a new VML part, two relationships, content types and a <legacyDrawing>; a sheet with
 * notes gets a <comment> and a VML shape appended (an existing note's shape is the
 * template, so the VML keeps the names its writer used). Threaded comments (Excel 365)
 * are refused: their parts and ids are not written here.
 */
import type { OpcPackage, TextEdit, XmlElementSpan, XmlIndex } from "@ooxml-editor/opc-patch";
import { escapeAttr, escapeText, local, parseA1 } from "./a1.js";
import { insertAt } from "./layout.js";
import { RefusedEdit } from "./refused.js";
import { partNameIn, readRels, relsPartName, slashed, textOf, type SheetXml, type WorkbookXml } from "./workbook.js";

export interface NotePartEdits {
  edits: TextEdit[];
  declared: string;
  keys?: string[];
  append?: boolean;
}

export interface NotePlan {
  parts: Map<string, NotePartEdits>;
  add: { name: string; text: string }[];
}

export type NoteOp = { kind: "add"; ref: string; text: string; author: string } | { kind: "edit"; ref: string; text: string } | { kind: "delete"; ref: string };

const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const COMMENTS_REL = `${REL}/comments`;
const VML_REL = `${REL}/vmlDrawing`;
const COMMENTS_CT = "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml";
const VML_CT = "application/vnd.openxmlformats-officedocument.vmlDrawing";
const SML = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

const prefixOf = (el: XmlElementSpan) => (el.name.includes(":") ? el.name.slice(0, el.name.indexOf(":") + 1) : "");

function relTarget(from: string, to: string): string {
  const a = slashed(from).split("/").slice(0, -1), b = to.split("/");
  let i = 0;
  while (i < a.length && i < b.length - 1 && a[i] === b[i]) i++;
  return [...a.slice(i).map(() => ".."), ...b.slice(i)].join("/");
}

/** A note's text as CT_Rst: one <t>, space kept when it starts or ends with whitespace. */
function textXml(p: string, s: string): string {
  if (s.length > 32767) throw new RefusedEdit("A note holds at most 32767 characters.");
  if (/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/.test(s)) throw new RefusedEdit("A note cannot hold control characters.");
  return `<${p}text><${p}t${/^\s|\s$/.test(s) ? ' xml:space="preserve"' : ""}>${escapeText(s)}</${p}t></${p}text>`;
}

/** The anchor of a note box: right of the cell, 2 columns wide and 4 rows high (0-based, as VML counts). */
const anchor = (row: number, col: number) => `${col + 1}, 15, ${Math.max(0, row - 1)}, 2, ${col + 3}, 15, ${row + 3}, 4`;

function newVml(idmap: number, shapes: string): string {
  return (
    `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">` +
    `<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="${idmap}"/></o:shapelayout>` +
    `<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>` +
    shapes +
    `</xml>`
  );
}

function newShape(id: string, z: number, row: number, col: number): string {
  return (
    `<v:shape id="${id}" type="#_x0000_t202" style="position:absolute;margin-left:59.25pt;margin-top:1.5pt;width:108pt;height:59.25pt;z-index:${z};visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto">` +
    `<v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/>` +
    `<v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox>` +
    `<x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>${anchor(row, col)}</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>${row - 1}</x:Row><x:Column>${col - 1}</x:Column></x:ClientData></v:shape>`
  );
}

interface Existing {
  commentsPart: string;
  comments: XmlIndex;
  vmlPart: string;
  vml: XmlIndex;
}

async function existing(pkg: OpcPackage, sheet: SheetXml): Promise<Existing | null> {
  const rels = await readRels(pkg, sheet.part);
  if (rels.some((r) => /\/threadedComment$/i.test(r.type))) throw new RefusedEdit("This sheet has threaded comments (Excel 365); notes are not supported on it.");
  const c = rels.find((r) => r.type.endsWith("/comments") && !r.external);
  const root = sheet.index.elements[0]!;
  const ld = sheet.index.children(root).find((k) => local(k.name) === "legacyDrawing");
  if (!c) {
    if (ld) throw new RefusedEdit("This sheet has a legacy drawing (form controls) but no notes; adding notes to it is not supported.");
    return null;
  }
  const ldId = ld && Object.entries(ld.attributes).find(([k]) => k.endsWith(":id"))?.[1];
  const v = ldId ? rels.find((r) => r.id === ldId && r.type.endsWith("/vmlDrawing") && !r.external) : undefined;
  if (!v || !pkg.entries.some((e) => e.name === v.target) || !pkg.entries.some((e) => e.name === c.target)) throw new RefusedEdit("This sheet's notes have no drawing part (VML); changing them is not supported.");
  let vml: XmlIndex;
  try {
    vml = await pkg.indexXml(v.target);
  } catch {
    throw new RefusedEdit("This sheet's note drawing (VML) is not well-formed XML; changing notes is not supported here.");
  }
  return { commentsPart: c.target, comments: await pkg.indexXml(c.target), vmlPart: v.target, vml };
}

const commentEls = (idx: XmlIndex) => idx.elements.filter((e) => local(e.name) === "comment" && local(idx.elements[e.parent]?.name ?? "") === "commentList");

/** The note text of every cell that has one. */
export async function readNotes(pkg: OpcPackage, sheet: SheetXml): Promise<Map<string, string>> {
  const ex = await existing(pkg, sheet).catch(() => null);
  const out = new Map<string, string>();
  if (!ex) return out;
  for (const c of commentEls(ex.comments)) {
    const t = ex.comments.children(c).find((k) => local(k.name) === "text");
    out.set(c.attributes.ref ?? "", t ? textOf(ex.comments, t) : "");
  }
  return out;
}

/** The VML shape of the note on (row, col), 1-based. */
function shapeAt(vml: XmlIndex, row: number, col: number): XmlElementSpan | undefined {
  return vml.elements.find((e) => {
    if (e.name !== "v:shape") return false;
    const cd = vml.children(e).find((k) => local(k.name) === "ClientData" && k.attributes.ObjectType === "Note");
    if (!cd) return false;
    const num = (n: string) => {
      const k = vml.children(cd).find((x) => local(x.name) === n);
      return k ? Number(textOf(vml, k).trim()) : NaN;
    };
    return num("Row") === row - 1 && num("Column") === col - 1;
  });
}

export async function planNote(pkg: OpcPackage, wb: WorkbookXml, sheet: SheetXml, op: NoteOp): Promise<NotePlan> {
  const a = parseA1(op.ref);
  if (!a) throw new RefusedEdit(`bad cell reference ${op.ref}`);
  const ref = op.ref.replace(/\$/g, "").toUpperCase();
  const ex = await existing(pkg, sheet);
  const parts = new Map<string, NotePartEdits>();
  const plan: NotePlan = { parts, add: [] };
  const hit = ex ? commentEls(ex.comments).filter((c) => c.attributes.ref === ref) : [];
  if (op.kind !== "add") {
    if (!ex || !hit.length) throw new RefusedEdit(`${ref} has no note.`);
    if (hit.length > 1) throw new RefusedEdit(`${ref} has two notes in the file; changing them is not supported.`);
    const c = hit[0]!;
    const idx = ex.comments;
    if (op.kind === "edit") {
      const t = idx.children(c).find((k) => local(k.name) === "text");
      if (!t) throw new RefusedEdit(`The note on ${ref} has no text element.`);
      parts.set(ex.commentsPart, { edits: [{ start: t.start, end: t.end, insert: textXml(prefixOf(c), op.text) }], declared: idx.elements[0]!.name, keys: [`comment:${ref}`] });
      return plan;
    }
    const shape = shapeAt(ex.vml, a.row, a.col);
    if (!shape) throw new RefusedEdit(`The drawing of the note on ${ref} was not found; deleting it is not supported.`);
    if (!shape.attributes.id) throw new RefusedEdit(`The note shape on ${ref} has no id; deleting it is not supported.`);
    parts.set(ex.commentsPart, { edits: [{ start: c.start, end: c.end, insert: "" }], declared: idx.elements[0]!.name, keys: [`comment:${ref}`] });
    parts.set(ex.vmlPart, { edits: [{ start: shape.start, end: shape.end, insert: "" }], declared: ex.vml.elements[0]!.name, keys: [`vshape:${shape.attributes.id}`] });
    return plan;
  }
  const author = op.author.trim() || "Author";
  if (hit.length) throw new RefusedEdit(`${ref} already has a note; edit it instead.`);
  if (!op.text.trim()) throw new RefusedEdit("Type the note's text.");
  if (ex) {
    // Append a <comment> (and an <author> when new) and a VML shape cloned from an existing note.
    const idx = ex.comments;
    const root = idx.elements[0]!;
    const p = prefixOf(root);
    const authorsEl = idx.children(root).find((k) => local(k.name) === "authors");
    const list = idx.children(root).find((k) => local(k.name) === "commentList");
    if (!authorsEl || !list || authorsEl.selfClosing) throw new RefusedEdit("This sheet's notes part has no author or comment list; adding a note is not supported.");
    const authors = idx.children(authorsEl).filter((k) => local(k.name) === "author").map((k) => textOf(idx, k));
    let authorId = authors.indexOf(author);
    const edits: TextEdit[] = [];
    const keys = [`comment:${ref}`];
    if (authorId < 0) {
      authorId = authors.length;
      edits.push({ start: authorsEl.contentEnd, end: authorsEl.contentEnd, insert: `<${p}author>${escapeText(author)}</${p}author>` });
      keys.push(`author:${authorId}`);
    }
    const item = `<${p}comment ref="${ref}" authorId="${authorId}">${textXml(p, op.text)}</${p}comment>`;
    if (list.selfClosing) edits.push({ start: list.start, end: list.end, insert: `<${list.name}>${item}</${list.name}>` });
    else edits.push({ start: list.contentEnd, end: list.contentEnd, insert: item });
    parts.set(ex.commentsPart, { edits, declared: root.name, keys, append: false });
    const vml = ex.vml;
    const vroot = vml.elements[0]!;
    const tmpl = vml.elements.find((e) => e.name === "v:shape" && vml.children(e).some((k) => local(k.name) === "ClientData" && k.attributes.ObjectType === "Note"));
    if (!tmpl) throw new RefusedEdit("This sheet's note drawing has no note shape to copy; adding a note is not supported.");
    const ids = vml.elements.map((e) => /^_x0000_s(\d+)$/.exec(e.attributes.id ?? "")?.[1]).filter(Boolean).map(Number);
    const id = `_x0000_s${Math.max(1024, ...ids) + 1}`;
    const z = Math.max(0, ...vml.elements.map((e) => Number(/z-index:\s*(\d+)/.exec(e.attributes.style ?? "")?.[1] ?? 0))) + 1;
    let shape = vml.text.slice(tmpl.start, tmpl.end);
    shape = shape.replace(/^(<v:shape\b[^>]*?\sid=)(["'])[^"']*\2/, `$1"${id}"`);
    shape = shape.replace(/z-index:\s*\d+/, `z-index:${z}`);
    const set = (tag: string, val: string) => {
      const re = new RegExp(`(<x:${tag}>)[\\s\\S]*?(</x:${tag}>)`);
      if (!re.test(shape)) throw new RefusedEdit(`This sheet's note shapes have no x:${tag}; adding a note is not supported.`);
      shape = shape.replace(re, `$1${val}$2`);
    };
    set("Anchor", anchor(a.row, a.col));
    set("Row", String(a.row - 1));
    set("Column", String(a.col - 1));
    // A note copied from a shown note is hidden like a new one in Excel.
    shape = shape.replace(/<x:Visible\s*\/>/, "");
    if (!/visibility:hidden/.test(shape)) shape = shape.replace(/(style=(["']))/, "$1visibility:hidden;");
    parts.set(ex.vmlPart, { edits: [{ start: vroot.contentEnd, end: vroot.contentEnd, insert: shape }], declared: vroot.name, append: true });
    return plan;
  }
  // The first note of the sheet: new parts, relationships, content types, <legacyDrawing>.
  const root = sheet.index.elements[0]!;
  const rPrefix = Object.entries(root.attributes).find(([k, v]) => k.startsWith("xmlns:") && v === REL)?.[0].slice(6);
  if (root.attributes.xmlns !== SML && !Object.values(root.attributes).includes(SML)) throw new RefusedEdit("Notes can be added to Transitional workbooks only (this one is Strict or unusual).");
  // A sheet with no relationships namespace on its root (POI picture.xlsx, 49609) gets it on the new element.
  const rDecl = rPrefix ? "" : ` xmlns:r="${REL}"`;
  const names = new Set(pkg.entries.map((e) => e.name.toLowerCase()));
  let n = 1;
  while (names.has(`xl/comments${n}.xml`)) n++;
  const commentsPart = `xl/comments${n}.xml`;
  let m = 1;
  while (names.has(`xl/drawings/vmldrawing${m}.vml`)) m++;
  const vmlPart = `xl/drawings/vmlDrawing${m}.vml`;
  // An idmap block no other VML part uses (shape ids are idmap * 1024 + k).
  let used = 0;
  for (const e of pkg.entries)
    if (/\.vml$/i.test(e.name)) {
      const t = await pkg.readText(e.name).catch(() => "");
      for (const d of t.matchAll(/<o:idmap\b[^>]*\bdata="([\d,\s]*)"/g)) for (const x of d[1]!.split(/[,\s]+/).filter(Boolean)) used = Math.max(used, Number(x));
    }
  const idmap = used + 1;
  // The sheet's relationships part as the file names it: OPC names are case-insensitive, and so is the
  // harness's L12 since p-xlsx (POI 123233_charts has Sheet1.xml with _rels/sheet1.xml.rels).
  const relsPart = relsPartName(pkg, sheet.part);
  const relsExists = pkg.entries.some((e) => e.name === relsPart);
  const rels = relsExists ? await pkg.indexXml(relsPart) : null;
  const ids = new Set(rels ? rels.elements.map((e) => e.attributes.Id).filter(Boolean) : []);
  const next = () => {
    let k = 1;
    while (ids.has(`rId${k}`)) k++;
    ids.add(`rId${k}`);
    return `rId${k}`;
  };
  const vRid = next(), cRid = next();
  const relXml = (p: string) => `<${p}Relationship Id="${vRid}" Type="${VML_REL}" Target="${escapeAttr(relTarget(sheet.part, vmlPart))}"/><${p}Relationship Id="${cRid}" Type="${COMMENTS_REL}" Target="${escapeAttr(relTarget(sheet.part, commentsPart))}"/>`;
  if (rels) {
    const rr = rels.elements[0]!;
    if (rr.selfClosing) throw new RefusedEdit("This sheet's relationships part is empty and self-closing; adding the first note is not supported.");
    parts.set(relsPart, { edits: [{ start: rr.contentEnd, end: rr.contentEnd, insert: relXml(prefixOf(rr)) }], declared: rr.name, keys: [`rel:${vRid}`, `rel:${cRid}`], append: true });
  } else plan.add.push({ name: relsPart, text: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${relXml("")}</Relationships>` });
  const ctName = partNameIn(pkg, "[Content_Types].xml") ?? "[Content_Types].xml";
  const ct = await pkg.indexXml(ctName);
  const ctRoot = ct.elements[0]!;
  const cp = prefixOf(ctRoot);
  const ctEdits: TextEdit[] = [];
  const ctKeys = [`override:/${commentsPart}`];
  const kids = ct.children(ctRoot);
  if (!kids.some((k) => local(k.name) === "Default" && (k.attributes.Extension ?? "").toLowerCase() === "vml")) {
    const lastDefault = [...kids].reverse().find((k) => local(k.name) === "Default");
    const at = lastDefault ? lastDefault.end : ctRoot.contentStart;
    ctEdits.push({ start: at, end: at, insert: `<${cp}Default Extension="vml" ContentType="${VML_CT}"/>` });
    ctKeys.push("default:vml");
  }
  ctEdits.push({ start: ctRoot.contentEnd, end: ctRoot.contentEnd, insert: `<${cp}Override PartName="/${commentsPart}" ContentType="${COMMENTS_CT}"/>` });
  // A package that gives each .rels its own Override (no Default for "rels") gets one for the new .rels.
  if (!relsExists && !kids.some((k) => local(k.name) === "Default" && (k.attributes.Extension ?? "").toLowerCase() === "rels")) {
    ctEdits.push({ start: ctRoot.contentEnd, end: ctRoot.contentEnd, insert: `<${cp}Override PartName="/${relsPart}" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` });
    ctKeys.push(`override:/${relsPart}`);
  }
  parts.set(ctName, { edits: ctEdits, declared: ctRoot.name, keys: ctKeys, append: ctEdits.every((e) => e.start === ctRoot.contentEnd) });
  const at = insertAt(sheet, "legacyDrawing");
  parts.set(sheet.part, { edits: [{ start: at, end: at, insert: `<${prefixOf(root)}legacyDrawing ${rPrefix ?? "r"}:id="${vRid}"${rDecl}/>` }], declared: root.name, keys: ["legacyDrawing"], append: false });
  plan.add.push({
    name: commentsPart,
    text: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<comments xmlns="${SML}"><authors><author>${escapeText(author)}</author></authors><commentList><comment ref="${ref}" authorId="0">${textXml("", op.text)}</comment></commentList></comments>`,
  });
  plan.add.push({ name: vmlPart, text: newVml(idmap, newShape(`_x0000_s${idmap * 1024 + 1}`, 1, a.row, a.col)) });
  void wb;
  return plan;
}
