/**
 * L13 `schema-valid` (review 10, findings 1-3): an edited or added part is validated
 * against the ECMA-376 / ISO/IEC 29500 schemas (Transitional, Strict, and the OPC schemas
 * of Part 2; `schemas/NOTICE.md`) with libxml2's `xmllint --schema`, after Markup
 * Compatibility processing (ISO/IEC 29500-3): ignorable namespaces the schemas do not
 * define are removed, and each `mc:AlternateContent` becomes the first `mc:Choice` whose
 * `Requires` the schemas define, else its `mc:Fallback`. Errors are compared as messages
 * with digits as `#` and without line numbers; only messages the original part does not
 * have count. A part whose root namespace has no schema here is not checked.
 */
import { execFileSync } from "node:child_process";
import crypto from "node:crypto";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { indexXml, type XmlElementSpan, type XmlIndex } from "@ooxml-editor/opc-patch";
import { scopeAt } from "@ooxml-editor/keys";

export const SRC = fileURLToPath(new URL("../../schemas/", import.meta.url));
export const XML_NS = "http://www.w3.org/XML/1998/namespace";
const MC = "http://schemas.openxmlformats.org/markup-compatibility/2006";

/** Target namespace -> schema file (relative to `schemas/`), for every vendored schema. */
export const SCHEMAS = new Map<string, string>();
for (const sub of ["ecma-376/transitional", "ecma-376/strict", "ecma-376/opc"]) {
  const d = path.join(SRC, sub);
  if (!fs.existsSync(d)) continue;
  for (const f of fs.readdirSync(d).filter((x) => x.endsWith(".xsd"))) {
    const t = /targetNamespace="([^"]+)"/.exec(fs.readFileSync(path.join(d, f), "utf8"))?.[1];
    if (t) SCHEMAS.set(t, `${sub}/${f}`);
  }
}

const FAM = (t: string, st: string) => [t, st] as const;
const W = FAM("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "http://purl.oclc.org/ooxml/wordprocessingml/main");
const X = FAM("http://schemas.openxmlformats.org/spreadsheetml/2006/main", "http://purl.oclc.org/ooxml/spreadsheetml/main");
const P = FAM("http://schemas.openxmlformats.org/presentationml/2006/main", "http://purl.oclc.org/ooxml/presentationml/main");
const A = FAM("http://schemas.openxmlformats.org/drawingml/2006/main", "http://purl.oclc.org/ooxml/drawingml/main");
const EP = FAM("http://schemas.openxmlformats.org/officeDocument/2006/extended-properties", "http://purl.oclc.org/ooxml/officeDocument/extendedProperties");
const REL = "http://schemas.openxmlformats.org/package/2006/relationships", CT = "http://schemas.openxmlformats.org/package/2006/content-types";

/**
 * Review 11, findings 1 and 2: the blocks L13 validates one by one, each against its own
 * complex type: "element namespace|local name" -> [the type's namespace, the type]. A block the
 * editors write or change (a paragraph, a run, a table row or cell, a cell, a shape, a text
 * paragraph, a style entry, a relationship) is validated on its own, so an error elsewhere in
 * the part cannot stop the validator before it (schema-units.ts). Review 12, finding 11: the
 * containers (CONTAINERS in schema-units.ts: w:body, p:spTree, sheetData, worksheet) are blocks
 * too, for the order of their children.
 */
export const UNIT_TYPES = new Map<string, [string, string]>();
{
  const add = (fam: readonly string[], names: Record<string, string>, typeFam: readonly string[] = fam) =>
    fam.forEach((ns, i) => Object.entries(names).forEach(([n, t]) => UNIT_TYPES.set(`${ns}|${n}`, [typeFam[i] ?? typeFam[0]!, t])));
  add(W, { p: "CT_P", r: "CT_R", tbl: "CT_Tbl", tr: "CT_Row", tc: "CT_Tc", abstractNum: "CT_AbstractNum", num: "CT_Num", lvl: "CT_Lvl", hyperlink: "CT_Hyperlink", body: "CT_Body" });
  add(X, { c: "CT_Cell", row: "CT_Row", si: "CT_Rst", font: "CT_Font", xf: "CT_Xf", numFmt: "CT_NumFmt", sheet: "CT_Sheet", definedName: "CT_DefinedName", calcPr: "CT_CalcPr", col: "CT_Col", mergeCell: "CT_MergeCell", hyperlink: "CT_Hyperlink", conditionalFormatting: "CT_ConditionalFormatting", dataValidation: "CT_DataValidation", dimension: "CT_SheetDimension", sheetData: "CT_SheetData", worksheet: "CT_Worksheet" });
  add(P, { sp: "CT_Shape", pic: "CT_Picture", cxnSp: "CT_Connector", graphicFrame: "CT_GraphicalObjectFrame", grpSp: "CT_GroupShape", spTree: "CT_GroupShape" });
  add(P, { txBody: "CT_TextBody" }, A);
  add(A, { p: "CT_TextParagraph", r: "CT_RegularTextRun", tc: "CT_TableCell", tr: "CT_TableRow", txBody: "CT_TextBody", xfrm: "CT_Transform2D" });
  add(EP, { TitlesOfParts: "CT_VectorLpstr", HeadingPairs: "CT_VectorVariant" });
  add([REL], { Relationship: "CT_Relationship" });
  add([CT], { Override: "CT_Override", Default: "CT_Default" });
}
export const UNIT_NS = "urn:ooxml-editor:unit";

/**
 * Errors in the published schemas, corrected in the run-time copy (the vendored files stay
 * as published, NOTICE.md). Strict `ST_OnOff` is `xsd:boolean`, but three Strict wml.xsd
 * defaults say "off", so libxml2 refuses to compile wml.xsd (and the schemas importing it).
 */
const FIXES: { file: string; from: RegExp; to: string }[] = [{ file: "ecma-376/strict/wml.xsd", from: /(type="s:ST_OnOff" use="optional" default=")off"/g, to: '$1false"' }];
/**
 * Messages for markup the schemas leave out but Office writes and reads: SpreadsheetML's
 * `t` (ST_Xstring) has no `xml:space` in ECMA-376, yet Excel writes `<t xml:space="preserve">`
 * for every string with edge spaces (and L11 asks for it, review 7 finding 3).
 */
export const GAPS = [/^element t: Schemas validity error : Element '\{http:\/\/(schemas\.openxmlformats\.org\/spreadsheetml\/#|purl\.oclc\.org\/ooxml\/spreadsheetml)\/main\}t', attribute '\{http:\/\/www\.w#\.org\/XML\/#\/namespace\}space': The attribute '[^']*' is not allowed\.$/];

/** The run-time copy of `schemas/` with FIXES and the wrappers, one per content (shared by processes). */
const prepared = new Map<string, string>();
export function schemaDir(scratch: string): string {
  const have = prepared.get(scratch);
  if (have && fs.existsSync(path.join(have, ".done"))) return have;
  const files = [...SCHEMAS.values(), "w3c/xml.xsd", ...[...SCHEMAS.values()].flatMap((f) => fs.readdirSync(path.join(SRC, path.dirname(f))).map((x) => `${path.dirname(f)}/${x}`))].filter((f, i, a) => f.endsWith(".xsd") && a.indexOf(f) === i).sort();
  const h = crypto.createHash("sha256");
  for (const f of files) h.update(f).update(fs.readFileSync(path.join(SRC, f)));
  h.update(JSON.stringify(FIXES.map((x) => [x.file, String(x.from), x.to]))).update(JSON.stringify([...UNIT_TYPES])).update("wrappers 2");
  const dir = path.join(scratch, `ooxml-xsd-${h.digest("hex").slice(0, 16)}`);
  if (!fs.existsSync(path.join(dir, ".done"))) {
    const tmp = fs.mkdtempSync(path.join(scratch, "ooxml-xsd-tmp-"));
    for (const f of files) {
      let t = fs.readFileSync(path.join(SRC, f), "utf8");
      for (const x of FIXES) if (x.file === f) t = t.replace(x.from, x.to);
      fs.mkdirSync(path.dirname(path.join(tmp, f)), { recursive: true });
      fs.writeFileSync(path.join(tmp, f), t);
    }
    // wml.xsd and others import the xml: namespace with no schemaLocation: a wrapper imports xml.xsd first.
    for (const [ns, f] of SCHEMAS)
      fs.writeFileSync(path.join(tmp, `wrap-${f.replace(/\//g, "-")}`), `<?xml version="1.0" encoding="utf-8"?>\n<xsd:schema xmlns:xsd="http://www.w3.org/2001/XMLSchema" targetNamespace="urn:ooxml-editor:schema-wrapper">\n  <xsd:import namespace="${XML_NS}" schemaLocation="${path.join(dir, "w3c/xml.xsd")}"/>\n  <xsd:import namespace="${ns}" schemaLocation="${path.join(dir, f)}"/>\n</xsd:schema>\n`);
    // Review 11: one wrapper per type namespace declares a global element per block type, so a
    // block can be validated on its own: <u:units><u:CT_P …>…</u:CT_P></u:units>.
    const byNs = new Map<string, Set<string>>();
    for (const [tns, t] of UNIT_TYPES.values()) byNs.set(tns, (byNs.get(tns) ?? new Set()).add(t));
    for (const [tns, f] of SCHEMAS) {
      const types = byNs.get(tns) ?? new Set<string>();
      fs.writeFileSync(path.join(tmp, `wrapu-${f.replace(/\//g, "-")}`), `<?xml version="1.0" encoding="utf-8"?>\n<xsd:schema xmlns:xsd="http://www.w3.org/2001/XMLSchema" xmlns:t="${tns}" targetNamespace="${UNIT_NS}" elementFormDefault="qualified">\n  <xsd:import namespace="${XML_NS}" schemaLocation="${path.join(dir, "w3c/xml.xsd")}"/>\n  <xsd:import namespace="${tns}" schemaLocation="${path.join(dir, f)}"/>\n  <xsd:element name="units"><xsd:complexType><xsd:sequence><xsd:any namespace="${UNIT_NS}" processContents="strict" minOccurs="0" maxOccurs="unbounded"/></xsd:sequence></xsd:complexType></xsd:element>\n${[...types].map((t) => `  <xsd:element name="${t}" type="t:${t}"/>\n`).join("")}</xsd:schema>\n`);
    }
    fs.writeFileSync(path.join(tmp, ".done"), "");
    try {
      fs.renameSync(tmp, dir);
    } catch {
      fs.rmSync(tmp, { recursive: true, force: true }); // another process made it first
    }
  }
  prepared.set(scratch, dir);
  return dir;
}

/** Namespaces Markup Compatibility processing keeps (the schemas define them). */
const UNDERSTOOD = new Set([...SCHEMAS.keys(), XML_NS, MC]);

const esc = (v: string) => v.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/"/g, "&quot;").replace(/\r/g, "&#13;").replace(/\n/g, "&#10;").replace(/\t/g, "&#9;");
const prefixOf = (n: string) => (n.includes(":") ? n.slice(0, n.indexOf(":")) : "");
const localOf = (n: string) => n.slice(n.indexOf(":") + 1);

/** The part as a Markup Compatibility processor that understands only the schemas' namespaces reads it. */
export function mcPreprocess(text: string, choice: number | false = false): string {
  if (!text.includes(MC)) return text;
  const idx = indexXml(text);
  const root = idx.elements[0];
  if (!root) return text;
  return text.slice(0, root.start) + emit(idx, root, new Map([["xml", XML_NS]]), new Set(), [], choice) + text.slice(root.end);
}

function emit(idx: XmlIndex, el: XmlElementSpan, outer: Map<string, string>, outerIgnorable: Set<string>, carry: [string, string][], choice: number | false): string {
  const scope = new Map(outer);
  for (const [k, v] of Object.entries(el.attributes)) if (k === "xmlns") scope.set("", v); else if (k.startsWith("xmlns:")) scope.set(k.slice(6), v);
  const uriOfAttr = (k: string) => (k.includes(":") ? scope.get(prefixOf(k)) : undefined);
  const ignorable = new Set(outerIgnorable);
  for (const [k, v] of Object.entries(el.attributes)) if (uriOfAttr(k) === MC && localOf(k) === "Ignorable") for (const p of v.split(/\s+/).filter(Boolean)) { const u = scope.get(p); if (u) ignorable.add(u); }
  const uri = scope.get(prefixOf(el.name)) ?? "";
  const kids = idx.children(el);
  if (uri === MC && localOf(el.name) === "AlternateContent") {
    const branches = kids.filter((k) => scope.get(prefixOf(k.name)) === MC || (k.attributes["xmlns"] === undefined && /^(Choice|Fallback)$/.test(localOf(k.name))));
    const ok = (b: XmlElementSpan) => {
      if (localOf(b.name) === "Fallback") return true;
      const bs = new Map(scope);
      for (const [k, v] of Object.entries(b.attributes)) if (k.startsWith("xmlns:")) bs.set(k.slice(6), v);
      const req = Object.entries(b.attributes).find(([k]) => localOf(k) === "Requires")?.[1] ?? "";
      return req.split(/\s+/).filter(Boolean).every((p) => UNDERSTOOD.has(bs.get(p) ?? ""));
    };
    // `choice`: the choice-th mc:Choice whatever it requires (review 11, finding 5: Word 2010 and
    // LibreOffice read the wps text box, so its WordprocessingML content is checked too; review 12,
    // finding 12: every mc:Choice is, one reading per index), else as without it.
    const pick = choice !== false ? branches.filter((b) => localOf(b.name) === "Choice")[choice] ?? branches.find(ok) : branches.find(ok);
    if (!pick) return "";
    const decl = (e: XmlElementSpan) => Object.entries(e.attributes).filter(([k]) => k === "xmlns" || k.startsWith("xmlns:")) as [string, string][];
    const bscope = new Map(scope);
    for (const [k, v] of decl(pick)) bscope.set(k === "xmlns" ? "" : k.slice(6), v);
    const pass = [...carry, ...decl(el), ...decl(pick)];
    return idx.children(pick).map((c) => emit(idx, c, bscope, ignorable, pass, choice)).join("");
  }
  if (!UNDERSTOOD.has(uri) && ignorable.has(uri)) return "";
  const attrs: [string, string][] = [];
  for (const [k, v] of Object.entries(el.attributes)) {
    if (k === "xmlns" || k.startsWith("xmlns:")) { attrs.push([k, v]); continue; }
    const au = uriOfAttr(k);
    if (au === MC) continue;
    if (au && !UNDERSTOOD.has(au) && ignorable.has(au)) continue;
    attrs.push([k, v]);
  }
  for (const [k, v] of carry) if (!attrs.some(([a]) => a === k)) attrs.push([k, v]);
  const open = `<${el.name}${attrs.map(([k, v]) => ` ${k}="${esc(v)}"`).join("")}`;
  if (el.selfClosing) return open + "/>";
  let out = open + ">", at = el.contentStart;
  for (const c of kids) {
    out += idx.text.slice(at, c.start) + emit(idx, c, scope, ignorable, [], choice);
    at = c.end;
  }
  return out + idx.text.slice(at, el.contentEnd) + `</${el.name}>`;
}

/**
 * Review 12, finding 12: the most mc:Choice children of one mc:AlternateContent, and each child of
 * an mc:AlternateContent that is neither an mc:Choice nor an mc:Fallback (ISO/IEC 29500-3 allows
 * only those), named by its parent path.
 */
export function alternateContent(text: string): { choices: number; strays: string[] } {
  if (!text.includes(MC)) return { choices: 0, strays: [] };
  let idx: XmlIndex;
  try {
    idx = indexXml(text);
  } catch {
    return { choices: 0, strays: [] };
  }
  let choices = 0;
  const strays: string[] = [];
  const uri = (e: XmlElementSpan) => scopeAt(idx, e).get(prefixOf(e.name)) ?? "";
  for (const e of idx.elements) {
    if (localOf(e.name) !== "AlternateContent" || uri(e) !== MC) continue;
    const kids = idx.children(e);
    choices = Math.max(choices, kids.filter((k) => uri(k) === MC && localOf(k.name) === "Choice").length);
    for (const k of kids) if (uri(k) !== MC || !/^(Choice|Fallback)$/.test(localOf(k.name))) strays.push(`${localOf(idx.elements[e.parent]?.name ?? "")}/AlternateContent/${localOf(k.name)}`);
  }
  return { choices, strays };
}

/** The root element's namespace URI. */
export function rootUri(text: string): string | null {
  const m = /<([\w.-]+:)?([\w.-]+)[\s>/]/.exec(text.replace(/<\?[\s\S]*?\?>|<!--[\s\S]*?-->|<!DOCTYPE[^>]*>/g, ""));
  if (!m) return null;
  const head = text.slice(0, text.indexOf(">", text.indexOf(m[0])) + 1);
  const pre = m[1] ? m[1].slice(0, -1) : "";
  return new RegExp(`\\sxmlns${pre ? `:${pre.replace(/[.]/g, "\\.")}` : ""}="([^"]*)"`).exec(head)?.[1] ?? null;
}

const cache = new Map<string, string[] | null>();

/**
 * Schema errors of each text (null: no schema for its root namespace). Texts with the same
 * schema are validated in one xmllint run. Throws when xmllint cannot run.
 */
export function schemaErrors(texts: string[], scratch = os.tmpdir()): (string[] | null)[] {
  const out: (string[] | null)[] = texts.map(() => null);
  const groups = new Map<string, { i: number; key: string; text: string }[]>();
  texts.forEach((t, i) => {
    const key = crypto.createHash("sha256").update(t).digest("hex");
    if (cache.has(key)) return void (out[i] = cache.get(key)!);
    const xsd = SCHEMAS.get(rootUri(t) ?? "");
    if (!xsd) return void cache.set(key, null);
    groups.set(xsd, [...(groups.get(xsd) ?? []), { i, key, text: t }]);
  });
  for (const [xsd, items] of groups) {
    const d = fs.mkdtempSync(path.join(scratch, "xsd-"));
    try {
      const files = items.map((it, k) => {
        const f = path.join(d, `p${k}.xml`);
        fs.writeFileSync(f, mcPreprocess(it.text));
        return f;
      });
      let stderr = "";
      try {
        execFileSync("xmllint", ["--noout", "--nonet", "--huge", "--schema", path.join(schemaDir(scratch), `wrap-${xsd.replace(/\//g, "-")}`), ...files], { stdio: ["ignore", "ignore", "pipe"], maxBuffer: 256 * 1024 * 1024, encoding: "utf-8" });
      } catch (e) {
        const err = e as { status?: number | null; stderr?: string; code?: string; signal?: string | null };
        if (err.code === "ENOENT") throw new Error("xmllint (libxml2) is not installed");
        // 3: a file is invalid (the errors are on stderr); 4/5: the schema did not compile.
        if (err.status !== 3) throw new Error(`xmllint failed (${err.status ?? err.signal ?? err.code}): ${String(err.stderr ?? "").slice(0, 200)}`);
        stderr = err.stderr ?? "";
      }
      const per = files.map(() => [] as string[]);
      for (const line of stderr.split("\n")) {
        if (!line.includes("validity error")) continue;
        const k = files.findIndex((f) => line.startsWith(f + ":"));
        if (k < 0) continue;
        const msg = line.slice(files[k]!.length).replace(/^:\d+: /, "").replace(/\d+/g, "#").slice(0, 400);
        if (!GAPS.some((g) => g.test(msg))) per[k]!.push(msg);
      }
      items.forEach((it, k) => {
        cache.set(it.key, per[k]!);
        out[it.i] = per[k]!;
      });
    } finally {
      fs.rmSync(d, { recursive: true, force: true });
    }
  }
  return out;
}

/**
 * Errors of `now` whose message `was` does not have. A message the original has may repeat:
 * the editors copy original elements (a font, a run's properties), and a copy of an invalid
 * one is not a new problem (a19 sweep: calamine minimal_package.xlsx, a font colour rgb of the
 * wrong length copied for bold).
 */
export function newErrors(was: string[], now: string[]): string[] {
  const old = new Set(was);
  return now.filter((x) => !old.has(x));
}
