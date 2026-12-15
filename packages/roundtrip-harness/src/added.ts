/**
 * Rules for the parts a save adds or edits that neither the names table (L5) nor the schemas
 * (L13) can see, because they are about the package around the part (review 10, findings 3-5):
 *
 * - `kindOf`: the original part an added one is compared with (the first original XML part
 *   with the same content type): L5 checks the added part's names against it, and its root
 *   namespace must be that part's (A12: no namespace; A17: Transitional in a Strict package);
 * - `contentTypeProblems`: an added part's content type is one the original package gives the
 *   parts its relationship type points at (A14: a worksheet with a chartsheet's type);
 * - `familyProblems`: a Strict package's edited or added part does not take up a Transitional
 *   namespace it did not use, and a Transitional one not a Strict namespace (A17, A18).
 */
import path from "node:path/posix";
import { indexXml, type XmlIndex } from "@ooxml-editor/opc-patch";
import { scopeAt } from "@ooxml-editor/keys";

type Text = (name: string) => Promise<string | null>;
const local = (n: string) => n.slice(n.indexOf(":") + 1);

/** Part name -> content type, from [Content_Types].xml. */
export async function contentTypes(names: string[], text: Text): Promise<Map<string, string>> {
  const out = new Map<string, string>();
  const t = await text("[Content_Types].xml");
  if (!t) return out;
  let idx: XmlIndex;
  try {
    idx = indexXml(t);
  } catch {
    return out;
  }
  const over = new Map<string, string>(), def = new Map<string, string>();
  for (const e of idx.elements) {
    const ct = e.attributes.ContentType ?? "";
    if (local(e.name) === "Override" && e.attributes.PartName) over.set(safeDecode(e.attributes.PartName.replace(/^\//, "")).toLowerCase(), ct);
    if (local(e.name) === "Default" && e.attributes.Extension) def.set(e.attributes.Extension.toLowerCase(), ct);
  }
  for (const n of names) {
    const base = path.basename(n), ext = base.includes(".") ? base.slice(base.lastIndexOf(".") + 1).toLowerCase() : "";
    const ct = over.get(n.toLowerCase()) ?? def.get(ext);
    if (ct !== undefined) out.set(n, ct);
  }
  return out;
}

function safeDecode(s: string): string {
  try {
    return decodeURIComponent(s);
  } catch {
    return s;
  }
}

/** Every internal relationship: [type, target part]. */
export async function relationships(names: string[], text: Text): Promise<[string, string][]> {
  const out: [string, string][] = [];
  for (const n of names.filter((x) => x.endsWith(".rels"))) {
    const m = n === "_rels/.rels" ? ["", ""] : /^(.*?)_rels\/([^/]+)\.rels$/.exec(n);
    if (!m) continue;
    const src = `${m[1] ?? ""}${m[2] ?? ""}`;
    let idx: XmlIndex;
    try {
      idx = indexXml((await text(n)) ?? "");
    } catch {
      continue;
    }
    for (const e of idx.elements) {
      if (local(e.name) !== "Relationship" || e.attributes.TargetMode === "External") continue;
      const raw = (e.attributes.Target ?? "").split("#")[0]!;
      if (!raw) continue;
      const t = safeDecode(raw.startsWith("/") ? raw.slice(1) : src ? path.normalize(path.join(path.dirname(src), raw)) : raw);
      out.push([e.attributes.Type ?? "", t]);
    }
  }
  return out;
}

/** The root element's namespace URI ("" for none), or null when the text is not XML we can read. */
export function rootUri(text: string): string | null {
  try {
    const idx = indexXml(text);
    const r = idx.elements[0];
    return r ? scopeAt(idx, r).get(r.name.includes(":") ? r.name.slice(0, r.name.indexOf(":")) : "") ?? "" : null;
  } catch {
    return null;
  }
}

/** The first original XML part with the added part's content type (its kind), or null. */
export function kindOf(added: string, ctSaved: Map<string, string>, origNames: string[], ctOrig: Map<string, string>): string | null {
  const ct = ctSaved.get(added);
  if (!ct || !ct.endsWith("xml")) return null;
  return origNames.find((n) => ctOrig.get(n) === ct && /\.(xml|rels)$/i.test(n)) ?? null;
}

/**
 * Added parts whose content type is not one the original package gives the targets of the
 * relationship types that point at them (only types the original has a target for are checked),
 * nor the OOXML type named after the relationship (`…worksheet+xml` for a worksheet).
 */
export function contentTypeProblems(added: string[], ctOrig: Map<string, string>, relsOrig: [string, string][], ctSaved: Map<string, string>, relsSaved: [string, string][], imageAnyType = false): string[] {
  const out: string[] = [];
  for (const n of added) {
    const ct = ctSaved.get(n);
    if (ct === undefined) continue; // L12 reports a part with no content type
    for (const type of new Set(relsSaved.filter(([, t]) => t === n).map(([ty]) => ty))) {
      const want = new Set(relsOrig.filter(([ty]) => ty === type).map(([, t]) => ctOrig.get(t)).filter((x): x is string => !!x));
      // ... or the one OOXML names after the relationship (a19 sweep: calamine pivot_table_part_paths.xlsx
      // gives its worksheets application/xml; the editor's new one is worksheet+xml).
      const named = /\.([\w-]+)\+xml$/.exec(ct)?.[1]?.toLowerCase() === type.split("/").pop()?.toLowerCase();
      // f3 (DOCX only, imageAnyType): a picture is an image of its own format (image/png next to the package's image/jpeg ones).
      const image = imageAnyType && type.endsWith("/relationships/image") && /^image\/[\w.+-]+$/.test(ct);
      if (want.size && !want.has(ct) && !named && !image) out.push(`${n}: content type ${ct}, but the package's other ${type.split("/").pop()} parts are ${[...want][0]}`);
    }
  }
  return out;
}

/**
 * Review 13, finding 13: an added image part's content type is the format of its bytes, as file-type
 * (exact-pinned, MIT) reads their signature. SVG is text, so it is XML with an <svg> root; a format
 * file-type does not know (EMF, WMF) has to be one of those types.
 */
export async function mediaTypeProblems(added: string[], ctSaved: Map<string, string>, read: (n: string) => Promise<Uint8Array | null>): Promise<string[]> {
  const { fileTypeFromBuffer } = await import("file-type");
  const out: string[] = [];
  for (const n of added) {
    const ct = ctSaved.get(n)?.toLowerCase();
    if (!ct?.startsWith("image/")) continue;
    const bytes = await read(n);
    if (!bytes) continue;
    const found = await fileTypeFromBuffer(bytes);
    const same = (a: string, b: string) => a === b || (a === "image/jpg" && b === "image/jpeg") || (a.replace("x-", "") === b.replace("x-", ""));
    if (ct === "image/svg+xml") {
      if ((found && !/^(application|text)\/xml$|^image\/svg\+xml$/.test(found.mime)) || !/^\s*(<\?xml[^>]*>\s*)?(<!--[\s\S]*?-->\s*)*(<!DOCTYPE[^>]*>\s*)?<svg\b/i.test(new TextDecoder().decode(bytes.slice(0, 4096)))) out.push(`${n}: content type ${ct}, but its bytes are ${found?.mime ?? "not SVG"}`);
    } else if (found) {
      if (!same(ct, found.mime)) out.push(`${n}: content type ${ct}, but its bytes are ${found.mime}`);
    } else if (!/^image\/(x-)?(emf|wmf|x-emf|x-wmf|pict|x-pict)$/.test(ct)) out.push(`${n}: content type ${ct}, but its bytes are no image format that type names`);
  }
  return out;
}

const STRICT = "http://purl.oclc.org/ooxml/";
const TRANS = "http://schemas.openxmlformats.org/";
/** Both conformance classes use the same package and Markup Compatibility namespaces. */
const SHARED = /^http:\/\/schemas\.openxmlformats\.org\/(package\/|markup-compatibility\/)/;
const family = (u: string) => (u.startsWith(STRICT) ? "strict" : u.startsWith(TRANS) && !SHARED.test(u) ? "transitional" : null);

/** Namespace URIs the part declares (shortcut: declared, not used; a declaration nobody uses is rare). */
function usedUris(text: string): Set<string> {
  return new Set([...text.matchAll(/\sxmlns(?::[\w.-]+)?\s*=\s*("([^"]*)"|'([^']*)')/g)].map((m) => m[2] ?? m[3] ?? ""));
}

/**
 * A namespace of the other conformance class that the saved part declares and the original part
 * (null: an added part) does not. `strict`: the package's main part is Strict.
 */
export function familyProblems(name: string, was: string | null, now: string, strict: boolean): string[] {
  const before = was === null ? new Set<string>() : usedUris(was);
  const wrong = [...usedUris(now)].filter((u) => !before.has(u) && family(u) === (strict ? "transitional" : "strict"));
  return wrong.length ? [`${name}: a ${strict ? "Transitional" : "Strict"} namespace in a ${strict ? "Strict" : "Transitional"} package: ${wrong[0]}`] : [];
}
