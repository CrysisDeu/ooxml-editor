// Package-level invariants for the property tests of docs/stories/properties.md (PR-xx rows):
// rules from ECMA-376 Part 2 (Open Packaging Conventions) that every saved .docx, .xlsx and .pptx
// must keep after any edit sequence. Each returns a list of problems ([] = the rule holds).
// They read the saved bytes with the repo's own reader (opc-patch) and XML index.
import { openPackage, indexXml } from "../dist/src/index.js";

/** Every entry of the ZIP: names, and the package to read them. */
export async function load(bytes) {
  const pkg = await openPackage(bytes);
  const names = pkg.entries.filter((e) => !e.directory).map((e) => e.name);
  return { pkg, names };
}
const local = (n) => n.replace(/^.*:/, "");
const ext = (n) => (/\.([^./]+)$/.exec(n)?.[1] ?? "").toLowerCase();

/** §10.1.2: [Content_Types].xml exists and gives every part a content type (Default by extension or Override). */
export async function contentTypes({ pkg, names }) {
  if (!names.includes("[Content_Types].xml")) return ["no [Content_Types].xml"];
  const idx = indexXml(await pkg.readText("[Content_Types].xml"));
  const defaults = new Set(idx.elements.filter((e) => local(e.name) === "Default").map((e) => (e.attributes.Extension ?? "").toLowerCase()));
  const overrides = new Set(idx.elements.filter((e) => local(e.name) === "Override").map((e) => (e.attributes.PartName ?? "").replace(/^\//, "").toLowerCase()));
  const out = [];
  for (const n of names) if (n !== "[Content_Types].xml" && !overrides.has(n.toLowerCase()) && !defaults.has(ext(n))) out.push(`no content type for ${n}`);
  return out;
}

/** §10.1.2.2.3: every Override names a part that is in the package. */
export async function overridesExist({ pkg, names }) {
  const idx = indexXml(await pkg.readText("[Content_Types].xml"));
  const have = new Set(names.map((n) => n.toLowerCase()));
  return idx.elements.filter((e) => local(e.name) === "Override").map((e) => (e.attributes.PartName ?? "").replace(/^\//, "")).filter((p) => !have.has(p.toLowerCase())).map((p) => `Override for a missing part ${p}`);
}

/** §9.1.1.1: part names are unique ignoring case (ASCII), and no name is a prefix "folder" of another part. */
export function partNames({ names }) {
  const out = [];
  const seen = new Map();
  for (const n of names) {
    const k = n.toLowerCase();
    if (seen.has(k)) out.push(`two parts named ${n} and ${seen.get(k)}`);
    seen.set(k, n);
  }
  for (const n of names) if (seen.has(`${n.toLowerCase()}`) && names.some((m) => m.toLowerCase().startsWith(`${n.toLowerCase()}/`))) out.push(`${n} is a part and a folder`);
  return out;
}

/** Relationship parts of the package and their source part. */
function relParts(names) {
  return names.filter((n) => /(^|\/)_rels\/[^/]*\.rels$/.test(n)).map((r) => {
    const m = /^(.*?)_rels\/([^/]*)\.rels$/.exec(r);
    return { rels: r, dir: m[1], source: m[1] + m[2] };
  });
}
function resolve(dir, target) {
  if (target.startsWith("/")) return target.slice(1);
  const parts = (dir + target).split("/");
  const out = [];
  for (const p of parts) {
    if (p === "..") out.pop();
    else if (p !== "." && p !== "") out.push(p);
  }
  return out.join("/");
}

/** §9.3.2: every internal relationship's target is a part in the package. */
export async function relationshipsResolve({ pkg, names }) {
  const have = new Set(names.map((n) => n.toLowerCase()));
  const out = [];
  for (const { rels, dir, source } of relParts(names)) {
    if (source && !have.has(source.toLowerCase())) out.push(`${rels} belongs to a missing part ${source}`);
    const idx = indexXml(await pkg.readText(rels));
    for (const e of idx.elements.filter((x) => local(x.name) === "Relationship")) {
      if ((e.attributes.TargetMode ?? "Internal") === "External") continue;
      const t = decodeURIComponent((e.attributes.Target ?? "").split("#")[0]);
      if (!t) continue;
      const p = resolve(dir, t);
      if (!have.has(p.toLowerCase())) out.push(`${rels} ${e.attributes.Id}: target ${t} (${p}) is missing`);
    }
  }
  return out;
}

/** §9.3.2.2: relationship Ids are unique within one relationships part. */
export async function relationshipIdsUnique({ pkg, names }) {
  const out = [];
  for (const { rels } of relParts(names)) {
    const ids = indexXml(await pkg.readText(rels)).elements.filter((x) => local(x.name) === "Relationship").map((e) => e.attributes.Id);
    const dup = ids.filter((x, i) => ids.indexOf(x) !== i);
    if (dup.length) out.push(`${rels}: Id ${dup.join(", ")} twice`);
  }
  return out;
}

/** Every r:id / r:embed / r:link / r:pict in an XML part names a relationship of that part (§9.3). */
export async function referencesHaveRelationships({ pkg, names }) {
  const out = [];
  const have = new Set(names);
  for (const n of names.filter((x) => /\.xml$/i.test(x) && !/_rels\//.test(x) && x !== "[Content_Types].xml")) {
    const text = await pkg.readText(n);
    const used = new Set([...text.matchAll(/\br:(?:id|embed|link|pict|dm|lo|qs|cs|href)="([^"]+)"/g)].map((m) => m[1]));
    if (!used.size) continue;
    const m = /^(.*\/)?([^/]+)$/.exec(n);
    const relsName = `${m[1] ?? ""}_rels/${m[2]}.rels`;
    const ids = have.has(relsName) ? new Set(indexXml(await pkg.readText(relsName)).elements.filter((x) => local(x.name) === "Relationship").map((e) => e.attributes.Id)) : new Set();
    for (const id of used) if (!ids.has(id)) out.push(`${n}: r:id ${id} has no relationship`);
  }
  return out;
}

/** Every XML part parses (well-formed; indexXml throws otherwise). */
export async function wellFormed({ pkg, names }, only = null) {
  const out = [];
  for (const n of names.filter((x) => /\.(xml|rels)$/i.test(x) && (!only || only.includes(x)))) {
    try {
      indexXml(await pkg.readText(n));
    } catch (e) {
      out.push(`${n}: ${String(e.message).slice(0, 120)}`);
    }
  }
  return out;
}

/** The parts (name -> bytes) of a package, uncompressed. */
export async function partBytes({ pkg, names }) {
  const m = new Map();
  for (const n of names) m.set(n, await pkg.readPart(n));
  return m;
}
const same = (a, b) => a.length === b.length && a.every((x, i) => x === b[i]);

/** The parts the two packages differ in (added, removed, changed). */
export async function changedParts(a, b) {
  const pa = await partBytes(a), pb = await partBytes(b);
  const out = [];
  for (const [n, v] of pa) if (!pb.has(n) || !same(v, pb.get(n))) out.push(n);
  for (const n of pb.keys()) if (!pa.has(n)) out.push(n);
  return out;
}

/** A part that did not change keeps its ZIP entry: method, compressed size and CRC (lossless.md L2/L3). */
export function entriesKept(orig, saved, unchanged) {
  const by = (p) => new Map(p.pkg.entries.map((e) => [e.name, e]));
  const o = by(orig), s = by(saved);
  return unchanged.filter((n) => o.has(n) && s.has(n)).filter((n) => {
    const a = o.get(n), b = s.get(n);
    return a.compressionMethod !== b.compressionMethod || a.compressedSize !== b.compressedSize || a.crc32 !== b.crc32;
  }).map((n) => `${n}: its ZIP entry changed although its bytes did not`);
}

/** No XML text in any part holds a lone UTF-16 surrogate (an edit cut a character in half). */
export async function noLoneSurrogates({ pkg, names }) {
  const out = [];
  for (const n of names.filter((x) => /\.xml$/i.test(x))) {
    const t = await pkg.readText(n);
    if (/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/.test(t)) out.push(`${n}: a lone surrogate`);
  }
  return out;
}

/** Every package-level rule at once: name -> problems. */
export async function all(bytes) {
  const p = await load(bytes);
  return {
    contentTypes: await contentTypes(p),
    overridesExist: await overridesExist(p),
    partNames: partNames(p),
    relationshipsResolve: await relationshipsResolve(p),
    relationshipIdsUnique: await relationshipIdsUnique(p),
    referencesHaveRelationships: await referencesHaveRelationships(p),
    wellFormed: await wellFormed(p),
    noLoneSurrogates: await noLoneSurrogates(p),
  };
}
