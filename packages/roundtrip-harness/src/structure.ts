/**
 * L12 package-structure: the OPC package hangs together.
 * - every part has a content type (an Override for it, or a Default for its extension);
 * - every Override names a part that exists;
 * - every .rels file belongs to a part that exists, and every internal
 *   relationship target exists;
 * - every relationship id an XML part uses (r:id, r:embed, r:link, ...) is
 *   defined in that part's .rels;
 * - every w:numId a WordprocessingML part uses names a w:num, and every
 *   w:num names an existing w:abstractNum;
 * - every part is reachable from _rels/.rels through relationships (no orphan);
 * - review 10, finding 5: the Ids in one .rels are unique, and so are the w14:paraId
 *   values of one WordprocessingML part.
 * Only problems the original does not already have count: a save must not make
 * the package worse, and is not blamed for what it was given.
 */
import path from "node:path/posix";
import { decodeXmlText, indexXml } from "@ooxml-editor/opc-patch";
import { REL_NAMESPACES } from "@ooxml-editor/keys";

type Read = (name: string) => Promise<Uint8Array>;


function relsSource(rels: string): string | null {
  if (rels === "_rels/.rels") return "";
  const m = /^(.*?)_rels\/([^/]+)\.rels$/.exec(rels);
  return m ? `${m[1] ?? ""}${m[2] ?? ""}` : null;
}

export async function structureProblems(zipNames: string[], readEntry: Read): Promise<string[]> {
  // p-xlsx: part names compared as OPC compares them: case-insensitive (ECMA-376 Part 2, 6.2.2.3), and a ZIP
  // name's "\\" read as "/" (POI 49609.xlsx, which POI opens). Names below are those keys.
  const key = (n: string) => n.replace(/\\/g, "/").toLowerCase();
  const entryOf = new Map(zipNames.map((n) => [key(n), n]));
  const names = [...entryOf.keys()];
  const read: Read = (n) => readEntry(entryOf.get(n) ?? n);
  const parts = new Set(names);
  const problems: string[] = [];
  const xml = async (n: string) => indexXml(decodeXmlText(await read(n)));

  // Content types
  const overrides = new Set<string>(), defaults = new Set<string>();
  if (!parts.has("[content_types].xml")) problems.push("no [Content_Types].xml");
  else {
    for (const e of (await xml("[content_types].xml")).elements) {
      if (e.name.replace(/^[\w.-]+:/, "") === "Override" && e.attributes.PartName) overrides.add(key(decodeURIComponent(e.attributes.PartName.replace(/^\//, ""))));
      if (e.name.replace(/^[\w.-]+:/, "") === "Default" && e.attributes.Extension) defaults.add(e.attributes.Extension.toLowerCase());
    }
  }
  for (const n of names) {
    if (n === "[content_types].xml" || n.endsWith("/")) continue;
    const base = path.basename(n); // "_rels/.rels" has extension "rels" for OPC, not "" as extname says
    const ext = base.includes(".") ? base.slice(base.lastIndexOf(".") + 1).toLowerCase() : "";
    if (!overrides.has(n) && !defaults.has(ext)) problems.push(`no content type: ${n}`);
  }
  for (const o of overrides) if (!parts.has(o)) problems.push(`content type for a missing part: ${o}`);

  // Relationships and reachability
  const edges = new Map<string, string[]>();
  for (const n of names.filter((x) => x.endsWith(".rels"))) {
    const src = relsSource(n);
    if (src === null) continue;
    if (src && !parts.has(src)) problems.push(`rels for a missing part: ${n}`);
    const out: string[] = [];
    let idx;
    try {
      idx = await xml(n);
    } catch {
      problems.push(`unreadable rels: ${n}`);
      continue;
    }
    for (const e of idx.elements) {
      if (e.name.replace(/^[\w.-]+:/, "") !== "Relationship" || e.attributes.TargetMode === "External") continue;
      const raw = (e.attributes.Target ?? "").split("#")[0]!;
      if (!raw) continue;
      let t: string;
      try {
        t = key(decodeURIComponent(raw.startsWith("/") ? raw.slice(1) : path.normalize(path.join(path.dirname(src || "x"), raw))));
      } catch {
        t = key(raw);
      }
      if (src === "") t = key(decodeURIComponent(raw.replace(/^\//, "")));
      if (!parts.has(t)) problems.push(`relationship to a missing part: ${n} -> ${t}`);
      else out.push(t);
    }
    edges.set(src, out);
  }
  // Every relationship id an XML part uses (an attribute in the relationships
  // namespace: r:id, r:embed, r:link, r:pict, ...) is defined in that part's .rels.
  const ids = new Map<string, Set<string>>();
  for (const n of names.filter((x) => x.endsWith(".rels"))) {
    const src = relsSource(n);
    if (src === null) continue;
    try {
      const all = (await xml(n)).elements.filter((e) => e.name.replace(/^[\w.-]+:/, "") === "Relationship" && e.attributes.Id).map((e) => e.attributes.Id!);
      for (const d of new Set(all.filter((x, i) => all.indexOf(x) !== i))) problems.push(`two relationships with one Id: ${n} ${d}`);
      ids.set(src, new Set(all));
    } catch {
      // reported above
    }
  }
  for (const n of names) {
    if (!/\.(xml|vml)$/i.test(n) || n === "[content_types].xml" || n.endsWith(".rels")) continue;
    let idx;
    try {
      idx = await xml(n);
    } catch {
      continue;
    }
    // shortcut: prefixes are collected over the whole part, not per scope; parts declare r: once on the root.
    const prefixes = new Set<string>();
    for (const e of idx.elements) for (const [k, v] of Object.entries(e.attributes)) if (k.startsWith("xmlns:") && REL_NAMESPACES.has(v)) prefixes.add(k.slice(6));
    if (!prefixes.size) continue;
    const have = ids.get(n) ?? new Set<string>();
    const dangling = new Set<string>();
    for (const e of idx.elements)
      for (const [k, v] of Object.entries(e.attributes)) {
        const c = k.indexOf(":");
        if (c > 0 && prefixes.has(k.slice(0, c)) && v && !have.has(v)) dangling.add(`${k}="${v}"`);
      }
    for (const d of dangling) problems.push(`relationship id with no relationship: ${n} ${d}`);
  }

  // WordprocessingML list references (review 4, finding 6): every w:numId a part
  // uses names a w:num, and every w:num names an existing w:abstractNum.
  if (names.some((n) => n.startsWith("word/"))) {
    const nums = new Map<string, string>(), abstracts = new Set<string>();
    if (parts.has("word/numbering.xml")) {
      try {
        const idx = await xml("word/numbering.xml");
        for (const e of idx.elements) {
          if (e.name === "w:abstractNum") abstracts.add(e.attributes["w:abstractNumId"] ?? "");
          if (e.name === "w:num") nums.set(e.attributes["w:numId"] ?? "", idx.children(e).find((c) => c.name === "w:abstractNumId")?.attributes["w:val"] ?? "");
        }
      } catch {
        // unreadable: L5 reports it
      }
    }
    // Review 10, finding 5 (B11): a paragraph's w14:paraId is its own.
    for (const n of names.filter((x) => /^word\/[^/]+\.xml$/.test(x))) {
      const t = decodeXmlText(await read(n));
      // Review 11, finding 3 (O1): one problem per extra use, so a new copy of an old duplicate shows;
      // finding 5 (M3): the value is 8 hex digits below 80000000 (MS-DOCX ST_LongHexNumber).
      const seen = new Set<string>();
      for (const m of t.matchAll(/\s[\w.-]+:(paraId|textId)="([^"]*)"/g)) {
        if (!/^[0-9A-Fa-f]{8}$/.test(m[2]!) || parseInt(m[2]!, 16) >= 0x80000000) problems.push(`${n}: a w14:${m[1]} "${m[2]!.slice(0, 12)}" is not 8 hex digits below 80000000`);
        if (m[1] !== "paraId") continue;
        if (seen.has(m[2]!)) problems.push(`${n}: two paragraphs with one w14:paraId ${m[2]}`);
        seen.add(m[2]!);
      }
    }
    for (const [id, a] of nums) if (!abstracts.has(a)) problems.push(`w:num ${id} names a missing w:abstractNum ${a}`);
    for (const n of names) {
      if (!/^word\/[^/]+\.xml$/.test(n) || n === "word/numbering.xml") continue;
      let idx;
      try {
        idx = await xml(n);
      } catch {
        continue;
      }
      const missing = new Set(idx.elements.filter((e) => e.name === "w:numId" && e.attributes["w:val"] !== undefined && e.attributes["w:val"] !== "0" && !nums.has(e.attributes["w:val"]!)).map((e) => e.attributes["w:val"]!));
      for (const id of missing) problems.push(`${n} uses w:numId ${id}, which numbering.xml does not define`);
    }
  }

  const seen = new Set<string>([""]);
  const queue = [""];
  while (queue.length) {
    const p = queue.shift()!;
    for (const t of edges.get(p) ?? []) if (!seen.has(t)) (seen.add(t), queue.push(t));
  }
  for (const n of names) {
    if (n === "[content_types].xml" || n.endsWith(".rels") || n.endsWith("/")) continue;
    if (!seen.has(n)) problems.push(`orphan part (no relationship reaches it): ${n}`);
  }
  return problems;
}
