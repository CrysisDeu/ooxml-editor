/**
 * Headers and footers: which part (word/headerN.xml, footerN.xml) a rendered
 * header/footer instance shows, and which model content it is.
 *
 * The viewer names an instance "section:<k>:<kind>" (k = body index of the
 * model's sectionBreak that ends that section) or "<kind>" for the last
 * section; kind is default / first / even. In the XML, each w:sectPr names
 * its parts by w:headerReference / w:footerReference (type + r:id); a section
 * without a reference of a type uses the previous section's (ECMA-376 17.10.5).
 */
import { indexXml, type XmlIndex } from "@ooxml-editor/opc-patch";
import type { ModelBlock } from "./story.js";

export type HfKind = "header" | "footer";
type Kind = "default" | "first" | "even";
const KINDS: Kind[] = ["default", "first", "even"];

/** word/_rels/document.xml.rels: relationship id -> part name. */
export function readRels(idx: XmlIndex): Map<string, string> {
  const out = new Map<string, string>();
  for (const r of idx.elements.filter((e) => e.name === "Relationship")) {
    if (r.attributes["TargetMode"] === "External") continue;
    const t = r.attributes["Target"] ?? "";
    const part = t.startsWith("/") ? t.slice(1) : normalize("word/" + t);
    out.set(r.attributes["Id"] ?? "", part);
  }
  return out;
}

function normalize(p: string): string {
  const out: string[] = [];
  for (const s of p.split("/")) {
    if (s === "..") out.pop();
    else if (s && s !== ".") out.push(s);
  }
  return out.join("/");
}

/** Per section, in order: kind -> part, for headers and footers (inherited from the previous section). */
export function sectionParts(docText: string, rels: Map<string, string>): Record<HfKind, Partial<Record<Kind, string>>>[] {
  const idx = indexXml(docText);
  const out: Record<HfKind, Partial<Record<Kind, string>>>[] = [];
  let prev: Record<HfKind, Partial<Record<Kind, string>>> = { header: {}, footer: {} };
  for (const sp of idx.elements.filter((e) => e.name === "w:sectPr")) {
    // A w:sectPr inside w:sectPrChange is history, not a section.
    if (sp.parent >= 0 && idx.elements[sp.parent]!.name === "w:sectPrChange") continue;
    const cur: Record<HfKind, Partial<Record<Kind, string>>> = { header: { ...prev.header }, footer: { ...prev.footer } };
    for (const ref of idx.children(sp)) {
      const kind = ref.name === "w:headerReference" ? "header" : ref.name === "w:footerReference" ? "footer" : null;
      if (!kind) continue;
      const t = (ref.attributes["w:type"] ?? "default") as Kind;
      const part = rels.get(ref.attributes["r:id"] ?? "");
      if (part && KINDS.includes(t)) cur[kind][t] = part;
    }
    out.push(cur);
    prev = cur;
  }
  return out;
}

export interface HfInstance {
  instance: string;
  part: string;
  body: ModelBlock[];
}

interface ModelDoc {
  body: (ModelBlock & { headers?: Record<string, { body: ModelBlock[] } | null>; footers?: Record<string, { body: ModelBlock[] } | null> })[];
  headers: Record<string, { body: ModelBlock[] } | null>;
  footers: Record<string, { body: ModelBlock[] } | null>;
}

/** Part and model content of one rendered instance, or null. */
export function resolveInstance(instance: string, kind: HfKind, model: ModelDoc, sections: ReturnType<typeof sectionParts>): HfInstance | null {
  const m = /^section:(\d+):(\w+)$/.exec(instance);
  const breaks = model.body.map((b, k) => (b.type === "sectionBreak" ? k : -1)).filter((k) => k >= 0);
  let sec: number, t: Kind, content: { body: ModelBlock[] } | null | undefined;
  if (m) {
    const k = Number(m[1]);
    sec = breaks.indexOf(k);
    t = m[2] as Kind;
    content = (kind === "header" ? model.body[k]?.headers : model.body[k]?.footers)?.[t];
  } else {
    sec = breaks.length;
    t = instance as Kind;
    content = (kind === "header" ? model.headers : model.footers)[t];
  }
  const refs = sections[sec]?.[kind];
  const part = refs?.[t] ?? refs?.default;
  return part && content ? { instance, part, body: content.body } : null;
}
