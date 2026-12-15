/**
 * The package's main part, found as the editors find it: the officeDocument
 * relationship of `_rels/.rels`, not a fixed `xl/workbook.xml` (review 7,
 * finding 8: calamine writes the workbook at the package root). Its kind is
 * read from the main part's root element.
 */
import path from "node:path/posix";
import { indexXml } from "@ooxml-editor/opc-patch";

export type Kind = ".docx" | ".pptx" | ".xlsx";
const KINDS: Record<string, Kind> = { workbook: ".xlsx", presentation: ".pptx", document: ".docx" };
const local = (n: string) => n.replace(/^[\w.-]+:/, "");

/** `read` gives a part's decoded text, or null when the package has no such part. */
export async function mainPart(names: string[], read: (n: string) => Promise<string | null>): Promise<{ part: string | null; ext: Kind }> {
  let part: string | null = null;
  try {
    const rels = await read("_rels/.rels");
    const idx = rels ? indexXml(rels) : null;
    const r = idx?.elements.find((e) => local(e.name) === "Relationship" && (e.attributes.Type ?? "").endsWith("/officeDocument"));
    const t = r?.attributes.Target;
    if (t) part = t.startsWith("/") ? t.slice(1) : path.normalize(t).replace(/^\.\//, "");
    const root = part ? await read(part) : null;
    const kind = root ? KINDS[local(indexXml(root).elements[0]?.name ?? "")] : undefined;
    if (kind) return { part, ext: kind };
  } catch {
    // unreadable: guessed from the part names below
  }
  const ext: Kind = names.some((n) => n.startsWith("ppt/")) ? ".pptx" : names.some((n) => n.startsWith("xl/")) ? ".xlsx" : ".docx";
  return { part: part && names.includes(part) ? part : ext === ".xlsx" ? "xl/workbook.xml" : part, ext };
}

const WML = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

/**
 * Both texts with WordprocessingML spelled `w:` when the original binds it to
 * another prefix on its root and `w` is free in both; null when nothing to do
 * (the DOCX rules name elements as w:p, w:t, …: review 8, finding 15).
 * shortcut: the prefix is read from the root's declarations only; a part that
 * declares WordprocessingML deeper keeps its prefix (and its rules FAIL safe).
 */
export function asWPrefix(o: string, s: string): [string, string] | null {
  const m = new RegExp(`<[\\w.-]+:?[\\w.-]*[^>]*?\\sxmlns:([\\w.-]+)="${WML.replace(/[.]/g, "\\.")}"`).exec(o);
  const pre = m?.[1]?.replace(/[.]/g, "\\.");
  if (!pre || pre === "w" || /\sxmlns:w=/.test(o) || /\sxmlns:w=/.test(s)) return null;
  const re = (t: string) =>
    t.replace(new RegExp(`(</?)${pre}:`, "g"), "$1w:").replace(new RegExp(`(\\s)${pre}:(?=[\\w.-]+\\s*=)`, "g"), "$1w:").replace(new RegExp(`\\sxmlns:${pre}=`, "g"), " xmlns:w=");
  return [re(o), re(s)];
}
