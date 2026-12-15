/**
 * Known L11 gaps: elements the harness has no key for yet, so a save that must
 * change them cannot be declared narrowly (docs/handover/b5.md, requests H1-H3).
 *
 * A save may FAIL L11 only for these reasons, and only when an independent check
 * shows the change is confined to them:
 *  - worksheet: top-level children other than sheetData/dimension/mergeCells that
 *    differ are all in GAP_WORKSHEET (cols, conditional formatting, validation …);
 *  - styles.xml: the differing top-level lists are numFmts/fonts/cellXfs and each
 *    one only APPENDS (its original content is a byte prefix): no existing entry changed;
 *  - calcChain.xml: the only L11 problem is "duplicate keys", because the harness keys
 *    calcChain entries by cell ref alone and the same ref appears on several sheets.
 * Every other rule must PASS.
 */
import { openPackage, indexXml, type XmlIndex } from "@ooxml-editor/opc-patch";

export const GAP_WORKSHEET = new Set(["cols", "conditionalFormatting", "dataValidations", "hyperlinks", "rowBreaks", "colBreaks", "autoFilter", "sortState", "protectedRanges", "ignoredErrors", "extLst"]);
const KEYED_WORKSHEET = new Set(["sheetData", "dimension", "mergeCells"]);
const STYLE_LISTS = new Set(["numFmts", "fonts", "cellXfs"]);

export interface RuleRow {
  id: string;
  status: string;
  detail: string;
}

const local = (n: string) => n.slice(n.indexOf(":") + 1);
function top(idx: XmlIndex): Map<string, string[]> {
  const out = new Map<string, string[]>();
  for (const c of idx.children(idx.elements[0]!)) out.set(local(c.name), [...(out.get(local(c.name)) ?? []), idx.text.slice(c.start, c.end)]);
  return out;
}

/** null = no gap needed (L11 passed) or not a known gap; else a one-line reason why the L11 FAIL is the known gap. */
export async function knownGap(before: Uint8Array, after: Uint8Array, rows: readonly RuleRow[]): Promise<string | null> {
  if (rows.some((r) => r.status === "FAIL" && !r.id.startsWith("L11") && !r.id.startsWith("L10"))) return null;
  const a = await openPackage(before), b = await openPackage(after);
  const reasons: string[] = [];
  const l10 = rows.find((r) => r.id.startsWith("L10"));
  if (l10?.status === "FAIL") {
    // Value-dependent conditional formats (data bars, colour scales, icon sets) repaint
    // cells that did not change when a value they rank changes; L10 masks only the
    // changed cells. Known gap only when every differing sheet is an edited one with such a rule.
    const m = /differ: (.*?)(;|$)/.exec(l10.detail);
    if (!m) return null;
    const names = [...m[1]!.matchAll(/([^,()]+?) \(\d+\)/g)].map((x) => x[1]!.trim());
    const wbText = await a.readText("xl/workbook.xml");
    for (const n of names) {
      const sheetEl = new RegExp(`<sheet [^>]*name="${n.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")}"[^>]*r:id="([^"]+)"`).exec(wbText);
      if (!sheetEl) return null;
      const rels = await a.readText("xl/_rels/workbook.xml.rels");
      const target = new RegExp(`Id="${sheetEl[1]}"[^>]*Target="([^"]+)"|Target="([^"]+)"[^>]*Id="${sheetEl[1]}"`).exec(rels);
      const part = "xl/" + (target?.[1] ?? target?.[2] ?? "").replace(/^\/?xl\//, "");
      const ta = await a.readText(part), tb = await b.readText(part);
      if (ta === tb || !/<(\w+:)?(dataBar|colorScale|iconSet)\b/.test(ta)) return null;
    }
    reasons.push(`L10: ${names.join(", ")} repainted by value-dependent conditional formatting`);
  }
  const l11 = rows.find((r) => r.id.startsWith("L11"));
  if (!l11 || l11.status !== "FAIL") return reasons.length ? reasons.join("; ") : null;
  for (const piece of l11.detail.split("; ")) {
    const m = /^([^#]+)#([^:{+]+)[^:]*: (.*)$/.exec(piece);
    if (!m) return null;
    const [, part, , problem] = m;
    if (problem === "only declared children changed") continue;
    const ta = top(indexXml(await a.readText(part!))), tb = top(indexXml(await b.readText(part!)));
    const names = new Set([...ta.keys(), ...tb.keys()]);
    const differ = [...names].filter((n) => JSON.stringify(ta.get(n)) !== JSON.stringify(tb.get(n)));
    if (/worksheets\/sheet\d+\.xml$/.test(part!) && /changed outside its keyed children/.test(problem!)) {
      const un = differ.filter((n) => !KEYED_WORKSHEET.has(n));
      if (!un.length || un.some((n) => !GAP_WORKSHEET.has(n))) return null;
      reasons.push(`${part}: unkeyed ${un.join(", ")}`);
    } else if (/styles\.xml$/.test(part!) && /changed outside its keyed children/.test(problem!)) {
      if (differ.some((n) => !STYLE_LISTS.has(n))) return null;
      for (const n of differ) {
        const x = indexXml(await a.readText(part!)), y = indexXml(await b.readText(part!));
        const ex = x.children(x.elements[0]!).find((c) => local(c.name) === n);
        const ey = y.children(y.elements[0]!).find((c) => local(c.name) === n);
        if (!ey) return null;
        if (ex && !y.text.slice(ey.contentStart, ey.contentEnd).startsWith(x.text.slice(ex.contentStart, ex.contentEnd))) return null;
      }
      reasons.push(`${part}: appended to ${differ.join(", ")}`);
    } else if (/calcChain\.xml$/.test(part!) && /^duplicate keys/.test(problem!)) {
      reasons.push(`${part}: same cell ref on several sheets`);
    } else return null;
  }
  return reasons.length ? reasons.join("; ") : null;
}
