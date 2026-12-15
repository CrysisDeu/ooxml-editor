/** A1 references and XML text helpers. */

export interface CellAddr {
  /** 1-based. */
  row: number;
  /** 1-based. */
  col: number;
}

export function parseA1(ref: string): CellAddr | null {
  const m = /^\$?([A-Za-z]{1,3})\$?(\d{1,7})$/.exec(ref);
  if (!m) return null;
  let col = 0;
  for (const ch of m[1]!.toUpperCase()) col = col * 26 + (ch.charCodeAt(0) - 64);
  const row = Number(m[2]);
  if (row < 1 || row > 1048576 || col > 16384) return null;
  return { row, col };
}

export function colName(col: number): string {
  let s = "";
  while (col > 0) {
    const r = (col - 1) % 26;
    s = String.fromCharCode(65 + r) + s;
    col = Math.floor((col - 1) / 26);
  }
  return s;
}

export const toA1 = (a: CellAddr): string => colName(a.col) + a.row;

export interface Range {
  top: number;
  left: number;
  bottom: number;
  right: number;
}

export function parseRange(ref: string): Range | null {
  const [a, b] = ref.split(":");
  const p = parseA1(a ?? "");
  const q = b === undefined ? p : parseA1(b);
  if (!p || !q) return null;
  return { top: Math.min(p.row, q.row), left: Math.min(p.col, q.col), bottom: Math.max(p.row, q.row), right: Math.max(p.col, q.col) };
}

export const inRange = (r: Range, a: CellAddr): boolean => a.row >= r.top && a.row <= r.bottom && a.col >= r.left && a.col <= r.right;

export const rangeToA1 = (r: Range): string =>
  r.top === r.bottom && r.left === r.right ? toA1({ row: r.top, col: r.left }) : `${toA1({ row: r.top, col: r.left })}:${toA1({ row: r.bottom, col: r.right })}`;

/** Escape text for element content. */
export function escapeText(s: string): string {
  return s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}

/** Escape text for a double-quoted attribute value. */
export function escapeAttr(s: string): string {
  return escapeText(s).replace(/"/g, "&quot;");
}

export function unescapeXml(s: string): string {
  return s.replace(/&(#x[0-9a-fA-F]+|#\d+|lt|gt|amp|quot|apos);/g, (_, e: string) => {
    if (e[0] === "#") return String.fromCodePoint(e[1] === "x" ? parseInt(e.slice(2), 16) : Number(e.slice(1)));
    return ({ lt: "<", gt: ">", amp: "&", quot: '"', apos: "'" } as Record<string, string>)[e]!;
  });
}

/** Local name of a qualified XML name ("x:c" -> "c"). */
export const local = (name: string): string => name.slice(name.indexOf(":") + 1);

/**
 * Chart and pivot cache parts by name, wherever the writer put them (review 7,
 * finding 5: ClosedXML writes /pivotCache/pivotCacheDefinition1.xml at the root).
 */
export const CHART_PART = /(^|\/)charts\/chart(Ex)?[^/]*\.xml$/i;
export const PIVOT_CACHE_PART = /(^|\/)pivotCacheDefinition[^/]*\.xml$/i;
