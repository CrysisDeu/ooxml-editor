/**
 * Cell formatting requests from the toolbar: what the user asks for, checked at
 * the boundary, and the border sides each cell of a block gets.
 */
import type { Range } from "./a1.js";
import { RefusedEdit } from "./refused.js";
import { BORDER_STYLES, H_ALIGNS, V_ALIGNS, isArgb, type AlignChange, type BorderChange, type BorderStyle, type FontChange } from "./style-xml.js";
import type { ToolbarFormat } from "./styles.js";

export interface BorderRequest {
  /** all: every cell edge; outer: the block's outline; none: clear every edge of every cell. */
  preset: "all" | "outer" | "none";
  style?: BorderStyle;
  /** ARGB, e.g. "FF000000". */
  color?: string;
}

export interface FormatRequest {
  bold?: boolean;
  italic?: boolean;
  format?: ToolbarFormat;
  font?: FontChange;
  /** ARGB, or null for no fill. */
  fill?: string | null;
  border?: BorderRequest;
  align?: AlignChange;
}

/** A CSS-style "#rrggbb" or ARGB colour as Excel's ARGB. */
export function checkColor(c: string): string {
  const s = c.replace(/^#/, "").toUpperCase();
  const argb = s.length === 6 ? "FF" + s : s;
  if (!isArgb(argb)) throw new RefusedEdit(`"${c}" is not a colour (use #RRGGBB).`);
  return argb;
}

export function checkFont(f: FontChange): FontChange {
  const out: FontChange = {};
  if (f.name !== undefined) {
    const n = f.name.trim();
    // Excel's font name limit is 31 characters.
    if (!n || n.length > 31 || /[\u0000-\u001f]/.test(n)) throw new RefusedEdit("A font name has 1 to 31 characters.");
    out.name = n;
  }
  if (f.size !== undefined) {
    if (!Number.isFinite(f.size) || f.size < 1 || f.size > 409 || Math.round(f.size * 2) !== f.size * 2) throw new RefusedEdit("A font size is 1 to 409 points, in steps of 0.5.");
    out.size = f.size;
  }
  if (f.color !== undefined) out.color = checkColor(f.color);
  if (f.underline !== undefined) out.underline = !!f.underline;
  return out;
}

export function checkAlign(a: AlignChange): AlignChange {
  if (a.horizontal !== undefined && !H_ALIGNS.includes(a.horizontal)) throw new RefusedEdit(`Unknown horizontal alignment "${a.horizontal}".`);
  if (a.vertical !== undefined && !V_ALIGNS.includes(a.vertical)) throw new RefusedEdit(`Unknown vertical alignment "${a.vertical}".`);
  if (a.indent !== undefined && (!Number.isInteger(a.indent) || a.indent < 0 || a.indent > 250)) throw new RefusedEdit("An indent is 0 to 250.");
  return { ...a, ...(a.wrap !== undefined ? { wrap: !!a.wrap } : {}) };
}

export function checkBorder(b: BorderRequest): void {
  if (!["all", "outer", "none"].includes(b.preset)) throw new RefusedEdit(`Unknown border preset "${b.preset}".`);
  if (b.style !== undefined && !BORDER_STYLES.includes(b.style)) throw new RefusedEdit(`Unknown border style "${b.style}".`);
  if (b.color !== undefined) b.color = checkColor(b.color);
}

/** The border sides cell (r, c) of `range` gets. Excel sets only the cell's own edges. */
export function bordersAt(b: BorderRequest, range: Range, r: number, c: number): BorderChange {
  if (b.preset === "none") return { left: null, right: null, top: null, bottom: null };
  const side = { style: b.style ?? "thin", ...(b.color ? { color: b.color } : {}) };
  if (b.preset === "all") return { left: side, right: side, top: side, bottom: side };
  const out: BorderChange = {};
  if (c === range.left) out.left = side;
  if (c === range.right) out.right = side;
  if (r === range.top) out.top = side;
  if (r === range.bottom) out.bottom = side;
  return out;
}
