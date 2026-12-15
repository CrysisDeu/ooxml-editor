/**
 * Drag a column header's right edge (or a row header's bottom edge) to resize it, as in
 * Excel. The viewer has no header hit test, so the header band is found from the first
 * cell below (or right of) the pointer: `getCellAt` is null on headers.
 */
import type { XlsxViewer } from "@silurus/ooxml/xlsx";
import { toA1 } from "./a1.js";

/** Excel's column width for a pixel width at 100 %: (px - 5) / max digit width (7 px for the default font), in 1/100. */
export const widthFromPx = (px: number) => Math.max(0.01, Math.trunc(((px - 5) / 7) * 100 + 0.5) / 100);
/** Points for a pixel height at 100 % (96 dpi). */
export const heightFromPx = (px: number) => Math.max(0.25, Math.round(px * 0.75 * 4) / 4);

const EDGE = 5;

interface Hit {
  axis: "col" | "row";
  index: number;
  /** Viewport pixel start of the column (row) being resized and its current size. */
  start: number;
  size: number;
}

export class ResizeDrag {
  private drag: (Hit & { from: number; line: HTMLDivElement }) | null = null;

  constructor(
    private readonly viewer: XlsxViewer,
    private readonly host: HTMLElement,
    private readonly root: HTMLElement,
    signal: AbortSignal,
    private readonly done: (axis: "col" | "row", index: number, size: number) => void,
  ) {
    const opt = { signal, capture: true };
    // Pointer events: the viewer cancels pointerdown, which suppresses the mouse events after it.
    host.addEventListener("pointerdown", (e) => this.down(e), opt);
    host.addEventListener("pointermove", (e) => this.hover(e), opt);
    document.addEventListener("pointermove", (e) => this.move(e), { signal, capture: true });
    document.addEventListener("pointerup", (e) => this.up(e), { signal, capture: true });
  }

  stop(): void {
    this.drag?.line.remove();
    this.drag = null;
  }

  /** The column or row edge under the pointer, if it is on a header edge. */
  hit(x: number, y: number): Hit | null {
    const v = this.viewer;
    if (v.getCellAt(x, y)) return null;
    const c = v.canvasElement.getBoundingClientRect();
    if (x < c.left || x > c.right || y < c.top || y > c.bottom) return null;
    for (let d = 1; d <= 80; d += 2) {
      const below = v.getCellAt(x, y + d);
      if (below) {
        for (const col of [below.col, below.col - 1]) {
          if (col < 1) continue;
          const r = v.getCellViewportRect(toA1({ row: below.row, col }));
          if (r && Math.abs(c.left + r.x + r.width - x) <= EDGE) return { axis: "col", index: col, start: c.left + r.x, size: r.width };
        }
        return null;
      }
      const right = v.getCellAt(x + d, y);
      if (right) {
        for (const row of [right.row, right.row - 1]) {
          if (row < 1) continue;
          const r = v.getCellViewportRect(toA1({ row, col: right.col }));
          if (r && Math.abs(c.top + r.y + r.height - y) <= EDGE) return { axis: "row", index: row, start: c.top + r.y, size: r.height };
        }
        return null;
      }
    }
    return null;
  }

  private hover(e: MouseEvent): void {
    if (this.drag || e.buttons) return;
    const h = this.hit(e.clientX, e.clientY);
    this.host.style.cursor = h ? (h.axis === "col" ? "col-resize" : "row-resize") : "";
  }

  private down(e: PointerEvent): void {
    if (e.button !== 0) return;
    const h = this.hit(e.clientX, e.clientY);
    if (!h) return;
    e.preventDefault();
    e.stopPropagation();
    const line = document.createElement("div");
    line.className = "xlsx-resize-guide";
    const box = this.root.getBoundingClientRect();
    Object.assign(line.style, h.axis === "col"
      ? { position: "absolute", top: "0", bottom: "0", width: "0", borderLeft: "1px dashed #1a73e8", left: `${e.clientX - box.left}px`, pointerEvents: "none", zIndex: "20" }
      : { position: "absolute", left: "0", right: "0", height: "0", borderTop: "1px dashed #1a73e8", top: `${e.clientY - box.top}px`, pointerEvents: "none", zIndex: "20" });
    this.root.append(line);
    this.drag = { ...h, from: h.axis === "col" ? e.clientX : e.clientY, line };
  }

  private move(e: PointerEvent): void {
    const d = this.drag;
    if (!d) return;
    e.stopPropagation();
    const box = this.root.getBoundingClientRect();
    const at = Math.max(d.start + 2, d.axis === "col" ? e.clientX : e.clientY);
    if (d.axis === "col") d.line.style.left = `${at - box.left}px`;
    else d.line.style.top = `${at - box.top}px`;
  }

  private up(e: PointerEvent): void {
    const d = this.drag;
    if (!d) return;
    e.stopPropagation();
    this.stop();
    const at = d.axis === "col" ? e.clientX : e.clientY;
    if (Math.abs(at - d.from) < 2) return;
    const px = Math.max(2, d.size + (at - d.from)) / (this.viewer.getScale() || 1);
    this.done(d.axis, d.index, d.axis === "col" ? widthFromPx(px) : heightFromPx(px));
  }
}
