/**
 * Excel's fill handle: the small square at the bottom-right corner of the selection. Dragging it down
 * or right selects the cells to fill and, on release, runs Fill Down or Fill Right (the same command
 * as the ribbon and Ctrl+D / Ctrl+R: the top row, or the left column, is copied into the rest). Part
 * of the XLSX editor bundle, so view-only mode has no handle.
 */
import type { XlsxViewer } from "@silurus/ooxml/xlsx";

type Box = { top: number; left: number; bottom: number; right: number };

export function mountFillHandle(o: { viewer: XlsxViewer; root: HTMLElement; fill: (dir: "down" | "right") => Promise<unknown> }): () => void {
  const { viewer, root } = o;
  const h = document.createElement("div");
  h.className = "xlsx-fill-handle";
  h.title = "Fill handle: drag down or right to fill the cells";
  root.append(h);
  let raf = 0;
  let last = "";
  let drag: { from: Box; to: Box } | null = null;

  /** The single block selected (cells), or null. */
  const block = (): Box | null => {
    const st = viewer.selectionState;
    const a = st?.areas.length === 1 ? st.areas[0] : null;
    if (!a) return null;
    if (a.kind === "cells") return { top: a.top, left: a.left, bottom: a.bottom, right: a.right };
    return null;
  };
  const place = () => {
    const b = drag?.to ?? block();
    const r = b ? viewer.getCellViewportRect({ row: b.bottom, col: b.right }) : null;
    if (!b || !r || r.width <= 0) return void (h.style.display = "none");
    const c = viewer.canvasElement.getBoundingClientRect();
    const box = root.getBoundingClientRect();
    const x = c.left - box.left + r.x + r.width;
    const y = c.top - box.top + r.y + r.height;
    // Hidden once the corner scrolls out of the grid (under the headers or past the edge).
    const inside = x > c.left - box.left + 30 && y > c.top - box.top + 18 && x < c.right - box.left && y < c.bottom - box.top;
    h.style.display = inside ? "block" : "none";
    h.style.left = `${x - 4}px`;
    h.style.top = `${y - 4}px`;
  };
  const tick = () => {
    const off = viewer.getViewportOffset();
    const b = drag?.to ?? block();
    const key = `${viewer.sheetIndex}|${off.x}|${off.y}|${viewer.getScale()}|${JSON.stringify(b)}|${root.clientWidth}x${root.clientHeight}`;
    if (key !== last) {
      last = key;
      place();
    }
    raf = requestAnimationFrame(tick);
  };
  tick();

  h.addEventListener("pointerdown", (e) => {
    const from = block();
    if (!from || e.button !== 0) return;
    e.preventDefault();
    e.stopPropagation();
    h.setPointerCapture(e.pointerId);
    drag = { from, to: { ...from } };
  });
  h.addEventListener("pointermove", (e) => {
    if (!drag) return;
    const cell = viewer.getCellAt(e.clientX, e.clientY);
    if (!cell) return;
    const { from } = drag;
    // Down or right, whichever the pointer went further past the block; Excel's handle does one at a time.
    const down = cell.row - from.bottom;
    const right = cell.col - from.right;
    drag.to = down >= right && down > 0 ? { ...from, bottom: cell.row } : right > 0 ? { ...from, right: cell.col } : { ...from };
    const t = drag.to;
    viewer.setSelection(`${a1(t.top, t.left)}:${a1(t.bottom, t.right)}`);
  });
  const end = () => {
    if (!drag) return;
    const { from, to } = drag;
    drag = null;
    if (to.bottom > from.bottom) void o.fill("down");
    else if (to.right > from.right) void o.fill("right");
  };
  h.addEventListener("pointerup", end);
  h.addEventListener("pointercancel", () => (drag = null));
  return () => {
    cancelAnimationFrame(raf);
    h.remove();
  };
}

function a1(row: number, col: number): string {
  let s = "";
  for (let n = col; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return `${s}${row}`;
}
