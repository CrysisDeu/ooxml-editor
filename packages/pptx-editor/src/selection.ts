/**
 * The selection frame: a box with eight handles over one shape. Dragging the
 * box moves it, dragging a handle resizes it. The frame only moves itself while
 * the pointer is down; on release it reports the new box (CSS px) and the
 * editor writes it to the XML and re-renders.
 */
export interface FrameBox {
  left: number;
  top: number;
  width: number;
  height: number;
}

export interface FrameOptions {
  rotation: number;
  movable: boolean;
  resizable: boolean;
  /** Shown as the frame's title when it cannot move, e.g. "inside a rotated group". */
  note?: string;
  onMove(dx: number, dy: number): void;
  onResize(dir: string, dx: number, dy: number): void;
  /** A press and release without movement (used to enter text editing). */
  onClick(clientX: number, clientY: number): void;
}

const HANDLES = ["nw", "n", "ne", "e", "se", "s", "sw", "w"] as const;
const DRAG_PX = 3;

export class SelectionFrame {
  readonly el: HTMLDivElement;
  private box: FrameBox;

  constructor(stage: HTMLElement, box: FrameBox, private readonly opt: FrameOptions) {
    this.box = { ...box };
    const el = document.createElement("div");
    el.className = "ooxml-selection";
    el.dataset.movable = String(opt.movable);
    if (opt.note) el.title = opt.note;
    Object.assign(el.style, {
      position: "absolute",
      boxSizing: "border-box",
      outline: `1.5px ${opt.movable ? "solid" : "dashed"} #2563eb`,
      cursor: opt.movable ? "move" : "default",
      zIndex: "9",
      transform: opt.rotation ? `rotate(${opt.rotation}deg)` : "",
      touchAction: "none",
    } satisfies Partial<CSSStyleDeclaration>);
    if (opt.resizable) {
      for (const h of HANDLES) {
        const k = document.createElement("div");
        k.className = "ooxml-handle";
        k.dataset.handle = h;
        const x = h.includes("w") ? "0%" : h.includes("e") ? "100%" : "50%";
        const y = h.includes("n") ? "0%" : h.includes("s") ? "100%" : "50%";
        Object.assign(k.style, {
          position: "absolute", left: x, top: y, width: "9px", height: "9px", margin: "-5px 0 0 -5px",
          background: "#fff", border: "1.5px solid #2563eb", borderRadius: "2px", boxSizing: "border-box",
          cursor: `${{ nw: "nwse", se: "nwse", ne: "nesw", sw: "nesw", n: "ns", s: "ns", e: "ew", w: "ew" }[h]}-resize`,
        } satisfies Partial<CSSStyleDeclaration>);
        el.append(k);
      }
    }
    el.addEventListener("pointerdown", (e) => this.down(e));
    stage.append(el);
    this.el = el;
    this.place(this.box);
  }

  destroy(): void {
    this.el.remove();
  }

  /** Move the frame without reporting (arrow-key nudges show here before the write). */
  place(b: FrameBox): void {
    this.box = { ...b };
    Object.assign(this.el.style, { left: `${b.left}px`, top: `${b.top}px`, width: `${b.width}px`, height: `${b.height}px` });
  }

  get current(): FrameBox {
    return { ...this.box };
  }

  private down(e: PointerEvent): void {
    if (e.button !== 0) return;
    e.preventDefault();
    e.stopPropagation();
    const handle = (e.target as HTMLElement).dataset.handle;
    const start = { x: e.clientX, y: e.clientY };
    const from = { ...this.box };
    let moved = false;
    this.el.setPointerCapture(e.pointerId);
    const move = (ev: PointerEvent) => {
      const dx = ev.clientX - start.x, dy = ev.clientY - start.y;
      if (!moved && Math.hypot(dx, dy) < DRAG_PX) return;
      moved = true;
      if (handle && this.opt.resizable) this.place(resized(from, handle, dx, dy));
      else if (!handle && this.opt.movable) this.place({ ...from, left: from.left + dx, top: from.top + dy });
    };
    const up = (ev: PointerEvent) => {
      this.el.removeEventListener("pointermove", move);
      this.el.removeEventListener("pointerup", up);
      this.el.removeEventListener("pointercancel", up);
      const dx = ev.clientX - start.x, dy = ev.clientY - start.y;
      if (!moved) return this.opt.onClick(ev.clientX, ev.clientY);
      if (handle && this.opt.resizable) this.opt.onResize(handle, dx, dy);
      else if (!handle && this.opt.movable) this.opt.onMove(dx, dy);
    };
    this.el.addEventListener("pointermove", move);
    this.el.addEventListener("pointerup", up);
    this.el.addEventListener("pointercancel", up);
  }
}

function resized(b: FrameBox, dir: string, dx: number, dy: number): FrameBox {
  let { left, top, width, height } = b;
  const min = 4;
  if (dir.includes("w")) {
    const nl = Math.min(left + dx, left + width - min);
    width += left - nl;
    left = nl;
  }
  if (dir.includes("e")) width = Math.max(min, width + dx);
  if (dir.includes("n")) {
    const nt = Math.min(top + dy, top + height - min);
    height += top - nt;
    top = nt;
  }
  if (dir.includes("s")) height = Math.max(min, height + dy);
  return { left, top, width, height };
}
