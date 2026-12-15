/**
 * The HTML editing box laid over one shape. It shows the model's text (one
 * <div> per paragraph, one <span> per run or atom) and maps DOM selections
 * to model positions and back. It never edits the DOM on its own: the
 * editor applies every input to the model and calls render() again.
 */
import { attrOf } from "./xml-text.js";
import { itemLength, type Body, type Pos } from "./txbody.js";

export interface OverlayGeometry {
  /** Shape frame in CSS px relative to the stage. */
  left: number;
  top: number;
  width: number;
  height: number;
  rotation: number; // degrees
  /** CSS px per EMU. */
  scale: number;
  /** Font the viewer used for this shape's first run, and its size in CSS px. */
  font?: string;
  fontPx?: number;
  /** "bold" / "italic" taken from the viewer's resolved font, which includes inherited styles. */
  fontWeight?: string;
  fontStyle?: string;
  /** Where the viewer drew the first line inside the shape (CSS px); beats bodyPr defaults, which may be inherited. */
  textLeft?: number;
  textTop?: number;
  /** A table cell's margins (EMU) and anchor (a:tcPr), which a cell uses instead of its bodyPr. */
  insets?: { l: number; r: number; t: number; b: number };
  anchor?: string;
  label?: string;
}

const EMU_PER_PT = 12700;

export class Overlay {
  readonly el: HTMLDivElement;
  private body: Body | null = null;
  private geo: OverlayGeometry;

  constructor(stage: HTMLElement, geo: OverlayGeometry) {
    this.geo = geo;
    const el = document.createElement("div");
    el.className = "ooxml-edit-box";
    el.contentEditable = "true";
    el.spellcheck = false;
    el.setAttribute("role", "textbox");
    el.setAttribute("aria-multiline", "true");
    el.setAttribute("aria-label", geo.label ?? "Shape text");
    Object.assign(el.style, {
      position: "absolute",
      boxSizing: "border-box",
      left: `${geo.left}px`,
      top: `${geo.top}px`,
      width: `${geo.width}px`,
      minHeight: `${geo.height}px`,
      transform: geo.rotation ? `rotate(${geo.rotation}deg)` : "",
      transformOrigin: "center",
      outline: "2px solid #2563eb",
      background: "rgba(255,255,255,0.92)",
      color: "#111",
      whiteSpace: "pre-wrap",
      overflowWrap: "break-word",
      display: "flex",
      flexDirection: "column",
      cursor: "text",
      zIndex: "10",
    } satisfies Partial<CSSStyleDeclaration>);
    stage.appendChild(el);
    this.el = el;
  }

  destroy(): void {
    this.el.remove();
  }

  render(body: Body): void {
    this.body = body;
    const g = this.geo;
    const emu = (v: string | undefined, d: number) => (v === undefined ? d : Number(v)) * g.scale;
    const bp = body.bodyPr;
    const ins = g.insets;
    Object.assign(this.el.style, {
      paddingLeft: `${g.textLeft ?? (ins ? ins.l * g.scale : emu(attrOf(bp, "lIns"), 91440))}px`,
      paddingRight: `${ins ? ins.r * g.scale : emu(attrOf(bp, "rIns"), 91440)}px`,
      paddingTop: `${g.textTop ?? (ins ? ins.t * g.scale : emu(attrOf(bp, "tIns"), 45720))}px`,
      paddingBottom: `${ins ? ins.b * g.scale : emu(attrOf(bp, "bIns"), 45720)}px`,
      justifyContent: { ctr: "center", b: "flex-end" }[g.anchor ?? attrOf(bp, "anchor") ?? "t"] ?? "flex-start",
      fontFamily: g.font ? `${g.font}, sans-serif` : "sans-serif",
      fontSize: `${g.fontPx ?? 18 * EMU_PER_PT * g.scale}px`,
      lineHeight: "1.2",
      fontWeight: g.fontWeight ?? "normal",
      fontStyle: g.fontStyle ?? "normal",
    });
    const fontScaleAttr = /<a:normAutofit\b[^>]*fontScale="(\d+)"/.exec(bp)?.[1];
    const fontScale = fontScaleAttr ? Number(fontScaleAttr) / 100000 : 1;
    this.el.replaceChildren(
      ...body.paras.map((p, pi) => {
        const div = document.createElement("div");
        div.dataset.p = String(pi);
        div.style.textAlign = { ctr: "center", r: "right", just: "justify", dist: "justify" }[attrOf(p.pPr, "algn") ?? "l"] ?? "left";
        p.items.forEach((it, ii) => {
          const span = document.createElement("span");
          span.dataset.i = String(ii);
          const rPr = it.rPr;
          const sz = attrOf(rPr, "sz");
          if (sz) span.style.fontSize = `${(Number(sz) / 100) * EMU_PER_PT * g.scale * fontScale}px`;
          const b = attrOf(rPr, "b"), i = attrOf(rPr, "i");
          if (b) span.style.fontWeight = b === "1" || b === "true" ? "bold" : "normal";
          if (i) span.style.fontStyle = i === "1" || i === "true" ? "italic" : "normal";
          const u = attrOf(rPr, "u");
          if (u && u !== "none") span.style.textDecoration = "underline";
          if (it.kind === "r") {
            if (it.text) span.append(document.createTextNode(it.text));
            else return; // an empty run holds no caret; its format lives in the model
          } else {
            span.contentEditable = "false";
            span.className = "atom";
            if (it.tag === "a:br") span.append(document.createElement("br"));
            else {
              span.textContent = it.text || "\u25A1";
              span.style.background = "rgba(37,99,235,0.12)";
            }
          }
          div.append(span);
        });
        if (!div.textContent && !div.querySelector("br")) div.append(Object.assign(document.createElement("br"), { className: "filler" }));
        return div;
      }),
    );
  }

  // ---------- DOM <-> model ----------

  private paraOf(node: Node): HTMLElement | null {
    let n: Node | null = node;
    while (n && n !== this.el) {
      if (n instanceof HTMLElement && n.dataset.p !== undefined) return n;
      n = n.parentNode;
    }
    return null;
  }

  /** Model offset of the item that a span stands for, counted in its paragraph. */
  private offsetOfItem(pi: number, ii: number): number {
    const items = this.body!.paras[pi]!.items;
    let o = 0;
    for (let k = 0; k < ii; k++) o += itemLength(items[k]!);
    return o;
  }

  posFromDom(node: Node, offset: number): Pos {
    const body = this.body!;
    if (node === this.el) {
      const pi = Math.min(offset, body.paras.length - 1);
      return offset >= body.paras.length ? { p: pi, o: paraLen(body, pi) } : { p: pi, o: 0 };
    }
    const div = this.paraOf(node);
    if (!div) return { p: 0, o: 0 };
    const pi = Number(div.dataset.p);
    if (node === div) {
      const spans = [...div.children].slice(0, offset).filter((c): c is HTMLElement => c instanceof HTMLElement && c.dataset.i !== undefined);
      const last = spans[spans.length - 1];
      return { p: pi, o: last ? this.offsetOfItem(pi, Number(last.dataset.i)) + itemLength(body.paras[pi]!.items[Number(last.dataset.i)]!) : 0 };
    }
    let span: Node | null = node;
    while (span && !(span instanceof HTMLElement && span.dataset.i !== undefined)) span = span.parentNode;
    if (!span) return { p: pi, o: 0 };
    const ii = Number((span as HTMLElement).dataset.i);
    const start = this.offsetOfItem(pi, ii);
    const it = body.paras[pi]!.items[ii]!;
    if (it.kind === "atom") return { p: pi, o: start + (offset > 0 ? 1 : 0) };
    return { p: pi, o: start + (node.nodeType === Node.TEXT_NODE ? offset : offset > 0 ? it.text.length : 0) };
  }

  domFromPos(pos: Pos): { node: Node; offset: number } {
    const div = this.el.children[pos.p] as HTMLElement | undefined;
    if (!div) return { node: this.el, offset: this.el.childNodes.length };
    const items = this.body!.paras[pos.p]!.items;
    const spans = [...div.children].filter((c): c is HTMLElement => c instanceof HTMLElement && c.dataset.i !== undefined);
    let fallback: { node: Node; offset: number } = { node: div, offset: 0 };
    for (let k = 0; k < spans.length; k++) {
      const s = spans[k]!;
      const ii = Number(s.dataset.i);
      const it = items[ii]!;
      const start = this.offsetOfItem(pos.p, ii);
      const end = start + itemLength(it);
      const childIndex = [...div.childNodes].indexOf(s);
      if (it.kind === "r" && pos.o >= start && pos.o <= end && s.firstChild) return { node: s.firstChild, offset: pos.o - start };
      if (pos.o >= end) fallback = { node: div, offset: childIndex + 1 };
      else if (pos.o <= start) return k === 0 ? { node: div, offset: 0 } : fallback;
    }
    return fallback;
  }

  getSelection(): { a: Pos; b: Pos } | null {
    const sel = document.getSelection();
    if (!sel || sel.rangeCount === 0 || !this.el.contains(sel.anchorNode)) return null;
    const r = sel.getRangeAt(0);
    return { a: this.posFromDom(r.startContainer, r.startOffset), b: this.posFromDom(r.endContainer, r.endOffset) };
  }

  rangeToModel(r: StaticRange | Range): { a: Pos; b: Pos } {
    return { a: this.posFromDom(r.startContainer, r.startOffset), b: this.posFromDom(r.endContainer, r.endOffset) };
  }

  setSelection(a: Pos, b: Pos = a): void {
    const s = this.domFromPos(a), e = this.domFromPos(b);
    const sel = document.getSelection();
    if (!sel) return;
    const r = document.createRange();
    r.setStart(s.node, s.offset);
    r.setEnd(e.node, e.offset);
    sel.removeAllRanges();
    sel.addRange(r);
  }
}

function paraLen(body: Body, pi: number): number {
  return body.paras[pi]!.items.reduce((n, it) => n + itemLength(it), 0);
}
