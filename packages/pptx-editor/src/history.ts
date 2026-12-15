import type { Pos } from "./txbody.js";
import type { PartValue } from "./deck.js";

/** A shape's paragraph op log: each current paragraph's original key (null = new) and the original keys touched. */
export interface ParaOps {
  keys: (number | null)[];
  touched: number[];
}

export interface HistoryEntry {
  part: string;
  slide: number;
  shapeId: string;
  before: string;
  after: string;
  selBefore: Pos;
  selAfter: Pos;
  /** Typing in a row merges into one entry. */
  kind: "type" | "other";
  at: number;
  /** The shape's paragraph op log before and after (text edits only), restored by undo / redo. */
  ops?: { key: string; before: ParaOps | undefined; after: ParaOps };
  /** A package action (slides, pictures, paste): every part it touched, before and after (null = absent). */
  changes?: { name: string; before: PartValue; after: PartValue }[];
  /** Slide to show after redo (undo shows `slide`). */
  showAfter?: number;
  /** Review 13, finding 4: the expected slide order (r:ids) before and after a slide operation. */
  order?: { before: string[] | null; after: string[] };
}

const MERGE_MS = 1000;

/** Undo/redo over whole-part text snapshots. */
export class History {
  private done: HistoryEntry[] = [];
  private undone: HistoryEntry[] = [];
  /** Entries that undo can step back through. */
  get depth(): number {
    return this.done.length;
  }

  push(e: HistoryEntry): void {
    const last = this.done[this.done.length - 1];
    if (last && e.kind === "type" && last.kind === "type" && last.part === e.part && last.shapeId === e.shapeId && e.at - last.at < MERGE_MS && last.after === e.before) {
      last.after = e.after;
      last.selAfter = e.selAfter;
      if (last.ops && e.ops) last.ops.after = e.ops.after;
      last.at = e.at;
    } else this.done.push(e);
    this.undone = [];
  }
  undo(): HistoryEntry | undefined {
    const e = this.done.pop();
    if (e) this.undone.push(e);
    return e;
  }
  redo(): HistoryEntry | undefined {
    const e = this.undone.pop();
    if (e) this.done.push(e);
    return e;
  }
  get canUndo(): boolean {
    return this.done.length > 0;
  }
  get canRedo(): boolean {
    return this.undone.length > 0;
  }
}
