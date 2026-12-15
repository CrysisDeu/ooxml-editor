/**
 * The recalculation engine behind one async interface, so the editor does not
 * care whether IronCalc runs in a Web Worker (browser) or in-process (Node tests).
 *
 * Every worker call has a deadline. IronCalc's loader can run for minutes on some
 * files (POI StructuredRefs-lots-with-lookups.xlsx: fromXlsx alone > 100 s, see
 * docs/handover/x5.md); on a timeout the worker is terminated and the call rejects
 * with EngineTimeout.
 */
import type { CellRefIn, EditOutcome, EngineOp } from "./engine-core.js";
import type { CellValue } from "./workbook.js";

export type { CellRefIn, EditInput, EditOutcome, EngineOp, StructSpec, InputOutcome } from "./engine-core.js";

export interface OpenOutcome {
  sheetNames: string[];
  values: Record<string, CellValue>;
}

export interface Engine {
  open(bytes: Uint8Array, watch: readonly CellRefIn[]): Promise<OpenOutcome>;
  apply(op: EngineOp, watch: readonly CellRefIn[]): Promise<EditOutcome>;
  replay(ops: readonly EngineOp[], watch: readonly CellRefIn[]): Promise<Record<string, CellValue>>;
  content(sheet: string, ref: string): Promise<string>;
  dispose(): void;
}

export class EngineTimeout extends Error {
  constructor(op: string, ms: number) {
    super(`formula engine did not finish "${op}" in ${ms} ms`);
    this.name = "EngineTimeout";
  }
}

export interface WorkerEngineOptions {
  /** Creates the module worker running engine-worker.ts (bundler-specific). */
  createWorker: () => Worker;
  /** URL of @ironcalc/wasm-xlsx/wasm_bg.wasm. */
  wasmUrl: string;
  /** Deadline for open (load + full evaluate). Default 5000 ms. */
  openTimeoutMs?: number;
  /** Deadline for one edit, replay or read. Default 3000 ms. */
  callTimeoutMs?: number;
}

type Pending = { resolve: (v: unknown) => void; reject: (e: unknown) => void; timer: ReturnType<typeof setTimeout> };

export class WorkerEngine implements Engine {
  private worker: Worker | null;
  private seq = 0;
  private readonly pending = new Map<number, Pending>();
  private dead: Error | null = null;

  constructor(private readonly opt: WorkerEngineOptions) {
    this.worker = opt.createWorker();
    this.worker.onmessage = (ev: MessageEvent) => {
      const { id, ok, result, error } = ev.data as { id: number; ok: boolean; result?: unknown; error?: string };
      const p = this.pending.get(id);
      if (!p) return;
      this.pending.delete(id);
      clearTimeout(p.timer);
      if (ok) p.resolve(result);
      else p.reject(new Error(error));
    };
    this.worker.onerror = (ev) => this.kill(new Error(`engine worker failed: ${ev.message}`));
  }

  private kill(err: Error): void {
    this.dead = err;
    this.worker?.terminate();
    this.worker = null;
    for (const p of this.pending.values()) {
      clearTimeout(p.timer);
      p.reject(err);
    }
    this.pending.clear();
  }

  private call<T>(op: string, args: unknown, ms: number): Promise<T> {
    if (this.dead || !this.worker) return Promise.reject(this.dead ?? new Error("engine disposed"));
    const id = ++this.seq;
    return new Promise<T>((resolve, reject) => {
      const timer = setTimeout(() => this.kill(new EngineTimeout(op, ms)), ms);
      this.pending.set(id, { resolve: resolve as (v: unknown) => void, reject, timer });
      this.worker!.postMessage({ id, op, args });
    });
  }

  open(bytes: Uint8Array, watch: readonly CellRefIn[]): Promise<OpenOutcome> {
    return this.call("open", { wasmUrl: this.opt.wasmUrl, bytes, watch }, this.opt.openTimeoutMs ?? 5000);
  }
  apply(op: EngineOp, watch: readonly CellRefIn[]): Promise<EditOutcome> {
    return this.call("apply", { op, watch }, this.opt.callTimeoutMs ?? 3000);
  }
  replay(ops: readonly EngineOp[], watch: readonly CellRefIn[]): Promise<Record<string, CellValue>> {
    return this.call("replay", { ops, watch }, this.opt.callTimeoutMs ?? 3000);
  }
  content(sheet: string, ref: string): Promise<string> {
    return this.call("content", { sheet, ref }, this.opt.callTimeoutMs ?? 3000);
  }
  dispose(): void {
    this.kill(new Error("engine disposed"));
  }
}
