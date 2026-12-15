/** Module worker that owns one IronCalc model. Protocol: {id, op, args} -> {id, ok, result | error}. */
import init from "@ironcalc/wasm-xlsx";
import { IronCalcCore } from "./engine-core.js";

let core: IronCalcCore | null = null;

const scope = self as unknown as { onmessage: ((ev: MessageEvent) => void) | null; postMessage(message: unknown): void };
scope.onmessage = async (ev: MessageEvent) => {
  const { id, op, args } = ev.data as { id: number; op: string; args: any };
  try {
    let result: unknown;
    if (op === "open") {
      await init({ module_or_path: args.wasmUrl });
      core?.dispose();
      core = IronCalcCore.open(args.bytes, args.watch);
      result = { sheetNames: core.sheetNames, values: core.values(args.watch) };
    } else if (!core) {
      throw new Error("engine not open");
    } else if (op === "apply") result = core.apply(args.op, args.watch);
    else if (op === "replay") result = core.replay(args.ops, args.watch);
    else if (op === "content") result = core.content(args.sheet, args.ref);
    else throw new Error(`unknown op ${op}`);
    scope.postMessage({ id, ok: true, result });
  } catch (e) {
    scope.postMessage({ id, ok: false, error: String((e as Error)?.message ?? e) });
  }
};
