// IronCalc in a Node worker thread for scripts/sweep.mjs, speaking engine-worker.ts's protocol
// ({id, op, args} -> {id, ok, result | error}), so the sweep's XLSX sessions get the browser's
// deadlines (WorkerEngine: 5 s open, 3 s per call; review 8, finding 16).
import fs from "node:fs";
import path from "node:path";
import { createRequire } from "node:module";
import { parentPort } from "node:worker_threads";

const R = path.resolve(path.dirname(new URL(import.meta.url).pathname), "..");
const require = createRequire(R + "/packages/xlsx-editor/package.json");
const { initSync } = await import(require.resolve("@ironcalc/wasm-xlsx"));
const { IronCalcCore } = await import(R + "/packages/xlsx-editor/dist/src/engine-core.js");
initSync({ module: fs.readFileSync(require.resolve("@ironcalc/wasm-xlsx/wasm_bg.wasm")) });

let core = null;
parentPort.on("message", ({ id, op, args }) => {
  try {
    let result;
    if (op === "open") {
      core?.dispose();
      core = IronCalcCore.open(args.bytes, args.watch);
      result = { sheetNames: core.sheetNames, values: core.values(args.watch) };
    } else if (!core) throw new Error("engine not open");
    else if (op === "apply") result = core.apply(args.op, args.watch);
    else if (op === "replay") result = core.replay(args.ops, args.watch);
    else if (op === "content") result = core.content(args.sheet, args.ref);
    else throw new Error(`unknown op ${op}`);
    parentPort.postMessage({ id, ok: true, result });
  } catch (e) {
    parentPort.postMessage({ id, ok: false, error: String(e?.message ?? e) });
  }
});
