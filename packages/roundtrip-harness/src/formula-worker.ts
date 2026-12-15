/**
 * The formula engine (IronCalc) in a worker thread, so a formula that crashes it (review 12,
 * finding 1: "memory access out of bounds", "Maximum call stack size exceeded") takes only this
 * worker down; formulas.ts starts a new one. Message in: formulas (text without "="); out: for
 * each, whether the engine parses it, or the crash.
 */
import { parentPort, workerData } from "node:worker_threads";
import { initSync, Model } from "@ironcalc/wasm-xlsx";

initSync({ module: workerData.module as WebAssembly.Module });
parentPort!.on("message", (formulas: string[]) => {
  try {
    const m = new Model("Sheet1", "en", "UTC", "en");
    // Far from anything the formulas name, one per row of column XFA.
    formulas.forEach((f, i) => m.setUserInput(0, i + 1, 16381, "=" + f));
    m.evaluate();
    const ok = formulas.map((_, i) => m.getFormattedCellValue(0, i + 1, 16381) !== "#ERROR!");
    m.free();
    parentPort!.postMessage({ ok });
  } catch (e) {
    // The wasm instance may be broken now: report and end this worker.
    parentPort!.postMessage({ crash: String((e as Error)?.message ?? e).slice(0, 200) });
    process.exit(1);
  }
});
