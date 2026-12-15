/**
 * Review 11, finding 4 (V8) and review 12, finding 1: which formulas the formula engine the XLSX
 * editor ships (IronCalc, the same exact-pinned package) cannot parse (it evaluates them to
 * #ERROR!, which Excel has no such value for; it also gives it for a few calls it does not take,
 * which is why the caller compares against the original) or crashes on. The engine runs in a
 * worker thread (formula-worker.ts): a crash ends that worker only, the next batch gets a new
 * one, and the batch that crashed is asked again in halves until each crashing formula is named.
 * shortcut: a formula with "[" (an external workbook or a structured table reference) is not
 * asked, since the engine does not read those (formula-grammar.ts still checks it); upgrade when it does.
 */
import fs from "node:fs";
import { createRequire } from "node:module";
import { Worker } from "node:worker_threads";

export type EngineVerdict = "ok" | "unparsable" | "crash";

let module: WebAssembly.Module | null = null;
let worker: Worker | null = null;
const verdict = new Map<string, EngineVerdict>();
/** A batch that takes longer than this gives no verdict (a full-column lookup can be slow). */
const DEADLINE_MS = 30_000;

function start(): Worker {
  module ??= new WebAssembly.Module(fs.readFileSync(createRequire(import.meta.url).resolve("@ironcalc/wasm-xlsx/wasm_bg.wasm")));
  const w = new Worker(new URL("./formula-worker.js", import.meta.url), { workerData: { module } });
  w.unref();
  return w;
}

type Reply = { ok: boolean[] } | { crash: string } | { timeout: true };
function ask(formulas: string[]): Promise<Reply> {
  const w = (worker ??= start());
  return new Promise((resolve) => {
    const done = (r: Reply) => {
      clearTimeout(timer);
      w.off("message", onMessage).off("error", onError).off("exit", onExit);
      if (!("ok" in r)) {
        void w.terminate();
        if (worker === w) worker = null;
      }
      resolve(r);
    };
    const onMessage = (r: Reply) => done(r);
    const onError = (e: Error) => done({ crash: String(e?.message ?? e).slice(0, 200) });
    const onExit = () => done({ crash: "the formula engine stopped" });
    const timer = setTimeout(() => done({ timeout: true }), DEADLINE_MS);
    timer.unref();
    w.on("message", onMessage).on("error", onError).on("exit", onExit);
    w.postMessage(formulas);
  });
}

async function settle(formulas: string[]): Promise<void> {
  if (!formulas.length) return;
  const r = await ask(formulas);
  if ("ok" in r) formulas.forEach((f, i) => verdict.set(f, r.ok[i] ? "ok" : "unparsable"));
  else if ("crash" in r) {
    if (formulas.length === 1) verdict.set(formulas[0]!, "crash");
    else {
      const h = formulas.length >> 1;
      await settle(formulas.slice(0, h));
      await settle(formulas.slice(h));
    }
  }
  // A timeout gives no verdict: the formulas are not asked again in this process.
  else formulas.forEach((f) => verdict.set(f, "ok"));
}

/** The engine's verdict on each formula (text without "="); formulas with "[" are "ok" unasked. */
export async function engineVerdicts(formulas: readonly string[]): Promise<Map<string, EngineVerdict>> {
  await settle([...new Set(formulas)].filter((f) => !verdict.has(f) && !f.includes("[")));
  return new Map(formulas.map((f) => [f, verdict.get(f) ?? "ok"]));
}
