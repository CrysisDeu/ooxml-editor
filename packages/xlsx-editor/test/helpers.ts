import fs from "node:fs";
import { initSync } from "@ironcalc/wasm-xlsx";
import { IronCalcCore, type CellRefIn, type EngineOp } from "../src/engine-core.js";
import type { Engine, OpenOutcome } from "../src/engine.js";
import { createRequire } from "node:module";

const require = createRequire(import.meta.url);
let inited = false;

/** IronCalc in-process, for Node tests (the browser uses WorkerEngine). */
export class InProcessEngine implements Engine {
  private core: IronCalcCore | null = null;
  constructor() {
    if (!inited) {
      initSync({ module: fs.readFileSync(require.resolve("@ironcalc/wasm-xlsx/wasm_bg.wasm")) });
      inited = true;
    }
  }
  async open(bytes: Uint8Array, watch: readonly CellRefIn[]): Promise<OpenOutcome> {
    this.core = IronCalcCore.open(bytes, watch);
    return { sheetNames: this.core.sheetNames, values: this.core.values(watch) };
  }
  async apply(op: EngineOp, watch: readonly CellRefIn[]) {
    return this.core!.apply(op, watch);
  }
  async replay(ops: readonly EngineOp[], watch: readonly CellRefIn[]) {
    return this.core!.replay(ops, watch);
  }
  async content(sheet: string, ref: string) {
    return this.core!.content(sheet, ref);
  }
  dispose() {
    this.core?.dispose();
    this.core = null;
  }
}

/** The upstream MIT specimens are vetted fixtures in the repo; OOXML_UPSTREAM points at a clone instead. */
export const UPSTREAM = process.env.OOXML_UPSTREAM;
export const CORPUS = UPSTREAM ? `${UPSTREAM}/packages/xlsx/public/corpus` : new URL("../../../opc-patch/test/fixtures", import.meta.url).pathname;
/** Apache POI test-data/spreadsheet (Apache-2.0), cloned outside the repo by the XLSX spike. */
export const POI = process.env.OOXML_POI ?? new URL("../../../../../ooxml-spikes/xlsx/ext/poi/test-data/spreadsheet", import.meta.url).pathname;
export const REPO_FIXTURES = new URL("../../../opc-patch/test/fixtures/", import.meta.url).pathname;

export const read = (p: string) => new Uint8Array(fs.readFileSync(p));
export const exists = (p: string) => fs.existsSync(p);
