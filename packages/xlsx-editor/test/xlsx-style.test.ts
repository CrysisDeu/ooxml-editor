// xlsx-style: the viewer fixes in scripts/patch-ooxml.mjs are applied to the installed @silurus/ooxml and
// running the script again changes nothing; the injected icon-set painter draws every set Excel has.
import { test } from "node:test";
import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import fs from "node:fs";
import path from "node:path";
import vm from "node:vm";
import { fileURLToPath } from "node:url";

const REPO = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../../../..");

test("xlsx-style: every viewer patch is in place, and a second run patches nothing", () => {
  const out = execFileSync(process.execPath, [path.join(REPO, "scripts/patch-ooxml.mjs")], { encoding: "utf8" });
  const lines = out.trim().split("\n");
  assert.ok(lines.length >= 11, out);
  for (const line of lines) assert.match(line, /, 0 patched, \d+ already patched$/, line);
});

test("xlsx-style: the icon-set painter draws each set's every icon and declines an unknown set", () => {
  const src = fs.readFileSync(path.join(REPO, "scripts/ooxml-patches/cf-icon.js"), "utf8");
  const sandbox: Record<string, unknown> = {};
  vm.runInNewContext(`${src}\nthis.draw = __oxeCfIcon;`, sandbox);
  const draw = sandbox.draw as (ctx: unknown, name: string, index: number, x: number, y: number, sz: number) => boolean;
  const calls: string[] = [];
  const ctx = new Proxy({}, {
    get: (_t, k) => (k === "roundRect" ? undefined : (...a: unknown[]) => void calls.push(String(k) + a.length)),
    set: () => true,
  });
  const sets = { 3: ["3Arrows", "3ArrowsGray", "3Flags", "3TrafficLights1", "3TrafficLights2", "3Signs", "3Symbols", "3Symbols2", "3Stars", "3Triangles"],
    4: ["4Arrows", "4ArrowsGray", "4RedToBlack", "4Rating", "4TrafficLights"], 5: ["5Arrows", "5ArrowsGray", "5Rating", "5Quarters", "5Boxes"] };
  for (const [n, names] of Object.entries(sets)) {
    for (const name of names) {
      for (let i = 0; i < Number(n); i++) {
        calls.length = 0;
        assert.equal(draw(ctx, name, i, 0, 0, 16), true, `${name} ${i}`);
        assert.ok(calls.some((c) => c.startsWith("fill") || c.startsWith("stroke")), `${name} ${i} paints nothing`);
      }
    }
  }
  assert.equal(draw(ctx, "NoIcons", 0, 0, 0, 16), false);
  assert.equal(draw(ctx, "7Unknown", 0, 0, 0, 16), false);
});
