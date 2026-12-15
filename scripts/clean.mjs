#!/usr/bin/env node
// Remove build output before a test run. tsc -b never deletes the output of a
// source file that was removed, so a deleted test kept running from dist/
// (a9 and a10 counted 5 tests of the deleted docx-editor/test/declare.test.ts).
import fs from "node:fs";
import path from "node:path";

for (const base of ["packages", "apps"]) {
  for (const d of fs.readdirSync(base)) {
    const dir = path.join(base, d);
    fs.rmSync(path.join(dir, "dist"), { recursive: true, force: true });
    for (const f of fs.existsSync(dir) ? fs.readdirSync(dir) : []) if (f.endsWith(".tsbuildinfo")) fs.rmSync(path.join(dir, f), { force: true });
  }
}
