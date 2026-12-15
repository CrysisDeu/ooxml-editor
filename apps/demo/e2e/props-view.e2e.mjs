// PR-46 (docs/stories/properties.md): in view-only mode (?mode=view) no input loads editing code.
// fast-check draws a public fixture (DOCX, XLSX, PPTX) and a sequence of clicks, double-clicks and
// keys a person might try; after them the page has requested none of the editing bundles
// (editor.js, docx-editor.js, xlsx-editor.js, the engine worker, a split chunk), shows no edit box
// and has no editor. At least 200 sequences, fixed seed.
//   npm run build && node --test apps/demo/e2e/props-view.e2e.mjs     (OOXML_CHROMIUM)
import { test, before, after } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import fc from "fast-check";
import { chromium } from "playwright-core";
import { startServer } from "../server.mjs";
import { FIX } from "./helpers.mjs";

const SEED = Number(process.env.OOXML_FC_SEED ?? 20261214);
const RUNS = process.env.OOXML_FC_QUICK ? Number(process.env.OOXML_FC_QUICK) : Math.max(200, Number(process.env.OOXML_FC_RUNS ?? 200));
const FILES = fs.readdirSync(FIX).filter((f) => /\.(docx|xlsx|pptx)$/.test(f)).sort();
const EDIT_CODE = (p) => /^\/(editor|docx-editor|xlsx-editor|xlsx-engine-worker)\.js$/.test(p) || p.startsWith("/chunks/") || p === "/ironcalc.wasm";
const KEYS = ["Enter", "Delete", "Backspace", "Control+B", "Control+Z", "Control+Y", "Control+D", "Control+M", "Control+S", "Control+V", "Control+X", "F2", "Tab", "Escape", "ArrowRight", "Control+Enter", "Shift+F11", "Alt+="];

let server, browser, base;
before(async () => {
  server = await startServer(0);
  base = `http://127.0.0.1:${server.address().port}/`;
  browser = await chromium.launch({ executablePath: process.env.OOXML_CHROMIUM });
});
after(async () => {
  await browser?.close();
  server?.close();
});

const step = fc.oneof(
  fc.record({ k: fc.constantFrom("click", "dblclick"), x: fc.integer({ min: 5, max: 95 }), y: fc.integer({ min: 5, max: 95 }) }),
  fc.record({ k: fc.constant("key"), key: fc.constantFrom(...KEYS) }),
  fc.record({ k: fc.constant("type"), text: fc.constantFrom("a", "中文", "1", "=SUM(A1)") }),
);

test("PR-46 view-only: no click or key loads editing code, opens an edit box or makes an editor", { timeout: 1_800_000 }, async () => {
  await fc.assert(
    fc.asyncProperty(fc.constantFrom(...FILES), fc.array(step, { minLength: 1, maxLength: 6 }), async (file, steps) => {
      const page = await browser.newPage({ viewport: { width: 1200, height: 900 } });
      const seen = [];
      page.on("request", (r) => {
        const u = new URL(r.url());
        if (u.origin === new URL(base).origin) seen.push(u.pathname);
      });
      try {
        await page.goto(base + "?mode=view");
        await page.setInputFiles("#pick", path.join(FIX, file));
        await page.waitForFunction(() => window.__demo?.pres || window.__docx?.doc || window.xlsxDemo?.viewer, null, { timeout: 60_000 });
        // Clicks anywhere in the window, the toolbar included: in view mode nothing there may load editing code.
        for (const s of steps) {
          if (s.k === "key") await page.keyboard.press(s.key);
          else if (s.k === "type") await page.keyboard.type(s.text);
          else await page.mouse[s.k]((1200 * s.x) / 100, (900 * s.y) / 100);
        }
        await page.waitForTimeout(150); // a handler that loads code on input would have asked by now
        assert.deepEqual(seen.filter(EDIT_CODE), [], `${file} ${JSON.stringify(steps)}`);
        assert.equal(await page.locator(".ooxml-edit-box, .docx-ime, .xlsx-cell-input").count(), 0, "an edit box");
        assert.deepEqual(await page.evaluate(() => [window.__demo?.editor ?? null, window.__docx?.editor ?? null, window.xlsxDemo?.editor ?? null]), [null, null, null]);
      } finally {
        await page.close();
      }
    }),
    { seed: SEED, numRuns: RUNS, endOnFailure: !process.env.OOXML_FC_SHRINK },
  );
});
