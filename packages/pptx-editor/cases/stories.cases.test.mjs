// Runs every case table of docs/stories/pptx.md whose marker names this file (scripts/story-cases.mjs).
// Needs the package built (dist/). OOXML_CASES=<regex> runs only the matching case ids.
import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import { runCases } from "../../../scripts/story-cases.mjs";
import { listShapes, JSON_PATH } from "./fixture-shapes.mjs";

test("fixture-shapes.json lists every text shape of the public decks (node packages/pptx-editor/cases/fixture-shapes.mjs --write)", async () => {
  assert.deepEqual(JSON.parse(fs.readFileSync(JSON_PATH, "utf8")), await listShapes());
});
await runCases("docs/stories/pptx.md", import.meta.url);
