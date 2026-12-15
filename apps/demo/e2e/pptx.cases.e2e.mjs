// Runs the browser case tables of docs/stories/pptx.md (keyboard shortcuts, ribbon commands) in
// Chromium on the public fixtures (scripts/story-cases.mjs; words in pptx-keys.handlers.mjs).
//   npm run build && node --test apps/demo/e2e/pptx.cases.e2e.mjs      (OOXML_CHROMIUM, OOXML_CASES=<regex>)
import { runCases } from "../../../scripts/story-cases.mjs";

await runCases("docs/stories/pptx.md", import.meta.url, { timeout: 90_000 });
