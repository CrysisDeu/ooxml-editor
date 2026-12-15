// Runs every case table of docs/stories/docx.md whose marker names this file (scripts/story-cases.mjs),
// in Chromium (OOXML_CHROMIUM) on the demo. Needs the build. OOXML_CASES=<regex> runs only the matching case ids.
import { runCases } from "../../../scripts/story-cases.mjs";

await runCases("docs/stories/docx.md", import.meta.url, { timeout: 120_000 });
