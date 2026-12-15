import { runCases } from "../../../scripts/story-cases.mjs";
await runCases("docs/stories/xlsx.md", import.meta.url, { timeout: 120_000 });
