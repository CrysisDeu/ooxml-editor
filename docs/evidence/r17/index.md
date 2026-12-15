# r17: the app in PPTX, Word and Excel on the final build

Full-page screenshots (Chromium, 1440 x 900 viewport) of `apps/demo` built from the r17 tree (base `13334b2` plus the
r17 change), taken by a Playwright script after the last code change. The keys and clicks go through the app shell's
input recorder; "inputs" is how many events the recorder logged by then. Handover: [r17](../../handover/r17.md).

| # | state | inputs | page errors |
|---|---|---|---|
| 1 | [PPTX: deck open](01.png) | 0 | 0 |
| 2 | [PPTX: editing the bold title, ' r17' typed, selected, Ctrl+B turns its bold off](02.png) | 20 | 0 |
| 3 | [PPTX: edit finished, the slide redrawn](03.png) | 21 | 0 |
| 4 | [Word: document open](04.png) | 0 | 0 |
| 5 | [Word: 'r17: ' typed at a paragraph start, part of it bold](05.png) | 19 | 0 |
| 6 | [Word: the bold undone](06.png) | 21 | 0 |
| 7 | [Excel: workbook open](07.png) | 0 | 0 |
| 8 | [Excel: editing](08.png) | 0 | 0 |
