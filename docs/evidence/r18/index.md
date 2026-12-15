# r18: the app in PPTX, Word and Excel on the final build

Full-page screenshots (Chromium, 1440 x 900 viewport) of `apps/demo` built from the r18 tree (base `465f70c` plus the
r18 change), taken by a Playwright script after the last code change. The clicks and keys are real (mouse and keyboard
events); the verdict is the round-trip harness on the save, L14 reading the shell's input log.
Handover: [r18](../../handover/r18.md).

| # | state | verdict | page errors |
|---|---|---|---|
| 1 | [PPTX: a deck with a table](01.png) |  | 0 |
| 2 | [PPTX: a real click into table cell (row 2, column 1), End, ' r18' typed](02.png) |  | 0 |
| 3 | [PPTX: edit finished; the save's L14 compares the cell](03.png) | L14 PASS: what the 11 recorded inputs give: 1 text bodies compared, 0 not followed, 0 paragraphs not followed; 0 rules FAIL | 0 |
| 4 | [Word: document open](04.png) |  | 0 |
| 5 | [Word: a real click on the page, 'r18 ' typed, Home, '> ' typed at the line start](05.png) |  | 0 |
| 6 | [Word: the same, saved; L14 follows the click and Home](06.png) | L14 PASS: what the 14 recorded inputs give: 1 text bodies compared, 0 not followed, 0 paragraphs not followed; 0 rules FAIL | 0 |
| 7 | [Excel: workbook open](07.png) |  | 0 |
| 8 | [Excel: editing](08.png) |  | 0 |
