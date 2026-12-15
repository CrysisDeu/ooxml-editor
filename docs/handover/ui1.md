# Handover ui1: one Office-style shell for the three formats

Date: 2026-12-11. Repo `the repository`, branch `ui` from `860f9c3` (a24). One local
commit, not pushed, not merged. UI only: no source under `packages/*/src` changed (save layer, checks L1-L13, XSD,
allow list, keys and the editors' declarations are untouched); the change is `apps/demo` (page, shell, toolbar
wiring), the e2e selectors (`apps/demo/e2e`, `packages/xlsx-editor/e2e`), one demo devDependency and these docs.

Screenshots: [docs/evidence/ui1/index.md](../evidence/ui1/index.md), 30 states, full page, before (main) and
after (this branch) side by side.

## What the demo looks like now

Modelled on the Microsoft 365 web apps (Word, Excel, PowerPoint for the web), with Microsoft's command names and
group placement:

| part | what it is |
|---|---|
| title bar | the app's colour (Word blue, Excel green, PowerPoint orange) and letter, the Quick Access Toolbar (Save, Undo, Redo), the file name, "Editing" / "Viewing", Open; XLSX: Edit workbook until editing starts |
| ribbon | tabs, then groups of icon buttons with the group name under them, tooltips with the shortcut. Large buttons (icon over name) for the main command of a group, small ones in rows of up to three |
| status bar | after the document: the status line (`#status`, same texts as before) and, for PPTX, "Slide n of m" with previous / next |
| PPTX | slide thumbnail panel on the left (drag to reorder, as before), the slide, the Notes pane under it. Above 1180 px the panel and the slide scroll on their own and the page itself does not scroll, as in PowerPoint |
| DOCX | pages on the grey canvas; the Revisions, Comments and Footnotes lists open in a task pane on the right that sits beside the pages (before, a fixed panel covered the right end of the toolbar) |
| XLSX | formula bar (Name Box + contents, below), column and row headers in Excel's grey, darker for the selected cells' headers, the viewer's grid lines and sheet tabs at the bottom |
| view only | the same shell; only groups and tabs that do not edit stay (PPTX View: previous / next slide; XLSX View: Zoom In, Zoom Out, 100%; DOCX: no tab is left, the ribbon row is hidden). `?mode=view` still loads no editing code (the view-only e2e checks pass) |

Tabs per format (a tab shows only when it has a group for the open format and mode):

| format | tabs and groups |
|---|---|
| PowerPoint | Home (Slides: New Slide, Layout, Duplicate, Delete · Font: Font Size, B, I, U, Font Color · Paragraph: Bullets, Line Spacing, Align Left/Center/Align Right/Justify · Drawing: Text Box, Shapes) · Insert (Images: Pictures · Illustrations: Shapes · Text: Text Box) · View (Slides: Previous, Next · Show: Notes) · Shape Format (Shape Styles: Shape Fill, Shape Outline · Accessibility: Alt Text · Arrange: Bring to Front, Send to Back, Duplicate, Delete) |
| Word | Home (Font: Font, Font Size, B, I, U, Text Highlight Color, Font Color · Paragraph: Bullets, Decrease/Increase Indent, Line and Paragraph Spacing, the four alignments · Styles: the quick styles gallery and the file's styles list · Editing: Find, previous / next, Replace, Replace All, Match case) · Insert (Pages: Page Break · Tables: Table, rows × columns · Illustrations: Pictures, width, Alt Text · Links: Link, Remove Link) · Layout (Paragraph: Spacing Before / After) · References (Footnotes: Insert Footnote, Show Notes) · Review (Comments: New Comment, Show Comments · Tracking: Track Changes, Show Markup, user name, Reviewing Pane) · Table Layout (Rows & Columns: Delete Row/Column, Insert Above/Below/Left/Right · Merge: Merge Cells, Split Cells · Cell Size: Width) |
| Excel | Home (Clipboard: Format Painter · Font: Font, Font Size, B, I, U, Borders, Line Style, Line Color, Fill Color, No Fill, Font Color · Alignment: Top/Middle/Bottom Align, Wrap Text, Align Left/Center/Align Right/Justify, Decrease/Increase Indent, Merge, Unmerge · Number: Number Format · Cells: Insert/Delete Sheet Rows and Columns, Row Height, AutoFit Row Height, Column Width, AutoFit Column Width, Hide & Unhide · Sheet: Insert, Rename, Delete, Move Left/Right · Editing: Find, Find Next, Match case, Look in formulas, Replace, Replace All, Fill Down, Fill Right) · Formulas (Calculation: Not Recalculated, shows the list of cells the engine kept) · Data (Sort & Filter: Sort A to Z, Sort Z to A, My data has headers, Filter, Filter by Values, Clear · Data Tools: Data Validation) · Review (Notes) · View (Window: Freeze Panes, Freeze Top Row, Freeze First Column, Unfreeze Panes · Zoom) |

Not offered because the editors have no such operation (adding one is not UI work): a font name for PPTX text,
PowerPoint's Design / Transitions, Word's Page Layout margins and orientation, Excel's Insert and Page Layout tabs,
Excel's Show Formulas. Word's and PowerPoint's contextual tabs (Table Layout, Shape Format) are always shown in
edit mode rather than only when the caret is in a table or a shape is selected.

Commands that were plain selects and are now buttons, as in Office: PPTX, DOCX and XLSX horizontal alignment,
XLSX vertical alignment, the DOCX table commands. Menus that are menus in Office too (Borders, Line Style, Hide &
Unhide, Freeze Panes, Bullets, Line Spacing, Shapes, Layout, Text Highlight Color) are a ribbon button with the
platform's own select menu laid over it, so keyboard and screen readers get the native control; their entries
carry Microsoft's names ("All Borders", "Freeze Top Row", "Rectangle: Rounded Corners", …). The option values are
unchanged.

### The formula bar (`apps/demo/src/fbar.ts`, viewer bundle)

- Name Box: the active cell; type a cell or range (`B3`, `A1:C4`, `$A$1`) and Enter selects and scrolls to it
  (view-only too); anything else puts the active cell back.
- Contents: in view-only mode the viewer's own reading (a formula with its `=`, else the shown text), read only.
  Once editing starts, the XLSX entry hands it `session.contentFor` and `ui.commit(sheet, ref, text, 1, 0)` (the
  same call typing in the cell makes, `xlsx-entry.ts` `formulaSource`): Enter saves and moves down, Esc puts the
  content back, leaving the bar keeps what was typed. Enter while an IME is composing is left to the IME.
- It refreshes on the viewer's selection and sheet change and on every status line change (each save, undo, redo
  says so there).

## Code

| file | what |
|---|---|
| `apps/demo/index.html` | the shell: title bar, tabs, one panel per tab, groups per format (`data-for`), formula bar, status bar, CSS. Every existing control id is kept, so `main.ts`, `xlsx-entry.ts` and the tests reach them as before |
| `apps/demo/src/ribbon.ts` (new) | icons, tab switching (click, arrow keys, Home/End; a tab click keeps the focus where it is, so an open text box and the IME stay), which tabs a format and mode offer, moving the shared B / I / U into the open format's Font group, colour bars, the sticky chrome and status bar heights |
| `apps/demo/src/fbar.ts` (new) | the formula bar above |
| `apps/demo/src/docx-tools.ts` | the same DOCX controls and calls, put into the ribbon slots (`data-slot`) of their Word tab; alignment and table commands as buttons; quick styles gallery; task pane titles |
| `apps/demo/src/main.ts` | `setFormat` instead of `body.dataset.format`; the PPTX tools switch (`pptxTools`), alignment buttons, the Insert tab's second Shapes / Text Box, View tab buttons, formula bar and zoom; **fix**: after deleting the last slide the demo drew a slide index past the end (`Slide index 2 out of range`, found while taking the before shots); `draw` now clamps it |
| `apps/demo/src/xlsx-entry.ts` | alignment buttons, Formulas > Not Recalculated, `formulaSource` |
| `apps/demo/src/icons.json`, `virtual.d.ts`, `build.mjs` | the icon list; the build inlines those SVGs into `main.js` and fails when `index.html` names an icon that is not listed |
| `apps/demo/e2e/ribbon.mjs` (new) | `rb(page).click(sel)` etc.: clicks the tab holding `sel` when it is not shown, then does what `page.click(sel)` did |

Keyboard and IME: no editor key handling changed. The focus rules per format are the old ones (PPTX tool buttons
keep the focus while a text box is open, DOCX buttons always, XLSX buttons take it so an open cell input commits);
the ribbon tabs never take it.

## Library

`@fluentui/svg-icons` **1.1.348**, MIT, Microsoft (github.com/microsoft/fluentui-system-icons), exact-pinned as a
devDependency of `apps/demo`. Fluent UI System Icons are the icon set of the Microsoft 365 apps, so the commands
look like their Office counterparts; it is maintained (published 2026-12-09) and has no dependencies. Only the 88
icons in `src/icons.json` (20 px regular) end up in the build, as strings in `main.js`. No UI framework was added:
the shell is plain HTML and CSS around the existing controls.

## Tests

The e2e assertions are unchanged. What changed in the tests is how they reach a control:

- every `page.click/selectOption/fill/check/uncheck/press("#id")` became `rb(page).…("#id")` (clicks the ribbon tab
  first when needed; a no-op for controls outside the ribbon); `locator("#xfill").fill(v)` became
  `rb(page).fill("#xfill", v)`;
- the selects that became buttons: `selectOption("#xhalign", v)` → `click("#xhalign-<v>")`, the same for `#xvalign`,
  `#dx-align` and `#dx-table` (`#dx-tbl-<v>`), PPTX `#align` → `#align-ctr`.

| check | result |
|---|---|
| `npm test` (with `OOXML_CHROMIUM`, LibreOffice capped) | 696 tests, 695 pass, 1 fail: review 7 "findings 6, 7, 8, 13", the known L8 limit under the 4 GB cap ([a24](a24.md)); the same as main |
| story coverage (`check-stories`, first step of `npm test`) | pass |
| PPTX e2e (`npm run e2e`, POI slideshow decks, the private decks) | **107 / 107** |
| DOCX e2e (`npm run e2e:docx`) | **52 / 52** (51 in the run, plus `docx-poi` run again with `OOXML_POI_DOCUMENT` from a fresh POI clone: 5 / 5) |
| XLSX e2e (`packages/xlsx-editor/e2e/run.mjs`, with `OOXML_POI`) | **408 / 408** checks, 112 saves |
| sweep smoke slice (3 shards: `docx 0 10`, `pptx 0 8`, `xlsx 0 20`) | docx 9 files / 302 saves, pptx 3 / 118, xlsx 4 / 96: **516 saves, 0 false alarms, 0 editor errors**, undo back to the original every time |

Two failures on the way, both fixed in the UI: the Font Size box of PPTX stayed disabled (the enable list missed a
select that is itself a tool), and with 19-53 slides the thumbnail drag failed because the status bar, at the end
of a page one line taller than the window, covered the bottom of the slide panel; the PPTX panes now fill the
window and scroll on their own.

## Not checked

- Real Office side by side, a real IME, other browsers (Chromium only), touch.
- Narrow windows: below 1180 px the slide panel goes under the slide, as before; below about 1300 px the Excel
  Home tab's groups wrap to a second row instead of collapsing as Office does.
- The `apps/demo/e2e/record-*.mjs` evidence scripts of earlier rounds were not updated (not part of any gate).

## Process

Everything temporary was under `/tmp/ui1` (npm `TMPDIR`, the before worktree at `860f9c3`, e2e output, a POI
`test-data/document` sparse clone, the screenshot script) and was deleted at the end. LibreOffice ran through
`timeout -k 5 120 prlimit --as=4294967296 -- soffice`. Browsers were only the ones these runs started.
