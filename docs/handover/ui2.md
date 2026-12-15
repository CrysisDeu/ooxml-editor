# Handover ui2: closer to the Microsoft 365 web apps

Date: 2026-12-11. Repo `the repository`, branch `ui`, on top of ui1 (`b5270fa`). One local
commit, not pushed, not merged. UI only, as ui1: no source under `packages/*/src` changed; the change is
`apps/demo`, README (the not-affiliated line), two e2e lines (`docx-f3`: the table is now inserted through the grid), the e2e helper
(`apps/demo/e2e/ribbon.mjs`: it also opens a closed ribbon menu) and these docs.

Screenshots: [docs/evidence/ui2/index.md](../evidence/ui2/index.md): the 30 states of ui1, ui1 after next to ui2,
full page, same numbering, plus new states 31-36 (the table grid, a tooltip, Excel's Insert, Page Layout and
Formulas tabs, the Format menu).

## The seven asks

| # | ask | what was done |
|---|---|---|
| 1 | Excel Insert and Page Layout tabs; Formulas' real groups | **Insert**: Tables (Table), Illustrations (Pictures, Shapes), Charts (Recommended Charts), Links (Link), Comments (Comment), Text (Text Box), Excel's groups in Excel's order. **Page Layout**: Page Setup (Margins, Orientation, Size, Print Area) and Sheet Options (Gridlines View / Print, Headings View / Print; the View boxes show the sheet's own `showGridLines` / `showRowColHeaders`). The XLSX editor has none of these operations, so they are shown greyed with the tooltip "not in this editor yet"; adding them is editor work, not UI. **Formulas**: Function Library (Insert Function, AutoSum, Financial, Logical, Text, Date & Time, Lookup & Reference, Math & Trig, More Functions) and Calculation (Calculation Options, greyed: always automatic; Not Recalculated). A function from a menu starts `=NAME(` in the active cell's edit box, as typing would; AutoSum fills in `=SUM(<the numbers above, else to the left>)`; the fx button of the formula bar is Insert Function |
| 2 | Font and Size show the selection's | Excel: the active cell's font and size (`session.cellFormat`), updated on every selection change and save. Word: the font and size of the text at the caret, read from the viewer's runs of the caret's page (`collectPageRuns`, the run nearest the caret). PowerPoint: a Font box (read only: the editor cannot set a font for slide text) and the Size box show the selected or edited shape's first run (`collectSlideRuns`). Sizes not in a list are added to it |
| 3 | Word Insert > Table: the inputs said 2 × 3, the page had 3 × 3 | Not an editor bug: the boxes were the *next* table's size (default 2 × 3) and ui1's screenshot script inserted 3 × 3 through the API, so the boxes never changed. The boxes are gone from the ribbon: **Table** opens Word's grid (10 × 8; pointing shows "3x3 Table", a click inserts that size) with Insert Table… (columns, rows, OK) under it. Plain buttons, no library: Word's grid is a grid of cells, nothing a library adds. State 31 is the grid, state 13 the table it inserted (now through the ribbon) |
| 4 | Word Styles as tiles | The Styles group is a gallery of tiles, each drawn in its style (Normal, Title, Heading 1-3 greyed when the file lacks them, then the file's other paragraph styles), with Word's up / down / More buttons at its right; More opens the full list. The separate dropdown is gone |
| 5 | Tooltips with the name and shortcut | Every ribbon and title bar control has an Office-style card: the name and shortcut in bold, what it does under it, after 0.45 s of hover or on keyboard focus (`ribbon.ts`, `tipify`). The card replaces the browser's own tooltip, and its name becomes the accessible name of an icon-only button. The shortcuts shown are Microsoft's, and every one shown works: the ones the editors do not take themselves (Ctrl+S, Ctrl+F, Ctrl+H, Ctrl+L/E/R/J, Ctrl+M, Ctrl+Shift+M, Ctrl+K, Ctrl+Alt+M, Ctrl+Alt+F, Ctrl+Shift+E, Ctrl+U, Ctrl+Shift+L, Shift+F2, Shift+F3, Alt+=, Shift+F11, Page Up / Down) run the ribbon command (`main.ts` `SHORTCUTS`; only when that command is shown and enabled, never while typing in a ribbon box, the task pane or a cell). Excel's Ctrl+R stays Fill Right, as in Excel |
| 6 | Excel green selection, fill handle, green headers | The viewer's `selectionColor` is the demo's own green `#2c7a55` (see "Trademark" below); the selected cells' row and column headers are green-tinted (`--ooxml-xlsx-chrome-surface-muted`, the sheet tabs kept grey); the fill handle (`fill-handle.ts`) sits at the selection's corner: dragging it down or right selects the cells and runs Fill Down / Fill Right on release (the same command as the ribbon) |
| 7 | Other mismatches with Microsoft 365 | below |

## Mismatches found and fixed (ui1 after shots against Microsoft 365)

References: Microsoft support pages on the ribbon (for example
[Print cell gridlines](https://support.microsoft.com/en-us/excel/print-cell-gridlines) for Page Layout > Sheet
Options, Insert > Text > Text Box in
[Dynamically display the contents of a cell](https://support.microsoft.com/en-us/excel/dynamically-display-the-contents-of-a-cell-or-range-in-a-graphic-object),
Formulas > Insert Function in [Excel blog](https://techcommunity.microsoft.com/blog/excelblog/enhance-your-excel-for-the-web-experience-with-new-formula-authoring-features/3952743/replies/4009096)).

| shot | mismatch in ui1 | now |
|---|---|---|
| 20-25, 29, 30 | Excel Home's Cells group was 13 loose icons and a separate "Sheet" group (Excel has no Sheet group) | Cells: Insert ▾ (Insert Sheet Rows, Insert Sheet Columns, Insert Sheet), Delete ▾ (Delete Sheet Rows/Columns, Delete Sheet), Format ▾ (Cell Size: Row Height, AutoFit Row Height, Column Width, AutoFit Column Width; Visibility: Hide & Unhide; Organize Sheets: Rename Sheet, Move Sheet Left/Right), as Excel's menus (state 36) |
| 20-25 | Excel Home's Editing group was find and replace boxes laid out in the ribbon | Editing: AutoSum, Fill ▾ (Down, Right), Find & Select ▾ (a panel with Find what, Find Next, Replace with, Replace All, Match case, Look in formulas) |
| 20-25 | Excel's Number group had no Percent Style; Font had no Increase / Decrease Font Size | both added (Excel's size steps) |
| 20 | Before Edit workbook, Home's menu buttons looked usable | greyed until editing starts, like the rest of the ribbon |
| 11-18 | Word Home's Editing group was find and replace boxes | Editing: Find ▾ and Replace ▾, each a small panel with its boxes (Word opens the Navigation pane and the Find and Replace dialog) |
| 11-18 | Word's quick styles were half a dropdown | tiles (ask 4) |
| 13 | Word Insert's Tables group was a button and two number boxes | the grid (ask 3) |
| 1-9 | PowerPoint Home's Font group had no Font box | a Font box showing the selection's font (read only) |
| 27 | Shape Fill / Shape Outline had small icons over the colour bar | 28 px icons with the bar under them, as PowerPoint's split buttons |
| all | the ribbon's height changed with the tab | one height for every tab |
| 21, 29 | the formula bar's fx was a label | it is Insert Function, as in Excel |

Left as they are (not UI work, or a choice):
- Office collapses ribbon groups as the window narrows; here, below about 1300 px, groups wrap to a second row.
- Word's and PowerPoint's contextual tabs (Table Layout, Shape Format) stay shown in edit mode instead of appearing
  only with the caret in a table or a shape selected.
- The commands of Excel's Insert and Page Layout tabs, Calculation Options, Gridlines / Headings, and a font name for
  PowerPoint text need editor operations; they are shown greyed and say so.
- PowerPoint's Design, Transitions, Animations, Slide Show tabs, Word's Design and Mailings, Excel's Review
  Protect group: nothing in the editors.

## Trademark (conductor's addition to ui2)

- The title bar's letter tile in the vendor's colours (it looked like the app logos) is gone. In its place is our
  own badge: an outline Fluent icon (document, table, slide) and the format, "DOCX", "XLSX", "PPTX" ("OOXML" with no
  file), white on the bar.
- The accents are the demo's own, not Microsoft's brand values: DOCX `#3f51a8`, XLSX `#2c7a55`, PPTX `#a8512f`
  (ui1 used `#2b579a`, `#217346`, `#b7472a`, and `#107c41` for the selection). No vendor hex value is left in
  `apps/demo` (`grep` for them finds none).
- The UI never names Microsoft, Word, Excel or PowerPoint as the product. The only mentions left are help texts
  in error messages ("Remove the password in PowerPoint …", "Save it as .docx in Word first") and the formula
  engine note "Excel recalculates on open".
- README: a line that the project is not affiliated with, endorsed or sponsored by Microsoft.
- The ribbon layout and command names are kept.

## Found while testing, fixed in the UI

- **Slide panel drag.** The e2e "slides … drag a thumbnail" failed on the first private deck (21 slides) in two
  of three runs. It is not new: on ui1's build a direct repro (open, add, duplicate, drag the last thumbnail onto
  the first) failed 3 times in 4. Cause: with HTML drag and drop, when the panel scrolls between the press and
  the first move (the target thumbnail is scrolled into view), Chromium does not start the drag; the drop never
  comes. Two changes: thumbnails are reordered with pointer events (press, move, release over a slide; the
  release point decides; the panel scrolls near its edges; a marker shows the drop place), and thumbnails keep
  the slide's shape before they are drawn and are not rebuilt when the count is the same, so the list does not
  shift under the pointer. The same repro then passed 6 of 6. The test is unchanged.
- **Word Find and Replace.** The Find panel covered the Replace button below it (a person could not open Replace
  with Find open); the two buttons now sit side by side.

## Code

| file | what |
|---|---|
| `apps/demo/index.html` | Excel Insert, Page Layout, Formulas panels; Cells and Editing menus; Percent Style, font size steps, PowerPoint Font box, fx button; tooltip, menu, gallery, table grid and fill handle CSS; Excel's green selection and header colours |
| `apps/demo/src/ribbon.ts` | tooltips (`tipify`, `showTip`), ribbon menus (`openMenu`, `closeMenus`) |
| `apps/demo/src/docx-tools.ts` | Styles gallery tiles, the table grid, Find / Replace menus, tooltip texts with shortcuts |
| `apps/demo/src/main.ts` | Font / Size of the selection for Word and PowerPoint (`syncDocxFont`, `syncPptxFont`), the shortcut layer (`SHORTCUTS`), the selection colour, the slide panel's pointer drag (`startThumbDrag`) and stable thumbnails |
| `apps/demo/src/ribbon.ts` (badge) | the file-type badge (`BADGE`) |
| `apps/demo/src/xlsx-entry.ts` | Font / Size of the active cell, Function Library, AutoSum, Percent Style, font size steps, Sheet Options state, fill handle, menus enabled once editing starts |
| `apps/demo/src/fill-handle.ts` (new) | the fill handle |
| `apps/demo/e2e/ribbon.mjs` | opens a closed ribbon menu before a command inside it |
| `apps/demo/e2e/docx-f3.e2e.mjs` | the 2 × 3 table is inserted by the grid (`[data-r="2"][data-c="3"]`), the same size as before; assertions unchanged |

No new dependency. Icons are still `@fluentui/svg-icons` 1.1.348 (MIT); 21 more names in `src/icons.json` (109).

## Tests

| check | result |
|---|---|
| `npm test` (LibreOffice capped) | 696 tests, 695 pass, 1 fail: review 7 "findings 6, 7, 8, 13", the known L8 limit under the 4 GB cap, the same as main and ui1 |
| PPTX e2e | **107 / 107** (POI slideshow decks, the private decks) |
| DOCX e2e (with `OOXML_POI_DOCUMENT`, a fresh POI sparse clone) | **52 / 52**, none skipped |
| XLSX e2e (with `OOXML_POI`) | **408 / 408** checks, 112 saves |
| sweep smoke slice | 3 shards (`docx 1 10`, `pptx 1 8`, `xlsx 1 20`): 539 saves, **0 false alarms, 0 editor errors**, undo back every time |

## Not checked

- Real Microsoft 365 side by side (no Office here; the references are Microsoft's support pages), a real IME,
  browsers other than Chromium, touch for the fill handle.
- The fill handle's drag is not in an e2e (it runs the same Fill Down / Fill Right the e2e covers).

## Process

Temporary files under `/tmp/ui2` (TMPDIR, e2e output, the POI `test-data/document` clone, the screenshot script),
deleted at the end. LibreOffice through `timeout -k 5 120 prlimit --as=4294967296 -- soffice`. Browsers only
from these runs.
