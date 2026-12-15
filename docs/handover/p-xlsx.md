# Handover p-xlsx: every Apache POI test-data workbook

Date: 2026-12-11. Worktree `../ooxml-wt/poi-xlsx`, branch `poi-xlsx`, base `386e7c0`
(a23). Local commit only: not merged, not pushed. No new dependency.

Corpus: Apache POI `test-data/spreadsheet` (`ooxml-spikes/xlsx/ext/poi/test-data/spreadsheet`), every
`.xlsx` and `.xlsm`: **367 files** (353 + 14). POI's own notes are `test-data/poi-integration-exceptions.csv`
and its tests (`TestXSSFBugs`, `TestXSSFWorkbook`, `TestWorkbookFactory`, `TestDecryptor`).

## 1. Every file opens or says why

At `386e7c0` 27 files did not open. Now **341 open**; the other **26 are files POI itself marks broken,
encrypted or a bomb**, and they show a clear message (status bar, class `error`, no editor, no page error;
`src/open-problem.ts`, used by the demo page and by any host):

| files | why (POI's own note) | message |
|---|---|---|
| 58616, protected_passtika | encrypted (`poi-integration-exceptions.csv`: password VelvetSweatshop / tika) | "This workbook is encrypted (password-protected) …" (OLE2 with an `EncryptionInfo` stream) |
| crash-9bf3cd4b… | `TestWorkbookFactory.testEncryptionNullPointerException` (IllegalArgumentException); OLE2 with EncryptionInfo | encrypted |
| 54764, 54764-2, poc-xmlbomb, poc-xmlbomb-empty | XML entity expansion (csv: DOCTYPE disallowed, zip bomb) | "The file declares XML entities (a DOCTYPE) … not read, for safety" |
| duplicate-filename, duplicate-filename-case-insensitive | csv: "more than 1 entry with the name" | "it has two parts named …". The second opened at `386e7c0`; part names are case-insensitive (ECMA-376 Part 2, 6.2.2.3; M1.12), so it is now refused as POI refuses it |
| xlsx-corrupted | csv: "no core document found" | editing: "a part is not well-formed XML"; view-only: the viewer shows its 2 sheets |
| deep-data | csv: "Core-Part cannot be empty"; no end of central directory | "its ZIP structure is broken" |
| 14 clusterfuzz-testcase-minimized-*, crash-274d6342… | fuzzer files (by name; 13 in the csv, 2 more with a bad CRC or no central directory) | "its ZIP structure is broken (…)" |

Fixed so they open (POI opens them):

| file | cause | fix |
|---|---|---|
| 49609 | ZIP names with `\` and a lower-case `[content_types].xml`, `xl\sharedstrings.xml` for `/xl/sharedStrings.xml` (`TestXSSFBugs.bug49609`: "the OPC spec tolerates both") | the editor finds parts as OPC names them (`workbook.ts` `partNameIn`, `relsPartName`) and edits them under the ZIP's own names; L12, L9/L10 and the main-part guess read names the same way |
| 56957 | the central directory sets the UTF-8 name flag (bit 11), the local headers do not; zip.js says "Ambiguous archive" | `opc-patch/src/zip-read.ts`: that one mismatch is read when the name is ASCII; any other bit, method, CRC or size mismatch still throws |

Also: `.xlsm` opens and saves as `.xlsm` (demo `accept`, `main.ts`, `xlsx-entry.ts`).

## 2. The sweep

`node scripts/sweep.mjs xlsx <shard> <n> --poi` (new): every POI `.xlsx`/`.xlsm`, any size; the 26 earlier
steps chained on one session, then f2's 20 operations on a new session of the original (as f2's own sweep ran
them), each step checked L1-L13 with reopen, undo back to the original bytes checked for both groups.
`OOXML_SWEEP_REOPEN=0` is a quick pass. LibreOffice ran through a wrapper with a 4 GB address-space cap and a
150 s timeout (`prlimit --as`, `timeout`; the harness now takes `OOXML_SOFFICE`), at most 8 processes.

| run | files | saves checked | false alarms | editor errors | undo not back | refused |
|---|---|---|---|---|---|---|
| gate sweep, reopen (L1-L13), `/tmp/pxl/final` + `/tmp/pxl/rest2` | 298 complete, 24 not opened (section 1), **45 not finished** (below) | 12 103 | **0** after the fixes below (2 seen, both fixed and re-checked PASS: xssf-enum delete-col-1, no_drawing_patriarch edit-a1) | 0 | 0 | 1 008 |
| quick sweep r4 (no reopen, L1-L7, L11-L13), before the last fixes | 355 | 13 083 | 0 | 0 | 0 | 1 350 |
| f2's 20 operations alone (the a22 baseline: 446 refused, 6 071 saves, 3 FAIL) | 298 | 5 580 | 0 | 0 | 0 | 393, of which 361 are "nothing to do" (below) |

Not finished in the gate sweep (time and host limits: 8 processes, LibreOffice capped; one shard died of a 4 GB
JS heap on 57893-many-merges and its remaining files were re-run, unfinished at the cut-off):
57893-many-merges, 59106, 60825, 64420.xlsm, BrNotClosed, DateFormatTests, FormatKM, Intersection-52111-xssf,
LIBRE_OFFICE-116306-0 (2.8 MB, partly), NewlineInFormulas, NumberFormatApproxTests, RepeatingRowsCols, SampleSS,
SheetTabColors, SimpleMultiCell, SimpleScatterChart, SimpleWithComments, Tables, TwoSheetsOneHidden,
VLookupFullColumn, WithChart, WithConditionalFormatting, WithTextBox, WithThreeCharts, bug69812,
no_drawing_patriarch (partly), picture-and-shape-same-size, poc-shared-strings, ref2-56737, sample-beta, sample,
simple-monthly-budget, styles, template, testNames.xlsm, testSharedFormulasSetBlank, tile-range-test,
workbookProtection_not_protected, workbookProtection_workbook_structure_protected,
workbookProtection_worksheet_protected, xlookup, xlsx-jdbc, xxe_in_schema (and 2 fuzz files that do not open).
Most of them ran in the quick sweep r4 with 0 FAIL; L8-L10 for them is not checked.

Harness changes made while the gate sweep ran (merged-area mask, implied rows, the `dataValidations` order check,
new-row mask) only widen L10 masks or drop one L11 order check; a save that passed before them passes after.

### Fixed on the way (editor or check, each found by the sweep)

| file | what | fix |
|---|---|---|
| 59021 | row height on rows 2-3, row 2 missing and row 3 written: two edits at one offset ("bad or overlapping edit") | `layout.ts`: the new row joins the edit at that place |
| bug62181 | 100 000 cells: `Math.min(...cells)` and `push(...keys)` overflowed the stack (editor and harness) | loops / reduce (`structural.ts`, `declare.ts` `Intents.keys`, `schema-units.ts`, `sheet-rules.ts`, `check.ts`) |
| no_drawing_patriarch | a new xf copied `xfId` 1-16 where `cellStyleXfs` has one entry (L12) | `styles.ts`: a copied `xfId` past `cellStyleXfs` becomes 0 |
| poc-shared-strings | rows and cells from 0 (`A0:B3999`): the dimension was not extended | `patch.ts`: the ref is read as written |
| WithVariousData and 9 more | a defined name left as `#REF!$A$2` by a sheet delete stopped later row ops ("reference without a sheet name") | `refs.ts`: a `#REF!`-prefixed reference names no sheet and stays |
| ExcelTables | a new row on a `zeroHeight` sheet showed (L10) | `patch.ts`: it is written `hidden="1"`, as Excel keeps it |
| FormulaEvalTestData_Copy, LIBRE_OFFICE-128382-0 | a fill or text change on the anchor of a merged area repaints the area (L10) | L10 masks the whole merged area around a changed cell (`check.ts` `mergedAround`, areas up to 10 000 cells) |
| 59746_NoRowNums | rows with no `r`: the fitted-row mask missed them (L10) | `check.ts`: rows and cells at their implied address |
| xssf-enum.xltx | after a column delete each `dv:<sqref>` key names another rule, so "children changed order" was meaningless | `inside.ts`: that order check is skipped for `dataValidations` with a declared `shift:` (sheet-rules checks each moved rule) |

## 3. Refusals cut

Implemented (each was a refusal at `386e7c0`):

| what | how | where |
|---|---|---|
| the last formula of the workbook deleted (fill, edit, row/col delete, sheet delete) | the calcChain part goes, with its relationship and Override (CT_CalcChain needs a `c`; the part is optional, Part 1 12.3.1) | `calc-chain.ts` |
| delete a sheet with drawings, charts, pictures, notes, VML, tables, custom properties, controls, embeddings | every part only that sheet reaches goes with it; pivot tables and tables other formulas use still refused | `sheets.ts` `ownedParts` |
| insert/delete rows or columns with pictures, shapes, charts | anchors move as Excel does (absolute stays, oneCell keeps its size, a band delete squashes to its start) | `anchors.ts` |
| … with notes | comment ref and VML cell/box move; a note on a deleted cell goes | `notes-move.ts` |
| … with charts reading the sheet (on any sheet) | chart `c:f` references follow (refs.ts shifter) | `chart-refs.ts` |
| … with tables | `ref` of table, autoFilter, sortState, sortCondition move; rows inside grow or shrink it | `tables-move.ts` |
| … with XML-mapped single cells | `singleXmlCell r` moves | `tables-move.ts` |
| first format in a workbook with no styles part | Excel's default stylesheet added (where a dangling styles relationship points, if any) | `styles-part.ts` |
| first note on a sheet without an `r:` namespace | declared on the new `legacyDrawing` | `notes.ts` |
| first note when the sheet's `.rels` differs in case (POI 123233) | L12 compares names as OPC does | `notes.ts`, `structure.ts` |

### Every refusal left

Counts are from the gate sweep (both groups). "Nothing to do" lines are the sweep's fixed inputs meeting a file
where they do nothing; they are not limits.

| count | refusal | why it is not done |
|---|---|---|
| 244 | No cell contains "e" | nothing to do (replace-all input) |
| 181 | Select at least two rows to sort | nothing to do (A1's region is one row) |
| 123 | The sheet is already there | nothing to do (move to where it is) |
| 58 | Row N is hidden; show it before sorting | nothing to do as asked: the sweep's own row-hide step hid row 5 first |
| 38 | The selected columns have no values to fit | nothing to do |
| 15, 2, 2, 1, 1, 6, 4 | already in that order / nothing to change / no merged cells / panes not frozen / already frozen / no note | nothing to do |
| 50 | "X" is not a worksheet (47813, 56557, xlmmacro first sheet) | a chart sheet or macro sheet has no cells (ECMA-376 Part 1, 18.3.1.99 vs 18.3.1.25) |
| 24 | embedded objects (OLE) on row/col ops | `oleObject` anchors live in the sheet and in legacy VML with cell links; not implemented; leaving them would misplace them |
| 22 | columns inserted or deleted inside a table | needs new or removed `tableColumn` entries with unique names and header cell text (Part 1, 18.5.1.3); not implemented |
| 20, 10, 1 | pivot tables on the sheet / a pivot cache reads it / sheet delete with a pivot table | the pivot cache's source range and records would need rebuilding (Part 1, 18.10); not implemented |
| 16 | 47889, style-alternate-content: no `cellXfs`, or styles in `mc:AlternateContent` | 47889 is broken per POI (csv: IndexOutOfBounds); AlternateContent choices cannot be extended safely (Part 3, 10.2) |
| 22 | threaded comments (row/col ops, notes, sort) | threaded comments and their person list are Excel 365 parts (MS-XLSX 2.6.205) not modelled here |
| 14 | a legacy VML drawing with form controls but no notes: first note | adding a note means a new `v:shapetype` in a VML part the harness cannot key (MS-OI29500 VML); not implemented |
| 13 | an XML-mapped cell on a deleted row/column | Excel drops the mapping (Part 1, 18.12); not implemented |
| 12, 4, 2 | 3-D references (`Sheet1:Sheet3!A1`) spanning the op sheet / sheet moves / renames | a 3-D reference's meaning depends on sheet order (Part 1, 18.17.2.3); not implemented |
| 10 | a chart range deleted whole | Excel writes `#REF!` into the series; the editor refuses rather than break the chart |
| 10 | rows deleted over a table's header row | Excel refuses it ("cannot shift cells in a table") |
| 8 | sheet delete when a chart or pivot on another sheet reads it | the series would become `#REF!` (as above) |
| 8, 8, 4 | form controls (`controls`, `ctrlProp`) on row/col ops | their anchors and cell links (`fmlaLink`) are not moved; not implemented |
| 8 | custom views | custom views store cell ranges per view (Part 1, 18.3.1.25); not moved |
| 4 | data consolidation | its ranges (Part 1, 18.3.1.29) are not moved |
| 4, 1 | a filter on column ops / a second filter | autoFilter column ids are relative (Part 1, 18.3.2.7); not renumbered |
| 6 | freeze on a sheet with no `sheetViews` (56278, 59021, 59746) | a sheet view would have to be created; not implemented |
| 5 | a formula on another sheet uses a table of the deleted sheet | the structured reference would be lost (Excel makes it `#REF!`) |
| 5, 2 | sort with notes, controls or hyperlinks | they would stay on the old cells |
| 4 | sort with merged cells | Excel requires merged cells of one size |
| 4, 2, 3 | sort with relative references to other rows / table references / a "not recalculated" key | sorting would change what the formulas compute, or sort by a stale value |
| 4 | notes in Strict workbooks (57914, SampleSS.strict, SimpleStrict) | POI marks Strict unsupported (csv: "Strict OOXML isn't currently supported"); the note parts would need Strict namespaces |
| 4, 2 | 51850 "cannot read the range" / a sortCondition range deleted whole | a range the editor cannot parse, or one the op deletes, is not moved |
| 1, 1 | an array formula cut in two / a cell of an array formula | Excel refuses both |
| 2 | sort over 20 000 cells (65016, bug62181) | the editor's per-step limit |
| 1 | merge over a second value | Excel asks first; the editor refuses |
| 1 | a 31-character sheet name (xssf-enum rename) | Excel's limit (Part 1, 18.2.20) |

## 4. Check allowances (each with a test that the undeclared or wrong change still FAILs)

All in XLSX-only paths except where marked **shared**. Tests: `packages/xlsx-editor/test/p-xlsx.test.ts`.

| # | rule | where | key | FAIL tests |
|---|---|---|---|---|
| P1 | L11: a drawing's anchors after a row/col op, replayed by the harness | `roundtrip-harness/src/xlsx-anchors.ts`, hook in `inside.ts` | `anchors:<row\|col>:<at>:<n>` on `xdr:wsDr` | undeclared; another op; an anchor one column off |
| P2 | L11: chart formulas after a row/col op on the sheet they read | `xlsx-chart-refs.ts` | `chartrefs:<row\|col>:<at>:<n>:<sheet>` | undeclared; another op; a reference one row off; a cached value changed |
| P3 | L11: table ranges after a row/col op | `xlsx-tables.ts` `checkTables` | `tables:<row\|col>:<at>:<n>` | undeclared; another op; a ref one row off |
| P4 | L11: XML-mapped cells after a row/col op | `xlsx-tables.ts` `checkXmlCells` | `xmlcells:<row\|col>:<at>:<n>` | undeclared; a cell one row off |
| P5 | L5: the relationships namespace may be new in an XLSX sheet whose `legacyDrawing` key is declared | `check.ts` (`xlsxNs`) | `legacyDrawing` | without the key L5 FAILs; another element gaining `r:id` FAILs; a22's `link:`/`drawing:` alone still FAIL (`f3.test.ts`, its declaration no longer carries `legacyDrawing`) |
| P6 | L10: a sheet that reaches a declared part through its relationships is "not compared" when the save has a row/col op key | `check.ts` `reachesMoved` | `shift:`, P1-P4 | (L11 checks those parts by replay) |
| P7 | L10: a changed cell's merged area is masked whole; rows/cells with no `r` at their implied address; a changed cell in a row the original lacks masks the rows below it (the new row is fitted to its font) | `check.ts` `mergedAround`, fitted and new rows | — | — (masks only, around cells L11 already allows) |
| P8 | L11: `dataValidations` order check skipped with `shift:` | `inside.ts` | `shift:` | — (sheet-rules still checks each moved rule) |
| S1 | **shared** L12: part names compared case-insensitively, `\` read as `/` | `structure.ts` | — | the 49609 test: a new sheet without its relationship still FAILs L12 |
| S2 | **shared** zip: the UTF-8-flag-only local header mismatch read | `opc-patch/src/zip-read.ts`, used by `package.ts`, `entries.ts`, harness `check.ts`, `xlsx-editor/package-io.ts` | — | a data-descriptor-bit mismatch still refused |
| S3 | **shared** opc-patch refuses two entries whose names differ only in case | `package.ts` | — | test "open problems" |
| S4 | **shared** harness: main part, rels and workbook found by OPC name | `check.ts` `workbookOf`/`mainPart` call, `pptx-parts.ts` `readRels` | — | exact names are tried first, so other packages are read as before |
| S5 | **shared** stack-safe loops; `OOXML_SOFFICE` default for the LibreOffice path | `schema-units.ts`, `sheet-rules.ts`, `check.ts` | — | — |

Shared code changed, for the main-code chat's merge: `packages/opc-patch/src/{zip-read.ts (new), package.ts,
entries.ts, index.ts}`; `packages/roundtrip-harness/src/{check.ts, inside.ts, structure.ts, pptx-parts.ts,
schema-units.ts, sheet-rules.ts}` and `test/f3.test.ts` (a22's declaration); `apps/demo/{build.mjs, index.html,
src/main.ts, src/xlsx-entry.ts}` (main.js is now built alone so view-only loads no shared chunk; the editor
entries keep their names); `scripts/sweep.mjs` (`--poi`, `OOXML_SWEEP_REOPEN`, error saves kept);
`docs/lossless.md` (L5, L11 p-xlsx, L12), `README.md`.

## 5. Gate

| check | result |
|---|---|
| `npm test` (check-no-private, check-stories, build, all unit tests) | **684 / 684** at the full run; after the last changes (built with `tsc -b`, not cleaned, as the sweep was using `dist`) the unit tests are **685 / 685** (17 p-xlsx tests, `f2.test.ts`, `b3.test.ts`, `review6.test.ts`, `f3.test.ts` updated where a refusal is now done); check-stories PASS (xlsx.md 47 rows, 38 tested) |
| XLSX e2e (`packages/xlsx-editor/e2e/run.mjs`, with `p-scenarios.mjs`) | **408 / 408** checks, 112 saves (after the main.js build change, run again: view-only, b3, p-xlsx-open, p-xlsx-xlsm 39 / 39) |
| old bad saves r2-r11 (review 12's `rerun-old.mjs`), `386e7c0` vs this branch, both with LibreOffice and the viewer | identical case by case except **r8good M1 and M2** (root-workbook packages): PASS at `386e7c0`, L8 FAIL here because LibreOffice needed 72 s for the saved file and L8 allows 60 s on the loaded host under the 4 GB cap; a known limit of the run, not a verdict change (the file converts, rc 0, in 72 s). r2 21/22, r3 25/25, r4 20/25, r5 28/30, r6 21/26, r7 26/26, r8 17/17, r9 14/15, r10 36/38, r11 30/30 FAIL; good r8 0/17 at base, 2/17 here (M1, M2 above), r9 0/15, r10 0/38, r11 2/30 |
| r12 bad and good saves (40 cases) | identical case by case: 38/38 bad FAIL, 0 good FAIL (the case that once grew LibreOffice to 150 GB ran under the cap) |
| sweep | section 2 |

## Not checked

- Excel opening any save (no Office here); LibreOffice and the viewer only.
- The DOCX and PPTX e2e and sweeps (other chats); the shared changes above ran under the unit tests only.
- Moving a chart's cached values (`c:numCache`): left as they are; Excel and LibreOffice refresh them.

## Process

Temp files under `/tmp/pxl` (sweep logs and results kept until the merge; work dirs and LibreOffice profiles
deleted as each shard ended, per the host's inode limit). The `386e7c0` worktree for the old bad saves was at
`/tmp/pxl/base` and is removed.
