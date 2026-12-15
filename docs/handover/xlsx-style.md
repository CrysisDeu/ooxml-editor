# Handover xlsx-style: Excel style rendering of @silurus/ooxml 0.91.2

Date: 2026-12-14. Worktree `../ooxml-xlsx-style/wt`, branch `xlsx-style`, base `e68f0ee`
(main). Local commit on branch `xlsx-style`, not pushed. No upstream PR or issue was opened.

## The claim, measured

"ooxml renders Excel styles very poorly" is **partly true**. On 274 single-feature probe cases the viewer on main
matched Excel (or LibreOffice where Excel's result is not documented) in **246 (89.8 %)**. Colours, fills,
merges, hidden rows and columns and most number formats were already right. What was wrong is the part a reader
sees first:

| what | on main | why (where) |
|---|---|---|
| Every text and every column on a host without the Office fonts | Calibri painted in the host's sans (Noto Sans here); its 8 px digit makes every column 14 % wider than Excel (Excel 210 px for width 30, main 240 px). On 93 real files only **45.6 %** of the explicit column widths and row heights were Excel's pixels | our layer: `apps/demo/src/main.ts` gave the viewer no `fonts` |
| Underline | not visible: a 0.5 px grey rule under the descenders, under the cell's bottom gridline; double underline drawn as one rule | upstream `packages/xlsx/src/renderer.ts:1508-1532` (lineWidth 0.5), `:1657-1660`, `:3263-3272` |
| Strike-through in a bottom-aligned cell | on the baseline, so it reads as an underline | `renderer.ts:3274-3285` (`sizePx * 0.35`) |
| Double border | one 4 px grey bar (two 1 px strokes on whole-pixel coordinates, each smeared over 2 rows) | `renderer.ts:6606-6650` |
| Conditional-format icon sets | one generic shape per set: triangles for arrows, coloured circles for 4Rating, 5Quarters, symbols | `renderer.ts:2184-2232` `drawCfIcon` |
| Built-in number formats 12 and 13 (`# ?/?`, `# ??/??`) | the raw number (`0.123456` for ` 1/8`) | `packages/xlsx/src/number-format.ts:264-277` (no entry) |
| `[h]:mm:ss` (built-in 46) | truncated (`…:37:37` for `…:37:38`) | `packages/core/src/excel-number-format.ts:455-456` |
| `horizontal="justify"` | one line running out of the cell | parser `packages/xlsx/parser/src/styles.rs:727` reads only `wrapText`; renderer `renderer.ts:3034-3050` |
| ChartEx charts (waterfall, histogram, treemap…), 3-D charts, Region Maps, TIFF pictures | placeholder / 2-D fallback / error | our layer: the viewer was not given the library's optional `chartEx`, `threeD`, `regionMap`, `tiff` modules |

## What changed (branch xlsx-style)

1. **Our layer** (`apps/demo`): the XLSX viewer gets `fontCss()` with metric-compatible stand-ins served from
   `dist/fonts` (built by `build.mjs` from Fontsource: Carlito for Calibri, Caladea for Cambria, Arimo / Tinos /
   Cousine for Arial / Times New Roman / Courier New, Gelasio for Georgia), with the library's own
   `officeFontSubstitutions` plus those four rows. Only the unicode-range subsets a workbook paints are fetched,
   and none when the host has the Office font. It also gets `chartEx`, `threeD`, `regionMap`, `tiff` (import map
   entries in `index.html`). The server serves `.woff2`. View-only still loads no edit code (e2e check below).
2. **Six small fixes to @silurus/ooxml** (ten table entries, next to p-pptx's one), applied on `npm install` by `scripts/patch-ooxml.mjs` (the existing
   mechanism, extended to a table: each fix is a regular expression over the minified build that must match a
   known number of sites, is idempotent, and throws on any other count). The injected icon painter is
   `scripts/ooxml-patches/cf-icon.js`. Each fix has a source-level diff against upstream v0.91.2 in
   `scripts/ooxml-patches/upstream/` (copies in `patches/` next to this file).
3. A unit test, `packages/xlsx-editor/test/xlsx-style.test.ts`: every fix is in place and a second run patches
   nothing; the icon painter draws every icon of all 20 sets and declines an unknown set.
4. README: the paragraph on what `npm install` changes in the viewer. `docs/handover/xlsx-style.md` is this file.

### Dependencies added (exact-pinned, `apps/demo` dependencies)

| package | version | licence | why |
|---|---|---|---|
| `@fontsource/carlito` | 5.3.1 | OFL-1.1 | Calibri's metric-compatible stand-in (also the pairing upstream's `officeFontSubstitutions` names) |
| `@fontsource/caladea` | 5.3.1 | OFL-1.1 | Cambria |
| `@fontsource/arimo` | 5.3.1 | OFL-1.1 | Arial (metric-compatible, Chrome OS's stand-in) |
| `@fontsource/tinos` | 5.3.1 | OFL-1.1 | Times New Roman |
| `@fontsource/cousine` | 5.3.1 | OFL-1.1 | Courier New |
| `@fontsource/gelasio` | 5.3.1 | OFL-1.1 | Georgia |

Fontsource is the standard npm distribution of these fonts. `dist/fonts` is 3.3 MB on disk (woff2 of every
subset, 400/700 regular and italic); a Latin workbook fetches a few 20-40 KB files. The fonts' licences are
copied next to them (`dist/fonts/LICENSE-*.txt`).

`patch-package` was not used: the files are minified to one line, so its patch is the whole file (p-pptx measured
1.9 MB). The repository already applies its dist fix with an exact edit in `scripts/patch-ooxml.mjs`; this work
extends that script. The source diffs make each fix a reviewable upstream PR.

## How it was measured

Tools (in the repo under `scripts/xlsx-style/`, and next to this file under `tools/`):

- `make-probes.py` writes `probes.xlsx`: 13 sheets, 274 cases, one style feature per row, raw SpreadsheetML.
- `capture-viewer.mjs` renders each sheet in our demo (`?mode=view`, Chromium 1255, scale 1, dpr 1) and saves the
  PNG, every cell's rectangle (`getCellViewportRect`) and displayed text (`getSelectionContext`).
- `capture-lo.py` (LibreOffice 26.8.3's own Python, UNO, `prlimit --as=4G`): page margins 0, header/footer off,
  print area A1:T60 (probes A1:H80), one sheet at a time, PNG at 96 dpi with A1 at the origin, plus every cell's
  position, size, formatted string and merge area.
- `compare.py probes` scores each case per region of the cell: background (mode colour), ink colour, ink box
  (size, width, slant), underline/strike rows, text line count, text position, edge profiles (thickness, line
  groups, coverage, dash kind), diagonals, data bar length, icon hue, displayed text, cell sizes, merge area.
  Where LibreOffice itself differs from Excel the case is scored against Excel's documented result instead:
  colours (theme tint by Excel's HLS rule, the 64-colour indexed palette), border pixels (ECMA-376 18.18.3 at
  100 %: thin 1, medium 2, thick 3, double 1+gap+1, dash kinds), column widths (18.3.1.13 formula, max digit
  width 7), row heights (pt x 96/72), `General` of a 13-digit number, the system date/time formats, boolean
  centring, `readingOrder`, a zero-height row, a 2007 data bar's minLength. LibreOffice's own score against
  those Excel colours: 82 of 82.
- `compare.py real`: the same per-cell metrics on 93 real files (69 Apache POI `test-data/spreadsheet` files with
  styling in their names, 24 repository fixtures), first three sheets, A1:T60, plus the Excel pixel width of every
  `<col customWidth>` and height of every `<row ht>` when the Normal font is Calibri 11 or Arial 10.
- `drawings.py`: is something painted in every drawing anchor (pictures, charts, shapes) of the first sheet.
- `frozen-check.mjs`: scrolls a 900 x 600 viewer and checks A1 stays while B30 moves.

The tools take this host's Chromium (`OOXML_CHROMIUM` overrides it) and LibreOffice at `/opt/libreoffice26.8`, and
keep LibreOffice profiles under `/tmp/xlsx-style/lo`. A LibreOffice profile must exist before the UNO pipe accepts:
run one `soffice --convert-to pdf` with the same `-env:UserInstallation` first.

### Before / after per feature (probes, 274 cases)

| group | sub-feature | cases | before | after |
|---|---|---|---|---|
| Fonts | `font.bold` | 2 | 1 | 2 |
|  | `font.color` | 6 | 6 | 6 |
|  | `font.family` | 7 | 7 | 7 |
|  | `font.italic` | 1 | 0 | 1 |
|  | `font.plain` | 1 | 0 | 1 |
|  | `font.size` | 5 | 1 | 5 |
|  | `font.strike` | 1 | 1 | 1 |
|  | `font.underline` | 4 | 0 | 4 |
| | **font total** | **27** | **16** (59 %) | **27** (100 %) |
| Colours (theme, indexed, RGB, tint) | `color.auto` | 1 | 1 | 1 |
|  | `color.indexed` | 20 | 20 | 20 |
|  | `color.rgb` | 2 | 2 | 2 |
|  | `color.theme` | 50 | 50 | 50 |
| | **color total** | **73** | **73** (100 %) | **73** (100 %) |
| Fills (patterns, gradients) | `fill.gradient` | 5 | 5 | 5 |
|  | `fill.pattern` | 20 | 20 | 20 |
| | **fill total** | **25** | **25** (100 %) | **25** (100 %) |
| Borders | `border.color` | 3 | 3 | 3 |
|  | `border.diagonal` | 4 | 4 | 4 |
|  | `border.side` | 2 | 2 | 2 |
|  | `border.style` | 13 | 12 | 13 |
| | **border total** | **22** | **21** (95 %) | **22** (100 %) |
| Alignment | `align.horizontal` | 10 | 8 | 9 |
|  | `align.indent` | 3 | 0 | 0 |
|  | `align.rotation` | 5 | 5 | 5 |
|  | `align.rtl` | 1 | 0 | 0 |
|  | `align.shrink` | 1 | 0 | 1 |
|  | `align.vertical` | 4 | 4 | 4 |
|  | `align.wrap` | 2 | 2 | 2 |
| | **align total** | **26** | **19** (73 %) | **21** (81 %) |
| Number formats | `numfmt.builtin` | 27 | 24 | 27 |
|  | `numfmt.color` | 1 | 1 | 1 |
|  | `numfmt.custom` | 33 | 33 | 33 |
| | **numfmt total** | **61** | **58** (95 %) | **61** (100 %) |
| Column widths, row heights | `size.colwidth` | 1 | 0 | 1 |
|  | `size.rowheight` | 7 | 7 | 7 |
| | **size total** | **8** | **7** (88 %) | **8** (100 %) |
| Merged cells | `merge.across` | 1 | 1 | 1 |
|  | `merge.block` | 1 | 1 | 1 |
|  | `merge.hidden` | 1 | 1 | 1 |
|  | `merge.wrap` | 1 | 1 | 1 |
| | **merge total** | **4** | **4** (100 %) | **4** (100 %) |
| Conditional formatting | `cf.aboveaverage` | 1 | 1 | 1 |
|  | `cf.border` | 1 | 1 | 1 |
|  | `cf.cellis` | 2 | 2 | 2 |
|  | `cf.colorscale` | 3 | 3 | 3 |
|  | `cf.databar` | 3 | 2 | 2 |
|  | `cf.duplicate` | 1 | 1 | 1 |
|  | `cf.expression` | 1 | 1 | 1 |
|  | `cf.iconset` | 7 | 4 | 7 |
|  | `cf.text` | 1 | 1 | 1 |
|  | `cf.top10` | 1 | 1 | 1 |
| | **cf total** | **21** | **17** (81 %) | **20** (95 %) |
| Hidden rows/cols | `hidden.col` | 1 | 1 | 1 |
|  | `hidden.row` | 2 | 2 | 2 |
|  | `hidden.zero` | 1 | 1 | 1 |
| | **hidden total** | **4** | **4** (100 %) | **4** (100 %) |
| Gridlines | `gridlines.color` | 1 | 0 | 0 |
|  | `gridlines.off` | 1 | 1 | 1 |
| | **gridlines total** | **2** | **1** (50 %) | **1** (50 %) |
| Frozen panes | `frozen.panes` | 1 | 1 | 1 |
| | **frozen total** | **1** | **1** (100 %) | **1** (100 %) |
| **all** | | **274** | **246** (89.8 %) | **267** (97.4 %) |

Fonts were scored with the fonts each renderer finds: before, the viewer had only the host's fonts; after, the
stand-ins. The strike case passes "before" only within the metric's tolerance (line at 9/14 of the ink box against
LibreOffice's 6/11); image #1 shows it on the baseline.

### Real files (93 files, 172 sheets)

| metric (per cell, A1:T60) | before | after |
|---|---|---|
| **Excel column/row px** (explicit widths and heights vs Excel's formula) | 273/599 (45.6 %) | 599/599 (100.0 %) |
| cell size vs LibreOffice (±2 px or 4 %) | 37848/200757 (18.9 %) | 132532/200757 (66.0 %) |
| fill colour vs LibreOffice | 1859/2595 (71.6 %) | 1995/2797 (71.3 %) |
| text colour vs LibreOffice | 4634/4776 (97.0 %) | 4742/4810 (98.6 %) |
| displayed text vs LibreOffice | 4840/4981 (97.2 %) | 4875/5015 (97.2 %) |
| text placement vs LibreOffice | 818/907 (90.2 %) | 844/938 (90.0 %) |
| text height vs LibreOffice | 891/907 (98.2 %) | 928/938 (98.9 %) |
| border present at a cell edge, both, same colour | 7357/14300 (51.4 %) | 8306/14917 (55.7 %) |
| drawing anchors with something painted (24 anchors; LibreOffice 24) | 23 | 24 |

How to read it: **Excel column/row px** is the one with an Excel oracle. The others compare with LibreOffice,
which is not Excel: its column widths are wider than Excel's (width 30: Excel 210 px, LibreOffice 222 px), so
"geometry against LibreOffice" stays at 66 % while every explicit width matches Excel. "fill colour" stays at 71 %:
LibreOffice paints a pattern fill as one averaged colour, the row default style is missing (below), and pictures,
charts and pivot tables sit over cells. "borders" counts dark pixels at cell edges, so text and dark fills near an
edge show up; the probes score borders properly (22/22 after). "displayed text" differs mostly where LibreOffice
is the one that is wrong (`General` keeps all 15 digits in LibreOffice, Excel stops at 11 characters as the viewer
does) or computes a pivot table its own way.

## Gaps left, with reasons

| gap | evidence | why not fixed here | where |
|---|---|---|---|
| Indent size | viewer 3 x max digit width per level (21 px); LibreOffice 10 px; ECMA-376 18.8.1 says "3 spaces", Microsoft's help "character spaces" | no real Excel at hand to pin the pixel value; changing it on a guess could move every indented cell | `renderer.ts:2491-2494`, `:2881-2887`, `:3660-3668`, `:4131-4136` |
| Indent on right-aligned text | ignored (Excel indents from the right) | needs a right padding in four layout sites, not a one-line fix | same lines (`alignH === 'left' \|\| !xf.alignH`) |
| `readingOrder="2"` with General alignment | text stays left; Excel puts it right | `generalHorizontalAlignment` takes only the value type | `renderer.ts:1619-1623` |
| Justified text: inner lines not stretched | it now wraps (fixed); words are not spread | needs the wrap engine to justify; the library says so in its comment | `renderer.ts:3034-3037` |
| Row default style (`<row s customFormat="1">`) | empty cells of such a row lose the row's fill (POI DateFormatTests, TextFormatTests, … row 1) | the worksheet model has no row style; the parser (WASM) must carry it | `packages/xlsx/src/internal/cell-style.ts:1-10` (documented), parser `lib.rs` |
| Gridline colour (`colorId` with `defaultGridColor="0"`) | grey gridlines | not parsed | parser `packages/xlsx/parser/src/lib.rs:2303` |
| Icon set and data bar `showValue="0"` | the value still shows | not parsed | parser `lib.rs:2025-2062` |
| Data bar minLength / maxLength | lowest value gets no bar (Excel 2007 bars: 10 % … 90 %) | not parsed, and x14 files usually set 0 / 100, so a default cannot be guessed | `packages/xlsx/src/conditional-format.ts:607-619` |
| A cfvo that names a defined name or formula (POI simple-monthly-budget: `TotalMonthlyIncome`) | the data bar is not drawn | the library refuses to evaluate thresholds on purpose (its #1547 policy) | `conditional-format.ts:111-127` |
| Styles inside `mc:AlternateContent` (POI style-alternate-content) | alignment lost | parser | parser |
| Fonts with no metric-compatible free font (Century Gothic, Verdana, Segoe UI, Calibri Light) | host fallback | no OFL / Apache stand-in with the same widths | — |
| `horizontal="distributed"` on Latin text | spreads letters; LibreOffice spreads words | not confirmed against Excel | `renderer.ts:3050` |

## The fixes and their upstream PR text

Each file applies with `git am` on `yukiyokotani/office-open-xml-viewer` tag `v0.91.2`. On that tree with
`pnpm install --ignore-scripts`: `tsc --build packages/core` passes; `tsc --noEmit` in `packages/xlsx` reports
only 9 errors, all "Cannot find module './wasm/xlsx_parser.js'" (the WASM is not built here), none in a changed
file; vitest on the 50 test files that touch number formats, double borders, underline, strike, justify and
icon sets: 50 files, 556 tests pass (the two new tests included). The Rust parser and the visual-regression
suite were not run.

### 0001-fix-xlsx-underline-and-strike-1-px-Excel-s-position.patch

> **fix(xlsx): underline and strike: 1 px, Excel's position**
>
> A cell underline was a 0.5 px rule placed a full text height below the text's top (or 1 px below the em box's
> bottom). At dpr 1 a 0.5 px line paints as a light grey line, and for bottom-aligned text it lands on the
> cell's bottom gridline, so underlined cells look plain; a double underline looks like one line. Excel paints a
> 1 px rule in the text colour just below the baseline, through the descenders. This draws both rules 1 px wide
> (crisp via `crispOffset`), puts the underline 0.15 em above the em box's bottom and the strike 0.5 em above it
> (the bottom-aligned strike was at 0.35 em, on the baseline), in `decoYForBaseline` and the plain-cell path.
> Checked on a 4-underline probe sheet against LibreOffice 26.8 renders (single, double, accounting).

### 0002-fix-xlsx-double-borders-both-rails-on-pixel-centres.patch

> **fix(xlsx): double borders: both rails on pixel centres**
>
> `renderBorder` strokes the two 1 px rails of a `double` edge at `y ± 1` on whole-pixel coordinates, so each rail
> covers two device rows at half strength and the pair renders as one 4 px grey bar. Excel paints 1 px, 1 px gap,
> 1 px. The rails now go through `crispOffset(…, 1, dpr)` like every other border width.

### 0003-fix-xlsx-conditional-format-icon-sets-in-Excel-s-sha.patch

> **fix(xlsx): conditional-format icon sets in Excel's shapes**
>
> `drawCfIcon` draws one shape family per set: triangles for every arrow set, a corner triangle for flags and a
> coloured circle for everything else, so 4Rating, 5Rating, 5Quarters, 3Symbols, 3Stars and 5Boxes all look like
> traffic lights. This adds `drawExcelCfIcon` with the sets of ECMA-376 §18.18.42 and the x14 sets: block arrows
> at their angles (colour and grey), flags on a pole, traffic lights with and without the housing, signs, circled
> and plain symbols, signal-bar ratings, quarter pies, stars, triangles and boxes. An unknown set still falls
> back to the old drawing. No new dependency; canvas paths only.

### 0004-fix-xlsx-built-in-number-formats-12-and-13-are-fract.patch

> **fix(xlsx): built-in number formats 12 and 13 are fractions**
>
> §18.8.30 lists numFmtId 12 as `# ?/?` and 13 as `# ??/??`. `BUILTIN_NUMERIC_FMT` had no entry, so a cell
> styled with them showed the raw number (`0.123456` instead of ` 1/8`). Adds both, with a test.

### 0005-fix-core-elapsed-time-formats-round-to-the-second.patch

> **fix(core): elapsed time formats round to the second**
>
> A section without sub-second placeholders keeps the millisecond clock, so `[h]:mm:ss` (built-in 46) floors the
> seconds: 45291.5678 shows `1086997:37:37` where Excel and LibreOffice show `1086997:37:38`. Elapsed sections now
> round to the whole second they show; calendar sections are unchanged. With tests (`[h]:mm:ss`, `[ss]`).

### 0006-fix-xlsx-justified-text-wraps-inside-the-cell.patch

> **fix(xlsx): justified text wraps inside the cell**
>
> Excel and LibreOffice wrap `horizontal="justify"` text inside the cell whether or not `wrapText` is set; the
> viewer painted one line past the cell's edge. `resolveXf` now treats such a cell as wrapped. Inner lines are
> left-aligned, not stretched yet (the existing comment at the justify branch already notes the wrap engine
> would be needed for that).

### Not a library change

The fonts and the optional renderer modules are the host's job by the library's design (`fonts` defaults to
none; `chartEx` and the others are opt-in entries), so they are fixed in our layer, not proposed upstream.

## Test results

All on branch xlsx-style. The raw results are kept in `results/` next to this file (probe workbook and cases,
scores before and after, sweep lines, e2e summaries); everything under `/tmp/xlsx-style/` is deleted.

| suite | command | result |
|---|---|---|
| unit, all packages | `npm test` (private guard, stories check, clean, build, `node --test`) | 818 tests: 806 pass, 0 fail, 12 skipped (the DOCX layout tests, skipped without `OOXML_CHROMIUM` as on main) |
| unit, after the last changes (fonts, modules, new test) | rebuilt with `tsc -b`, then `node --test 'packages/*/dist/test/*.test.js'` | 820 tests: 808 pass, 0 fail, 12 skipped |
| XLSX e2e | `(cd packages/xlsx-editor && node e2e/run.mjs)` | **409/409 checks pass**, 112 saves checked by the round-trip harness (L1-L14); "view-only: no editor chunk / engine worker / IronCalc wasm requested" and "?mode=view: Edit hidden, no edit code requested" pass (the view-only page now also requests `/vendor/ooxml/chart-ex.mjs`, `three-d.mjs`, `region-map.mjs`, `tiff.mjs` and `/fonts/office-fonts.css`, then the woff2 subsets it paints; no edit code) |
| DOCX e2e | `npm run e2e:docx` | 54 tests: 53 pass, 0 fail, 1 skipped |
| PPTX e2e | `npm run e2e` | 93 tests: 88 pass, 1 fail, 4 skipped. The failure, "clipboard between decks … (public decks)" (timed out waiting for second deck), fails the same way on main e68f0ee (`features.e2e.mjs` run in a clean main worktree: 41 pass, 1 fail, that test). Rerunning `features.e2e.mjs` on the branch once also failed one private-deck case of "slides: add from a layout …" (31 !== 32); on main the same test failed on two private decks, so it is a flake of the private samples, not this change |
| Excel sweep, shard 0 of 30 | `OOXML_SOFFICE=<4 GB / 120 s wrapper> node scripts/sweep.mjs xlsx 0 30 --poi` | 13 files, **434 saves PASS, 0 false alarms**, 0 editor errors, 54 refused, undo back every time. LIBRE_OFFICE-116306-0.xlsx (2.8 MB) finished 7 of its steps (all PASS or refused) in 1 h 40 min and was stopped (p-xlsx could not finish it either); the shard's last three files (SampleSS, TextFormatTests, xlmmacro) were run as their own corpus: 104 saves, 0 false alarms |
| `scripts/patch-ooxml.mjs` | `npm ci`, then run again | `npm ci`: all 11 entries applied (4, 2, 2, 2, 2, 2, 4, 2, 2, 2, 4 sites); the second run: "0 patched" for all 11 (also asserted by `xlsx-style.test.ts`) |
| upstream patches | on v0.91.2 (above) | core builds, xlsx typecheck clean except the unbuilt WASM, 50 test files / 556 tests pass |

## Screenshots

`screenshots/` next to the outer handover (`../ooxml-xlsx-style/`) — 183 full-page images, numbered, index in
`screenshots/index.md`. Each is one sheet: main (left), branch xlsx-style (middle), LibreOffice (right). #1-#13 are
the probe sheets (fonts, colours, fills, borders, alignment, number formats, sizes, merged, conditional formatting,
hidden, no grid, grid colour, frozen); #14-#183 the real files.

## Not done / not checked

- Real Excel: there is none on this host; Excel results come from the spec and LibreOffice, as listed above.
- LibreOffice ran with the 4 GB cap, one long-lived process per worker (4 workers) under a 25-minute cap per
  batch, not a 2-minute cap per file; no file hung.
- DOCX and PPTX viewers do not get the font stand-ins (scope was XLSX).
- Temp files under `/tmp/xlsx-style/` (captures, LibreOffice profiles, the main worktree used for "before", the
  upstream clone) are deleted; the tools (`tools/`), patches (`patches/`), results (`results/`) and screenshots are kept here.
- Not checked: a host with Calibri installed (the stand-ins are then not fetched, by the library's rule), dpr 2.

Skipped: indent size, right indent, RTL General alignment and the parser-side gaps above. Risk: the dist
patches are regular expressions over a minified build; any version bump makes `patch-ooxml.mjs` stop with a count
error rather than guess.
