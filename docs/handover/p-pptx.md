# Handover p-pptx: every Apache POI .pptx / .pptm

Date: 2026-12-11. Repo `the repository`, worktree
`../ooxml-wt/poi-pptx`, branch `poi-pptx`, base `386e7c0` (a23). One commit, not
pushed, not merged. Corpus: Apache POI `test-data/slideshow` (Apache-2.0, sparse clone at
`/tmp/f1/poi`, commit `b5104553df`): 95 `.pptx`, 3 `.pptm` (also 1 `.ppsx`, 1 `.ppsm`, 1 `.potx`, opened
but not swept).

## Opening

| result | files | what |
|---|---|---|
| open, every slide renders | 90 of 101 (all `.pptm`, `.ppsx`, `.ppsm`, `.potx`) | 89 at `386e7c0`; `chart-texture-bg.pptx` did not open |
| clear message, nothing opens | 11 | `Divino_Revelado.pptx` and the ten `clusterfuzz-*.pptx`: each is listed in POI's own `test-data/poi-integration-exceptions.csv` and is a broken ZIP (`unzip -t` fails: no central directory or entries past the end). The page says "… could not be opened: the file is damaged or is not a PowerPoint file (…)". |

Fixes:

1. **`chart-texture-bg.pptx`**: the viewer threw "Unrepresentable chart image geometry" for a chart
   picture fill with `<a:tile>` and no `dpi` on `<a:blipFill>`. `dpi` is optional (ECMA-376 Part 1,
   20.1.8.14); the viewer's own picture fills already default it to 96. `scripts/patch-ooxml.mjs` (root
   `postinstall`) makes the same default in the four copies of that function in `@silurus/ooxml` 0.91.2
   (`c=e.dpi` → `c=e.dpi??96`), idempotent, refuses on any other count, skips with a warning on another
   version. patch-package 8.0.1 (MIT) was tried first: the files are minified to one line, so its patch was
   1.9 MB; it was removed. The harness's viewer is the same package, so L10 renders it too. Not reported
   upstream yet (yukiyokotani/office-open-xml-viewer); the conductor may want to file it.
2. **Clear messages** (`apps/demo/src/main.ts` `pptxOpenError`, from the viewer's public
   `OoxmlError.code`): `encrypted` / `invalid-password` / `unsupported-encryption` → "it is
   password-protected (encrypted). Remove the password in PowerPoint (File > Info > Protect Presentation),
   save, and open it again."; `legacy-binary-format` → save as .pptx; `not-ooxml` → damaged. The earlier deck
   is taken off the screen (canvas cleared, rail emptied, Save and the tools disabled), so a failed open never
   shows the previous file as if it were this one. POI has no encrypted `.pptx`; the test uses
   `packages/opc-patch/test/fixtures/unreadable/pptx-003-table-units-password-pw.pptx` (a repo fixture
   encrypted by msoffcrypto-tool 5.4.2, MIT; `NOTICE.md`; in a subfolder so the opc-patch "every fixture"
   test does not take it; `.gitignore` lets that folder's `.pptx` in).
3. **`.pptm` / `.ppsx` / `.potx` save**: the download kept the name `….edited.pptx` while the main part keeps
   its macro-enabled content type, which PowerPoint refuses. Now `….edited.<same extension>` with that
   extension's MIME type. The file picker accepts the six presentation extensions.

## Editing: the sweep

`scripts/sweep.mjs pptx` with `OOXML_PPTX_CORPUS=<POI slideshow>` (the default mode; it now takes `.pptm`
too). Every save checked L1-L13 with reopen.

| corpus | files with edits | saves | table-cell saves | false alarms | editor errors | undo not back | refused | not selectable |
|---|---|---|---|---|---|---|---|---|
| POI slideshow, `386e7c0` (16 shards) | 79 | 1466 | 246 | 2 | 0 | 0 | — | 172 rows (12 shapes) |
| POI slideshow, this branch (16 shards, then 5 decks rerun: points 4-5) | 65 (+11 that do not open) | **1521** | 246 | **0** | 0 | 0 | 0 | 0 |
| upstream OOXML Viewer corpus (`OOXML_PPTX_CORPUS`, 24 decks, 14 shards) | 19 | 779 | 75 | 0 | 0 | 0 | 0 | 0 |

Total on this branch: 2300 saves, 0 false alarms. Fixes the sweep found:

1. **False alarm (2 saves), an editor bug**: Enter in `PPTWithAttachments.pptm`, whose runs and
   `a:endParaRPr` all carry the same `a:hlinkClick`: the new paragraph copied the linked end mark, so the
   save had one more link than the original (L11 "fields or hyperlinks changed"). The new paragraph's end mark
   is now unlinked, as its first run already was (`pptx-editor/src/txbody.ts` `splitParagraph`; test
   `txbody.test.ts` "p-pptx: Enter in a paragraph whose end mark is linked …", Enter at the end, middle and
   start).
2. **Not selectable, an editor gap**: `ae.ac.uaeu…GeomLec1.pptx` shape 2051 draws its bottom-anchored text
   above its box; the viewer's hit test uses the box, so a click on the text hit nothing. PowerPoint selects a
   shape on a click on its text. `editor.ts` `overflowTextAt`: when the viewer finds nothing, a click on a
   slide shape's drawn text line selects that shape, and a second click there edits it (e2e
   `unreadable.e2e.mjs` "POI GeomLec1: …").
3. **Not selectable, sweep picks** (not refusals): text from the layout or master (`WithMaster`,
   `keyframes`, `ArtisticEffectSample`, `bug65228`, `bug65551`) is not on the slide; PowerPoint's Normal view
   does not select it either. Text drawn off the slide (`with_japanese.pptx` shape 2051, a footnote at y < 0)
   cannot be clicked because the page shows only the slide. The sweep now picks only the slide's own shapes
   whose text is on the slide.
4. **Not selectable, load**: `HowWeRefactor.pptx` (2 MB) lost clicks while it redrew under load 60-120;
   selected at once when run alone. The sweep clicks once more before calling a shape not selectable.
5. **L8 `ETIMEDOUT`** (2 saves, `2411-Performance_Up.pptx`, `aascu…cooper_.pptx`): LibreOffice timed out
   under load 125. Rerun with LibreOffice capped (`OOXML_SOFFICE=/tmp/p-pptx/soffice-capped`:
   `prlimit --as=4G timeout 120`, the conductor's rule): all PASS. `OOXML_SOFFICE` is new in the sweep and
   the PPTX e2e helpers.

"no edit declared" (2 POI, 3 upstream) is a Delete at the end of a cell or box with fewer than two
characters left: nothing to delete, not a refusal.

### Refusals that remain (real limits)

| refusal | reason | source |
|---|---|---|
| the 11 POI-broken decks do not open | the ZIP has no readable central directory / entries, so no part can be read or saved losslessly; POI fails on them too | ECMA-376 Part 2 (OPC) §8 needs a ZIP the reader can parse; POI `poi-integration-exceptions.csv` |
| an encrypted deck does not open for editing | saving would mean re-encrypting the package; the viewer can decrypt (`LoadOptions.password`) but opc-patch edits only the plain ZIP | [MS-OFFCRYPTO] §2.3.4 (agile encryption wraps the whole package) |
| text from the layout or master is not selectable on a slide | it belongs to another part shared by many slides; PowerPoint edits it only in Slide Master view | [Microsoft: what is a slide master](https://support.microsoft.com/en-us/office/what-is-a-slide-master-b9abb2a0-7aef-4257-a14e-4329c904da54) |
| text drawn outside the slide cannot be clicked | the page draws only the slide area (PowerPoint shows a pasteboard around it) | — (an editor view limit, not a file limit) |

No refusal came from the editor's own `notice` in the sweep (0 rows).

## Harness

No change to check code and no new allowance. The shared code this branch touches is listed below.

## Old bad saves

Review 12's `rerun-old.mjs` and `new-bad-12.mjs` (copies in `/tmp/p-pptx`), once on a build of `386e7c0`
and once on this branch, LibreOffice and the viewer: **identical case by case** (354 + 40).
r2 21/22, r3 25/25, r4 20/25, r5 28/30, r6 21/26, r7 26/26, r8 17/17, r9 14/15, r10 36/38, r11 30/30 FAIL;
good r8 0/17, r9 0/15, r10 0/38, r11 2/30; r12 docx 7/7, pptx 7/7, xlsx 25/26 FAIL (F7b is the control).

## Gate

| check | result |
|---|---|
| `npm test` (`OOXML_CHROMIUM` set) | 670 / 670 (669 at a23; 1 new: the linked end mark) |
| PPTX e2e (`npm run e2e`, POI slideshow, private decks P1-P4) | 107 / 107: the first full run had 105 / 107, two test bugs in the new file (a stale status read, a deck with no text shape), fixed and the file rerun 6 / 6 |
| `check-stories` | pass; `docs/stories/pptx.md` P-01 (GeomLec1 test), new P-44 (password / damaged), P-45 (.pptm) |
| old bad saves | identical (above) |

## Shared code touched (for the main-code merge)

| file | change |
|---|---|
| `package.json` | `"postinstall": "node scripts/patch-ooxml.mjs"` |
| `scripts/patch-ooxml.mjs` | new (viewer patch above) |
| `scripts/sweep.mjs` | PPTX: `.pptm` taken; picks only the slide's own shapes with text on the slide; one click retry; a `notice` with no edit counted as `refused`; `OOXML_SOFFICE` for every format |
| `apps/demo/src/main.ts`, `index.html` | PPTX open errors, save extension, accepted extensions (PPTX code only) |
| `apps/demo/e2e/helpers.mjs`, `demo.e2e.mjs` | `OOXML_SOFFICE` passed to the harness |
| `packages/opc-patch/test/fixtures/NOTICE.md`, `.gitignore` | the encrypted fixture's folder |

## Not checked

- Real PowerPoint opening the saves (no Office here), a real IME.
- Slides after slide 1 (the sweep edits slide 1), and decks whose slide 1 has no text of its own
  (22 POI `.pptx`: pictures, charts, SmartArt, media, a group-only slide).
- Text inside groups on slide 1 (`sample_pptx_grouping_issues.pptx` gave no pick).

## Process

Temp files under `/tmp/p-pptx` (npm and pip caches, the `386e7c0` build, sweep and e2e output, old-bad
copies), removed at the end with the build output. Private decks read in place; none in git.
