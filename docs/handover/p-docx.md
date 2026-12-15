# Handover p-docx: every Apache POI test-data .docx / .docm

Date: 2026-12-11. Repo `the repository`, branch `poi-docx` from `386e7c0`
(worktree `../ooxml-wt/poi-docx`). Not pushed, not merged.

Corpus: Apache POI `e5963d7` (Apache-2.0), sparse clone of `test-data/document`, `integration`,
`openxml4j`, `poifs`, `xmldsign` under `/tmp`: **185 files** (181 .docx, 4 .docm), laid out as
`<dir>/docx/<folder>__<name>` and swept with `node scripts/sweep.mjs docx <shard> <n> --poi`
(`OOXML_POI_CORPUS`, no size cap, .docm included). Never copied into the repo.

## 1. Every file opens, or says why

| result | files |
|---|---|
| opens and edits | 162 (at 386e7c0: 158; `.docm` went to the PPTX path, two crashed the renderer) |
| opens view only, with the reason | 2: `unicode-path.docx` (two ZIP entries named `word/document.xml`; POI's own test expects `InvalidFormatException`), `ExternalEntityInText.docx` (a DTD with an external entity; POI refuses DTDs by default, `TestAllFiles` excludes it) |
| does not open, with the reason | 21, all files POI marks broken or encrypted: 14 ZIPs with no readable central directory (12 `clusterfuzz-*`, `crash-*`, `truncated62886`, POI `TestXWPFBugs.truncatedDocx` expects `IOException`), 3 password-protected (`bug53475-password-is-*`, `poifs/protected_agile`), `deep-table-cell` (257 levels; POI `testDeepTableCell` expects an exception), `stress025` (no main document; POI exceptions csv), `OPCCompliance_DerivedPartNameFAIL` (OPC M1.11), `hello_world.docm` (a binary .doc; POI csv "Wrong file format") |

The status line now says, per case, in words a person can act on, with the library's message in
brackets (`apps/demo/src/main.ts`, `cannotOpenText`/`viewOnlyText`): "is password-protected
(encrypted)…", "is damaged: its ZIP container cannot be read", "is an old binary Word file",
"is not a Word document", "nests its content more than 256 levels deep", "the file is damaged: two
ZIP entries have the same name", "the file declares its own XML entities (a DTD)". Never a blank
page or an uncaught error. Tests: `apps/demo/e2e/docx-poi.e2e.mjs` (synthetic cut-short ZIP and DTD
always; the POI files with `OOXML_POI_DOCUMENT`).

Fixes that made files open:

| file | cause | fix |
|---|---|---|
| 3 `.docm` (`SimpleMacro`, `45690`, `60158`) | `main.ts` opened only `.docx` as Word | `.docm` opens as DOCX and saves as `.docm` with the macro-enabled type |
| `Bug51170.docx` | a PDF picture in the header: `renderPage` throws "The source image could not be decoded" | `docx-view-fallback.ts`: on that error the pages are drawn from a copy whose undecodable image relationships point nowhere; the file and the save keep the picture |
| `integration/stress010.docx` | a `v:line` in a `w:framePr` paragraph: `DocxDocument.load` throws "Complete text-box content requires the shared story acquisition adapter" | same module: the copy leaves out `w:pict` in framed paragraphs; the status line says how many objects are not shown |

Both are `@silurus/ooxml` 0.91.2 bugs (latest on npm); minimal repros: the two POI files, and the
framed paragraph in `docx-poi.e2e.mjs`. Not reported upstream (my brief did not cover GitHub). The
module is its own build entry, loaded only after such an error (or in edit mode, below), so
view-only mode still requests no chunk.

## 2. Edits: refusals cut to real limits

Paragraphs with text that the editor would not edit (its text did not match the layout) went from
**460 to 5** over the 162 files:

| cause | files | fix |
|---|---|---|
| a page break the renderer gives to the paragraph before, or whose remainder it gives as a paragraph of its own: every later paragraph read one off | `bug57031` (406), `stress010` (54) | `story.ts` `alignStory` (page breaks only; column breaks keep the old rule, docx-059 pins it) |
| legacy check boxes (`FORMCHECKBOX`): the renderer draws ☐/☒ the file does not hold | `form_footnotes`, `stress005`, `checkboxes` | `story.ts` `drawnOnly`, `layout.ts` (drawn, not in our text) |
| `w:sym` drawn as its own `w:char`, `w:noBreakHyphen` as "-" | `form_footnotes`, `stress015`, `stress008` | `editor.ts` `sameText` (one character either way) |
| text in `w:dir` / `w:bdo` not drawn at all | `stress011`, `stress006` | `docx-view-fallback.ts` "bidi-wrappers": in edit mode the pages are drawn with those tags left out (their runs kept); the save keeps them |
| `w:ruby` inside a run (CT_R allows it) | `stress019` | `para.ts`: read like a paragraph-level ruby (base text read-only) |

The 5 left: `bug59058` (2, "Top of Form" in a hidden style: Word does not draw hidden text either)
and `stress023` (3: the renderer drops a run next to a tracked deletion; an upstream bug, the text
is not drawn, so a caret cannot be placed on it).

Editor fixes for refused or silently ignored edits:

| refusal | fix |
|---|---|
| "this file has no numbering part (word/numbering.xml); adding a part is not supported yet" (21 POI files) | `editor.ts` `addedNumbering`: the part is added with one bullet definition, its relationship and content type (and a document relationships part when the file has none: 2 openxml4j files); undo takes it out |
| typing into a body of empty paragraphs went nowhere, with no notice (19 POI files: `Headers`, `EmptyDocumentWithHeaderFooter`, …): no line was drawn, so no caret was placed | `layout.ts` `placeEmpty`: an estimate from the top margin; the background measure makes it exact |

### Remaining refusals (sweep, all corpora), each a limit

| notice | reason | where it says so |
|---|---|---|
| cannot join paragraphs / delete across a table, cell or content-control boundary | joining would move a paragraph into or out of a cell or a content control; a cell must end with a paragraph; Word does not join there either (Delete at a cell's end does nothing) | ECMA-376 Part 1, `tc` (a cell ends with a paragraph) and `sdt` (block-level content control); Word behaves the same |
| cannot join paragraphs across a section break | the join deletes the section's properties (page size, margins, headers) of every page before it | ECMA-376 Part 1, `sectPr` (in a paragraph's `pPr` it ends that section) |
| cannot type / delete inside a field result | the result is what Word computes from the field code; a hand edit is lost on the next update (F9, print) | ECMA-376 Part 1, fields (`fldChar` begin/separate/end: the result is regenerated from the code) |
| cannot type / delete inside a tracked insertion (another author's) | the text would be attributed to that author, or their revision split into two with a new id; refused rather than misattributed | ECMA-376 Part 1, `ins` (its `w:author` inserted the content) |
| cannot type / delete inside a ruby text | Word edits ruby base text through the Phonetic Guide, not in line | ECMA-376 Part 1, `ruby`; Word's Phonetic Guide dialog |
| cannot split a paragraph inside a w:sdt (an inline content control) | a run-level content control holds runs only, never a paragraph mark | `wml.xsd` `CT_SdtContentRun` (paragraph content only: `EG_PContent`) |
| cannot join these paragraphs: `<w:bookmarkEnd>` sits between them | a body-level marker between the paragraphs would be dropped | review 7, finding 4 (`docs/lossless.md` L11) |
| first cell of the table; the list is already at the left edge | nothing to move to (Word does nothing either) | — |
| select text first (B/I/U with only a caret) | no text to format; the sweep pressed it on an empty paragraph | D-11 needs a selection (a gap: Word sets the format for the next typing) |

Not refusals, but counted by the sweep's "no edit declared": Tab then Shift+Tab twice (net no
change), Ctrl+Backspace or B/I/U on an empty paragraph.

## 3. Check changes (shared harness code, DOCX only), for the merge

| change | where | test that the unallowed case still FAILs |
|---|---|---|
| L9: a page error with the same message as one of the original's is the original's (each excuses one); L10 does not compare a page neither side draws with the same error | `viewer.ts` `docxCompare` (`rendersA`, `sameError`), `check.ts` `checkDocxViewer` | `roundtrip-harness/test/docx.test.ts` "p-docx: a page the original cannot draw either …": the picture drawn on one more page FAILs L9 |
| L9: with only property keys of the document declared (`ppr:`/`rpr:`/`pp:`/`rp:`) and LibreOffice's page count unchanged, the viewer's own count is not held to the budget (POI stress004: viewer 133 → 131, LibreOffice 124 → 124 after a list was turned off) | `docx-rules.ts` `viewerPagesFree`, `check.ts` | same file, "properties-only save …": a text key, a LibreOffice change, another part or no keys stay held |
| L8/L9 budget: an added `word/numbering.xml` (or styles, settings, fontTable) counts as a layout-wide part, like an edited one | `check.ts` (`docxBudget` gets the added ones) | same file, "an added numbering part …" (a body-only save stays bounded) |

No L11 or L13 rule changed; `ooxml-keys` and `opc-patch` unchanged. `docs/lossless.md` L9 says so.

## 4. Results

| check | result |
|---|---|
| `npm test` (private guard, check-stories, build, unit tests) | 677 tests: 665 pass, 0 fail, 12 skipped (the Chromium ones) |
| `roundtrip-harness/test/docx.test.ts` with Chromium and LibreOffice | 6 / 6 |
| DOCX e2e (`npm run e2e:docx`, now with `docx-poi.e2e.mjs`, POI files on) | 52 / 52 |
| check-stories | every named test exists; D-60 added, D-01 and D-18 name the new tests |
| old bad saves r2-r12 (review 12's `rerun-old.mjs` plus r12's own 40), final harness vs the harness of `386e7c0` | 434 cases, identical case by case except 2 XLSX good saves of r8 (M1, M2) that now FAIL L8 because LibreOffice ran under the 4 GB cap (a capped render, not a verdict change: the DOCX-only rule changes cannot reach XLSX). r2 21/22, r3 25/25, r4 20/25, r5 28/30, r6 21/26, r7 26/26, r8 17/17, r9 14/15, r10 36/38, r11 30/30, r12 39/40 FAIL; good r8 2/17 (0/17 uncapped), r9 0/15, r10 0/38, r11 2/30, r12 0/40 |

Sweep (DOCX only, saves checked with L1-L13 and reopen; at most 11 shards; POI, the review 5 corpus
`old` and the rebuilt r9-r12 corpora; r6-r8 corpora were not rebuilt):

| run | files | PASS | FAIL | editor errors | not opened | no edit (refused or no-op) | undo not back | shards done |
|---|---|---|---|---|---|---|---|---|
| sweep big | 1 | 3 | 0 | 0 | 0 | 0 | 0 | 0 |
| sweep old | 88 | 2930 | 0 | 0 | 0 | 202 | 0 | 6 |
| sweep poi | 158 | 2963 | 37 | 0 | 23 | 504 | 0 | 9 |
| sweep r10 | 79 | 1121 | 0 | 0 | 1 | 67 | 0 | 3 |
| sweep r11 | 78 | 1964 | 1 | 0 | 1 | 177 | 0 | 4 |
| sweep r12 | 69 | 847 | 0 | 0 | 0 | 125 | 0 | 3 |
| sweep r9 | 74 | 656 | 0 | 0 | 6 | 100 | 0 | 3 |
| recheck old (column breaks) | 8 | 258 | 0 | 0 | 0 | 30 | 0 | 1 |
| recheck poi | 22 | 237 | 0 | 0 | 0 | 69 | 0 | 4 |
| recheck r11 | 1 | 26 | 0 | 0 | 0 | 10 | 0 | 1 |
| recheck tail | 3 | 79 | 0 | 0 | 0 | 5 | 0 | 3 |

The 38 FAILs in the first sweep are three files, each fixed and run again with the final code
(the "recheck" rows: every POI file whose edits were refused with no notice or failed, the column-break
files of `old`, the r11 file): `Bug51170` (36, L9 counted the original's own picture error: fixed
in the check), `harshankur_officeParser__5e8c27` (1, an added numbering part was not a layout-wide
part for the page budget), `integration/stress004` (1, the viewer's page count of a list turned off;
that save checked again with the final harness: PASS; stress004's other saves ran on the first
build). Two more found by the recheck itself (`59378`: a format with no text in the selection made
the next Enter over-declare) were fixed and are in the recheck rows at 0. `bug65649` ran alone
(`OOXML_SWEEP_ACTIONS=type-start,r6-enter-mid-type`): 3 of its 4 saves checked, all PASS; the 4th
was stopped at the time limit. The POI shard holding stress004 was stopped in its last files;
those files (stress015, AlternateTimezones, hello-world-…-unsigned) ran again on the final code
("recheck tail" rows).

So, at the final code: **0 false alarms, 0 editor errors, 0 undo not back** in every row that ran on
it; rows that ran on the first build are covered by the rechecks above except stress004's other saves.

## Not checked / risks

- Word or Office opening any save; a real IME.
- `bug65649.docx` (15 935 paragraphs; one save takes over 20 minutes to check): run alone with two
  edit kinds (`OOXML_SWEEP_ACTIONS`), see the table.
- Upstream renderer bugs above (PDF picture, framed VML, `w:dir`/`w:bdo` text, a run next to a
  tracked deletion) are worked around or listed, not fixed upstream.
- Pairing by text (a23) falls back to pairing by place in a block of only empty paragraphs; the
  editor no longer over-declares there (a format with no text in the selection rewrote paragraphs
  with their own bytes, and the next Enter declared them), but an over-wide declaration in such a
  block would still FAIL L11. A reviewer may want the harness to pair byte-identical paragraphs
  first inside such a block.
- `editor.ts` grew to about 2 930 lines.

## Process

Corpora, clones, sweep output, LibreOffice profiles, npm cache and `TMPDIR` under `/tmp/p-docx`,
removed at the end; LibreOffice ran under `prlimit --as=4G` and `timeout 120` (a host rule). The
review r9-r12 DOCX corpora were rebuilt from the reviews' manifests by raw GitHub downloads checked
by git blob hash (309 of 310; one file changed upstream).
