# API probe: from what the viewer reports back to the XML

Question: using only the PUBLIC exports of `@silurus/ooxml@0.91.2`, can every
element the viewer draws be tied to one element of the original XML?

Run on 2026-12-09 against the 24 upstream PPTX specimens
(`packages/pptx/public/corpus/` at upstream commit `20b13d2d`) and our 4 private
decks (P1–P4, kept outside this repo; only counts are printed for them).

```bash
npm run build
node packages/roundtrip-harness/dist/src/probe.js --detail <upstream>/*.pptx > upstream.json
node packages/roundtrip-harness/dist/src/probe.js --detail --redact <private>/*.pptx > private.json
```

What the probe does, per deck:

1. Reads `ppt/presentation.xml` and its rels with opc-patch to get slide part
   names in `p:sldIdLst` order, and each slide's layout and master part.
2. In the browser: `PptxPresentation.load`, then `collectSlideElements(i)` for
   every slide, and `getSlideIndexByPartName(part)` for every slide part.
3. For each element with a `shapeId`, finds `p:cNvPr[@id=shapeId]` in the part
   its `origin` names (slide, its layout, or its master) and records the shape
   element that owns it (`p:sp`, `p:cxnSp`, `p:pic`, `p:graphicFrame`, `p:grpSp`).

## Result

| sample | slides | elements | origin slide/layout/master | shapeId → one XML element | no shapeId | id not in XML | id twice in part | groups / children reported | tables | empty placeholders |
|---|---|---|---|---|---|---|---|---|---|---|
| pptx-001-paragraph-levels | 1 | 3 | 3/0/0 | 3 | 0 (-) | 0 | 0 | 0 / 0 of 0 | 0 | 0 of 0 |
| pptx-002-preset-shapes | 1 | 9 | 9/0/0 | 9 | 0 (-) | 0 | 0 | 0 / 0 of 0 | 0 | 0 of 0 |
| pptx-003-table-units | 1 | 3 | 3/0/0 | 2 | 1 (table 1) | 0 | 0 | 0 / 0 of 0 | 1 | 0 of 0 |
| pptx-004-text-columns | 1 | 4 | 4/0/0 | 4 | 0 (-) | 0 | 0 | 0 / 0 of 0 | 0 | 0 of 0 |
| pptx-005-japanese-text | 1 | 3 | 3/0/0 | 3 | 0 (-) | 0 | 0 | 0 / 0 of 0 | 0 | 0 of 0 |
| pptx-006-picture-crop | 1 | 4 | 4/0/0 | 2 | 2 (picture 2) | 0 | 0 | 0 / 0 of 0 | 0 | 0 of 0 |
| pptx-007-group-connectors | 1 | 8 | 8/0/0 | 8 | 0 (-) | 0 | 0 | 1 / 2 of 2 | 0 | 0 of 0 |
| pptx-008-placeholders | 1 | 4 | 4/0/0 | 4 | 0 (-) | 0 | 0 | 0 / 0 of 0 | 0 | 0 of 2 |
| pptx-009-gradient-pattern-fills | 1 | 9 | 9/0/0 | 9 | 0 (-) | 0 | 0 | 0 / 0 of 0 | 0 | 0 of 0 |
| pptx-010-chart | 1 | 3 | 3/0/0 | 2 | 1 (chart 1) | 0 | 0 | 0 / 0 of 0 | 0 | 0 of 0 |
| pptx-011-scheme-colours | 1 | 9 | 9/0/0 | 9 | 0 (-) | 0 | 0 | 0 / 0 of 0 | 0 | 0 of 0 |
| pptx-012-bullets | 1 | 4 | 4/0/0 | 4 | 0 (-) | 0 | 0 | 0 / 0 of 0 | 0 | 0 of 1 |
| pptx-013-line-ends-dashes | 1 | 13 | 13/0/0 | 13 | 0 (-) | 0 | 0 | 0 / 0 of 0 | 0 | 0 of 0 |
| pptx-014-anchoring-autofit | 1 | 5 | 5/0/0 | 5 | 0 (-) | 0 | 0 | 0 / 0 of 0 | 0 | 0 of 0 |
| pptx-015-slide-background | 1 | 4 | 4/0/0 | 4 | 0 (-) | 0 | 0 | 0 / 0 of 0 | 0 | 0 of 0 |
| pptx-016-custom-geometry | 1 | 7 | 7/0/0 | 7 | 0 (-) | 0 | 0 | 0 / 0 of 0 | 0 | 0 of 0 |
| pptx-017-line-pie-charts | 1 | 5 | 5/0/0 | 3 | 2 (chart 2) | 0 | 0 | 0 / 0 of 0 | 0 | 0 of 0 |
| pptx-018-master-body-levels | 1 | 2 | 2/0/0 | 2 | 0 (-) | 0 | 0 | 0 / 0 of 0 | 0 | 0 of 1 |
| pptx-019-theme-style-matrix | 1 | 9 | 9/0/0 | 9 | 0 (-) | 0 | 0 | 0 / 0 of 0 | 0 | 0 of 0 |
| pptx-020-table-row-growth | 1 | 3 | 3/0/0 | 2 | 1 (table 1) | 0 | 0 | 0 / 0 of 0 | 1 | 0 of 0 |
| pptx-021-table-row-height | 10 | 61 | 61/0/0 | 21 | 40 (table 40) | 0 | 0 | 0 / 0 of 0 | 40 | 0 of 0 |
| pptx-022-gradient-text-fill | 1 | 7 | 7/0/0 | 7 | 0 (-) | 0 | 0 | 0 / 0 of 0 | 0 | 0 of 0 |
| pptx-023-tab-stops-list-style-chain | 1 | 11 | 11/0/0 | 10 | 1 (table 1) | 0 | 0 | 0 / 0 of 0 | 1 | 0 of 1 |
| pptx-024-scaled-linear-gradient | 1 | 9 | 9/0/0 | 9 | 0 (-) | 0 | 0 | 0 / 0 of 0 | 0 | 0 of 0 |
| P1 | 19 | 215 | 158/57/0 | 187 | 28 (picture 28) | 0 | 0 | 1 / 7 of 8 | 0 | 0 of 31 |
| P2 | 30 | 415 | 176/209/30 | 340 | 75 (picture 63, table 3, chart 9) | 0 | 0 | 2 / 4 of 4 | 3 | 14 of 41 |
| P3 | 5 | 115 | 115/0/0 | 112 | 3 (picture 3) | 0 | 0 | 0 / 0 of 0 | 0 | 0 of 0 |
| P4 | 53 | 884 | 705/73/106 | 785 | 99 (picture 95, table 2, chart 2) | 0 | 0 | 74 / 224 of 260 | 2 | 21 of 111 |
| **total** | 140 | 1828 | | 1575 | 253 | 0 | 0 | | | |

"groups / children reported": `p:grpSp` elements in slide XML (top level and
nested) / group children the viewer reports with a resolvable `shapeId`, of all
shape children inside groups in slide XML.

## Findings

1. **Every `shapeId` the viewer reports maps to exactly one XML shape.** 1,575
   of 1,575 resolved, 0 missing, 0 duplicated within a part. They resolve to
   `p:sp` or `p:cxnSp` only.
2. **`origin` is right, and it names the part to edit.** `layout` and `master`
   elements resolve in the slide's layout and master parts (P1, P2, P4). Upstream
   specimens have only `slide` elements.
3. **`getSlideIndexByPartName` wants the bare part name** (`ppt/slides/slide3.xml`).
   With a leading slash it returns `undefined` on every deck. Slide indexes
   match `p:sldIdLst` order in all 28 decks.
4. **Pictures, tables and charts carry NO `shapeId` in `PptxElementContext`**
   (253 elements: 191 pictures, 48 tables, 14 charts). The model has their `cNvPr@id`, but the public context only spreads
   `shapeId` for `type === 'shape'` (upstream `src/element-selection.ts:259-260`
   at `20b13d2d`).
   - Workaround for table TEXT: `collectSlideRuns(i)` returns runs with the
     table's `shapeId` (the `p:graphicFrame` id), `tableCell {row, column}` and
     `elementIndex`. Checked on pptx-003, pptx-021 and P2: every table run has a
     `shapeId`. Join runs to elements on `elementIndex` to give the table its id.
   - Pictures and charts have no text runs, so for move/resize (round 2) there
     is no public id. Fallback: match `bounds` to `a:xfrm` in XML, or ask
     upstream to spread `shapeId` for all element types (one line).
5. **Groups are flattened.** The `p:grpSp` itself is never reported (0 of 78).
   Its shape children are reported one by one with their own `shapeId`, which
   resolves inside the group (P4: 196 `p:sp` + 28 `p:cxnSp` = 224 reported; the
   other 36 children are 14 `p:pic` without id and 22 nested `p:grpSp`). Editing
   text in a grouped shape works the same as any shape; moving a group needs our
   own XML walk.
6. **Empty placeholders are reported and resolvable.** P2 has 14 and P4 has 21
   slide placeholders with no non-empty `a:t`; all have a `shapeId` that resolves
   to their `p:sp`. Typing into one means creating `a:r`/`a:t` in our XML, with
   the prompt text coming from the layout (REVIEW.md finding 3).
7. **No paragraph or run index.** The probe confirms the plan: the public API
   stops at the shape. Paragraph and run positions come from our own read of
   the shape's `p:txBody` (opc-patch `indexXml`).

## Mapping rule for editors (a2)

`(slide part name, shapeId, origin = 'slide')` → the unique `p:cNvPr[@id]` in
that part → its owning `p:sp` / `p:cxnSp` → that element's `p:txBody`.
Do not offer editing when `shapeId` is missing or `origin` is not `slide`.

## Appendix: every upstream element

Private decks are left out on purpose (internal content).

| sample | part | # | type | origin | shapeId | XML element |
|---|---|---|---|---|---|---|
| pptx-001-paragraph-levels | ppt/slides/slide1.xml | 0 | shape | slide | 2 | p:sp |
| pptx-001-paragraph-levels | ppt/slides/slide1.xml | 1 | shape | slide | 3 | p:sp |
| pptx-001-paragraph-levels | ppt/slides/slide1.xml | 2 | shape | slide | 4 | p:sp |
| pptx-002-preset-shapes | ppt/slides/slide1.xml | 0 | shape | slide | 2 | p:sp |
| pptx-002-preset-shapes | ppt/slides/slide1.xml | 1 | shape | slide | 3 | p:sp |
| pptx-002-preset-shapes | ppt/slides/slide1.xml | 2 | shape | slide | 4 | p:sp |
| pptx-002-preset-shapes | ppt/slides/slide1.xml | 3 | shape | slide | 5 | p:sp |
| pptx-002-preset-shapes | ppt/slides/slide1.xml | 4 | shape | slide | 6 | p:sp |
| pptx-002-preset-shapes | ppt/slides/slide1.xml | 5 | shape | slide | 7 | p:sp |
| pptx-002-preset-shapes | ppt/slides/slide1.xml | 6 | shape | slide | 8 | p:sp |
| pptx-002-preset-shapes | ppt/slides/slide1.xml | 7 | shape | slide | 9 | p:sp |
| pptx-002-preset-shapes | ppt/slides/slide1.xml | 8 | shape | slide | 10 | p:sp |
| pptx-003-table-units | ppt/slides/slide1.xml | 0 | shape | slide | 2 | p:sp |
| pptx-003-table-units | ppt/slides/slide1.xml | 1 | table | slide | — | — |
| pptx-003-table-units | ppt/slides/slide1.xml | 2 | shape | slide | 4 | p:sp |
| pptx-004-text-columns | ppt/slides/slide1.xml | 0 | shape | slide | 2 | p:sp |
| pptx-004-text-columns | ppt/slides/slide1.xml | 1 | shape | slide | 3 | p:sp |
| pptx-004-text-columns | ppt/slides/slide1.xml | 2 | shape | slide | 4 | p:sp |
| pptx-004-text-columns | ppt/slides/slide1.xml | 3 | shape | slide | 5 | p:sp |
| pptx-005-japanese-text | ppt/slides/slide1.xml | 0 | shape | slide | 2 | p:sp |
| pptx-005-japanese-text | ppt/slides/slide1.xml | 1 | shape | slide | 3 | p:sp |
| pptx-005-japanese-text | ppt/slides/slide1.xml | 2 | shape | slide | 4 | p:sp |
| pptx-006-picture-crop | ppt/slides/slide1.xml | 0 | shape | slide | 2 | p:sp |
| pptx-006-picture-crop | ppt/slides/slide1.xml | 1 | picture | slide | — | — |
| pptx-006-picture-crop | ppt/slides/slide1.xml | 2 | picture | slide | — | — |
| pptx-006-picture-crop | ppt/slides/slide1.xml | 3 | shape | slide | 5 | p:sp |
| pptx-007-group-connectors | ppt/slides/slide1.xml | 0 | shape | slide | 2 | p:sp |
| pptx-007-group-connectors | ppt/slides/slide1.xml | 1 | shape | slide | 4 | p:sp (in group) |
| pptx-007-group-connectors | ppt/slides/slide1.xml | 2 | shape | slide | 5 | p:sp (in group) |
| pptx-007-group-connectors | ppt/slides/slide1.xml | 3 | shape | slide | 6 | p:cxnSp |
| pptx-007-group-connectors | ppt/slides/slide1.xml | 4 | shape | slide | 7 | p:sp |
| pptx-007-group-connectors | ppt/slides/slide1.xml | 5 | shape | slide | 8 | p:sp |
| pptx-007-group-connectors | ppt/slides/slide1.xml | 6 | shape | slide | 9 | p:cxnSp |
| pptx-007-group-connectors | ppt/slides/slide1.xml | 7 | shape | slide | 10 | p:sp |
| pptx-008-placeholders | ppt/slides/slide1.xml | 0 | shape | slide | 2 | p:sp |
| pptx-008-placeholders | ppt/slides/slide1.xml | 1 | shape | slide | 3 | p:sp (ph) |
| pptx-008-placeholders | ppt/slides/slide1.xml | 2 | shape | slide | 4 | p:sp (ph) |
| pptx-008-placeholders | ppt/slides/slide1.xml | 3 | shape | slide | 5 | p:sp |
| pptx-009-gradient-pattern-fills | ppt/slides/slide1.xml | 0 | shape | slide | 2 | p:sp |
| pptx-009-gradient-pattern-fills | ppt/slides/slide1.xml | 1 | shape | slide | 3 | p:sp |
| pptx-009-gradient-pattern-fills | ppt/slides/slide1.xml | 2 | shape | slide | 4 | p:sp |
| pptx-009-gradient-pattern-fills | ppt/slides/slide1.xml | 3 | shape | slide | 5 | p:sp |
| pptx-009-gradient-pattern-fills | ppt/slides/slide1.xml | 4 | shape | slide | 6 | p:sp |
| pptx-009-gradient-pattern-fills | ppt/slides/slide1.xml | 5 | shape | slide | 7 | p:sp |
| pptx-009-gradient-pattern-fills | ppt/slides/slide1.xml | 6 | shape | slide | 8 | p:sp |
| pptx-009-gradient-pattern-fills | ppt/slides/slide1.xml | 7 | shape | slide | 9 | p:sp |
| pptx-009-gradient-pattern-fills | ppt/slides/slide1.xml | 8 | shape | slide | 10 | p:sp |
| pptx-010-chart | ppt/slides/slide1.xml | 0 | shape | slide | 2 | p:sp |
| pptx-010-chart | ppt/slides/slide1.xml | 1 | chart | slide | — | — |
| pptx-010-chart | ppt/slides/slide1.xml | 2 | shape | slide | 4 | p:sp |
| pptx-011-scheme-colours | ppt/slides/slide1.xml | 0 | shape | slide | 2 | p:sp |
| pptx-011-scheme-colours | ppt/slides/slide1.xml | 1 | shape | slide | 3 | p:sp |
| pptx-011-scheme-colours | ppt/slides/slide1.xml | 2 | shape | slide | 4 | p:sp |
| pptx-011-scheme-colours | ppt/slides/slide1.xml | 3 | shape | slide | 5 | p:sp |
| pptx-011-scheme-colours | ppt/slides/slide1.xml | 4 | shape | slide | 6 | p:sp |
| pptx-011-scheme-colours | ppt/slides/slide1.xml | 5 | shape | slide | 7 | p:sp |
| pptx-011-scheme-colours | ppt/slides/slide1.xml | 6 | shape | slide | 8 | p:sp |
| pptx-011-scheme-colours | ppt/slides/slide1.xml | 7 | shape | slide | 9 | p:sp |
| pptx-011-scheme-colours | ppt/slides/slide1.xml | 8 | shape | slide | 10 | p:sp |
| pptx-012-bullets | ppt/slides/slide1.xml | 0 | shape | slide | 2 | p:sp |
| pptx-012-bullets | ppt/slides/slide1.xml | 1 | shape | slide | 3 | p:sp (ph) |
| pptx-012-bullets | ppt/slides/slide1.xml | 2 | shape | slide | 4 | p:sp |
| pptx-012-bullets | ppt/slides/slide1.xml | 3 | shape | slide | 5 | p:sp |
| pptx-013-line-ends-dashes | ppt/slides/slide1.xml | 0 | shape | slide | 2 | p:sp |
| pptx-013-line-ends-dashes | ppt/slides/slide1.xml | 1 | shape | slide | 3 | p:sp |
| pptx-013-line-ends-dashes | ppt/slides/slide1.xml | 2 | shape | slide | 4 | p:sp |
| pptx-013-line-ends-dashes | ppt/slides/slide1.xml | 3 | shape | slide | 5 | p:sp |
| pptx-013-line-ends-dashes | ppt/slides/slide1.xml | 4 | shape | slide | 6 | p:sp |
| pptx-013-line-ends-dashes | ppt/slides/slide1.xml | 5 | shape | slide | 7 | p:sp |
| pptx-013-line-ends-dashes | ppt/slides/slide1.xml | 6 | shape | slide | 8 | p:sp |
| pptx-013-line-ends-dashes | ppt/slides/slide1.xml | 7 | shape | slide | 9 | p:sp |
| pptx-013-line-ends-dashes | ppt/slides/slide1.xml | 8 | shape | slide | 10 | p:sp |
| pptx-013-line-ends-dashes | ppt/slides/slide1.xml | 9 | shape | slide | 11 | p:sp |
| pptx-013-line-ends-dashes | ppt/slides/slide1.xml | 10 | shape | slide | 12 | p:sp |
| pptx-013-line-ends-dashes | ppt/slides/slide1.xml | 11 | shape | slide | 13 | p:sp |
| pptx-013-line-ends-dashes | ppt/slides/slide1.xml | 12 | shape | slide | 14 | p:sp |
| pptx-014-anchoring-autofit | ppt/slides/slide1.xml | 0 | shape | slide | 2 | p:sp |
| pptx-014-anchoring-autofit | ppt/slides/slide1.xml | 1 | shape | slide | 3 | p:sp |
| pptx-014-anchoring-autofit | ppt/slides/slide1.xml | 2 | shape | slide | 4 | p:sp |
| pptx-014-anchoring-autofit | ppt/slides/slide1.xml | 3 | shape | slide | 5 | p:sp |
| pptx-014-anchoring-autofit | ppt/slides/slide1.xml | 4 | shape | slide | 6 | p:sp |
| pptx-015-slide-background | ppt/slides/slide1.xml | 0 | shape | slide | 2 | p:sp |
| pptx-015-slide-background | ppt/slides/slide1.xml | 1 | shape | slide | 3 | p:sp |
| pptx-015-slide-background | ppt/slides/slide1.xml | 2 | shape | slide | 4 | p:sp |
| pptx-015-slide-background | ppt/slides/slide1.xml | 3 | shape | slide | 5 | p:sp |
| pptx-016-custom-geometry | ppt/slides/slide1.xml | 0 | shape | slide | 2 | p:sp |
| pptx-016-custom-geometry | ppt/slides/slide1.xml | 1 | shape | slide | 3 | p:sp |
| pptx-016-custom-geometry | ppt/slides/slide1.xml | 2 | shape | slide | 4 | p:sp |
| pptx-016-custom-geometry | ppt/slides/slide1.xml | 3 | shape | slide | 5 | p:sp |
| pptx-016-custom-geometry | ppt/slides/slide1.xml | 4 | shape | slide | 6 | p:sp |
| pptx-016-custom-geometry | ppt/slides/slide1.xml | 5 | shape | slide | 7 | p:sp |
| pptx-016-custom-geometry | ppt/slides/slide1.xml | 6 | shape | slide | 8 | p:sp |
| pptx-017-line-pie-charts | ppt/slides/slide1.xml | 0 | shape | slide | 2 | p:sp |
| pptx-017-line-pie-charts | ppt/slides/slide1.xml | 1 | chart | slide | — | — |
| pptx-017-line-pie-charts | ppt/slides/slide1.xml | 2 | chart | slide | — | — |
| pptx-017-line-pie-charts | ppt/slides/slide1.xml | 3 | shape | slide | 5 | p:sp |
| pptx-017-line-pie-charts | ppt/slides/slide1.xml | 4 | shape | slide | 6 | p:sp |
| pptx-018-master-body-levels | ppt/slides/slide1.xml | 0 | shape | slide | 2 | p:sp |
| pptx-018-master-body-levels | ppt/slides/slide1.xml | 1 | shape | slide | 3 | p:sp (ph) |
| pptx-019-theme-style-matrix | ppt/slides/slide1.xml | 0 | shape | slide | 2 | p:sp |
| pptx-019-theme-style-matrix | ppt/slides/slide1.xml | 1 | shape | slide | 3 | p:sp |
| pptx-019-theme-style-matrix | ppt/slides/slide1.xml | 2 | shape | slide | 4 | p:sp |
| pptx-019-theme-style-matrix | ppt/slides/slide1.xml | 3 | shape | slide | 5 | p:sp |
| pptx-019-theme-style-matrix | ppt/slides/slide1.xml | 4 | shape | slide | 6 | p:sp |
| pptx-019-theme-style-matrix | ppt/slides/slide1.xml | 5 | shape | slide | 7 | p:sp |
| pptx-019-theme-style-matrix | ppt/slides/slide1.xml | 6 | shape | slide | 8 | p:sp |
| pptx-019-theme-style-matrix | ppt/slides/slide1.xml | 7 | shape | slide | 9 | p:sp |
| pptx-019-theme-style-matrix | ppt/slides/slide1.xml | 8 | shape | slide | 10 | p:sp |
| pptx-020-table-row-growth | ppt/slides/slide1.xml | 0 | shape | slide | 2 | p:sp |
| pptx-020-table-row-growth | ppt/slides/slide1.xml | 1 | table | slide | — | — |
| pptx-020-table-row-growth | ppt/slides/slide1.xml | 2 | shape | slide | 4 | p:sp |
| pptx-021-table-row-height | ppt/slides/slide1.xml | 0 | shape | slide | 2 | p:sp |
| pptx-021-table-row-height | ppt/slides/slide1.xml | 1 | table | slide | — | — |
| pptx-021-table-row-height | ppt/slides/slide1.xml | 2 | table | slide | — | — |
| pptx-021-table-row-height | ppt/slides/slide1.xml | 3 | table | slide | — | — |
| pptx-021-table-row-height | ppt/slides/slide1.xml | 4 | shape | slide | 3 | p:sp |
| pptx-021-table-row-height | ppt/slides/slide2.xml | 0 | shape | slide | 2 | p:sp |
| pptx-021-table-row-height | ppt/slides/slide2.xml | 1 | table | slide | — | — |
| pptx-021-table-row-height | ppt/slides/slide2.xml | 2 | table | slide | — | — |
| pptx-021-table-row-height | ppt/slides/slide2.xml | 3 | table | slide | — | — |
| pptx-021-table-row-height | ppt/slides/slide2.xml | 4 | table | slide | — | — |
| pptx-021-table-row-height | ppt/slides/slide2.xml | 5 | table | slide | — | — |
| pptx-021-table-row-height | ppt/slides/slide2.xml | 6 | table | slide | — | — |
| pptx-021-table-row-height | ppt/slides/slide2.xml | 7 | shape | slide | 3 | p:sp |
| pptx-021-table-row-height | ppt/slides/slide3.xml | 0 | shape | slide | 2 | p:sp |
| pptx-021-table-row-height | ppt/slides/slide3.xml | 1 | table | slide | — | — |
| pptx-021-table-row-height | ppt/slides/slide3.xml | 2 | table | slide | — | — |
| pptx-021-table-row-height | ppt/slides/slide3.xml | 3 | table | slide | — | — |
| pptx-021-table-row-height | ppt/slides/slide3.xml | 4 | table | slide | — | — |
| pptx-021-table-row-height | ppt/slides/slide3.xml | 5 | shape | slide | 3 | p:sp |
| pptx-021-table-row-height | ppt/slides/slide4.xml | 0 | shape | slide | 2 | p:sp |
| pptx-021-table-row-height | ppt/slides/slide4.xml | 1 | table | slide | — | — |
| pptx-021-table-row-height | ppt/slides/slide4.xml | 2 | table | slide | — | — |
| pptx-021-table-row-height | ppt/slides/slide4.xml | 3 | table | slide | — | — |
| pptx-021-table-row-height | ppt/slides/slide4.xml | 4 | table | slide | — | — |
| pptx-021-table-row-height | ppt/slides/slide4.xml | 5 | table | slide | — | — |
| pptx-021-table-row-height | ppt/slides/slide4.xml | 6 | table | slide | — | — |
| pptx-021-table-row-height | ppt/slides/slide4.xml | 7 | shape | slide | 3 | p:sp |
| pptx-021-table-row-height | ppt/slides/slide5.xml | 0 | shape | slide | 2 | p:sp |
| pptx-021-table-row-height | ppt/slides/slide5.xml | 1 | table | slide | — | — |
| pptx-021-table-row-height | ppt/slides/slide5.xml | 2 | table | slide | — | — |
| pptx-021-table-row-height | ppt/slides/slide5.xml | 3 | shape | slide | 3 | p:sp |
| pptx-021-table-row-height | ppt/slides/slide6.xml | 0 | shape | slide | 2 | p:sp |
| pptx-021-table-row-height | ppt/slides/slide6.xml | 1 | table | slide | — | — |
| pptx-021-table-row-height | ppt/slides/slide6.xml | 2 | table | slide | — | — |
| pptx-021-table-row-height | ppt/slides/slide6.xml | 3 | table | slide | — | — |
| pptx-021-table-row-height | ppt/slides/slide6.xml | 4 | table | slide | — | — |
| pptx-021-table-row-height | ppt/slides/slide6.xml | 5 | table | slide | — | — |
| pptx-021-table-row-height | ppt/slides/slide6.xml | 6 | table | slide | — | — |
| pptx-021-table-row-height | ppt/slides/slide6.xml | 7 | shape | slide | 3 | p:sp |
| pptx-021-table-row-height | ppt/slides/slide7.xml | 0 | shape | slide | 2 | p:sp |
| pptx-021-table-row-height | ppt/slides/slide7.xml | 1 | table | slide | — | — |
| pptx-021-table-row-height | ppt/slides/slide7.xml | 2 | table | slide | — | — |
| pptx-021-table-row-height | ppt/slides/slide7.xml | 3 | table | slide | — | — |
| pptx-021-table-row-height | ppt/slides/slide7.xml | 4 | table | slide | — | — |
| pptx-021-table-row-height | ppt/slides/slide7.xml | 5 | table | slide | — | — |
| pptx-021-table-row-height | ppt/slides/slide7.xml | 6 | table | slide | — | — |
| pptx-021-table-row-height | ppt/slides/slide7.xml | 7 | shape | slide | 3 | p:sp |
| pptx-021-table-row-height | ppt/slides/slide8.xml | 0 | shape | slide | 2 | p:sp |
| pptx-021-table-row-height | ppt/slides/slide8.xml | 1 | table | slide | — | — |
| pptx-021-table-row-height | ppt/slides/slide8.xml | 2 | table | slide | — | — |
| pptx-021-table-row-height | ppt/slides/slide8.xml | 3 | table | slide | — | — |
| pptx-021-table-row-height | ppt/slides/slide8.xml | 4 | table | slide | — | — |
| pptx-021-table-row-height | ppt/slides/slide8.xml | 5 | shape | slide | 3 | p:sp |
| pptx-021-table-row-height | ppt/slides/slide9.xml | 0 | shape | slide | 2 | p:sp |
| pptx-021-table-row-height | ppt/slides/slide9.xml | 1 | shape | slide | 3 | p:sp |
| pptx-021-table-row-height | ppt/slides/slide9.xml | 2 | table | slide | — | — |
| pptx-021-table-row-height | ppt/slides/slide9.xml | 3 | shape | slide | 4 | p:sp |
| pptx-021-table-row-height | ppt/slides/slide10.xml | 0 | shape | slide | 2 | p:sp |
| pptx-021-table-row-height | ppt/slides/slide10.xml | 1 | table | slide | — | — |
| pptx-021-table-row-height | ppt/slides/slide10.xml | 2 | table | slide | — | — |
| pptx-021-table-row-height | ppt/slides/slide10.xml | 3 | shape | slide | 3 | p:sp |
| pptx-022-gradient-text-fill | ppt/slides/slide1.xml | 0 | shape | slide | 2 | p:sp |
| pptx-022-gradient-text-fill | ppt/slides/slide1.xml | 1 | shape | slide | 3 | p:sp |
| pptx-022-gradient-text-fill | ppt/slides/slide1.xml | 2 | shape | slide | 4 | p:sp |
| pptx-022-gradient-text-fill | ppt/slides/slide1.xml | 3 | shape | slide | 5 | p:sp |
| pptx-022-gradient-text-fill | ppt/slides/slide1.xml | 4 | shape | slide | 6 | p:sp |
| pptx-022-gradient-text-fill | ppt/slides/slide1.xml | 5 | shape | slide | 7 | p:sp |
| pptx-022-gradient-text-fill | ppt/slides/slide1.xml | 6 | shape | slide | 8 | p:sp |
| pptx-023-tab-stops-list-style-chain | ppt/slides/slide1.xml | 0 | shape | slide | 2 | p:sp |
| pptx-023-tab-stops-list-style-chain | ppt/slides/slide1.xml | 1 | shape | slide | 3 | p:sp |
| pptx-023-tab-stops-list-style-chain | ppt/slides/slide1.xml | 2 | shape | slide | 4 | p:sp |
| pptx-023-tab-stops-list-style-chain | ppt/slides/slide1.xml | 3 | shape | slide | 6 | p:sp |
| pptx-023-tab-stops-list-style-chain | ppt/slides/slide1.xml | 4 | shape | slide | 5 | p:sp (ph) |
| pptx-023-tab-stops-list-style-chain | ppt/slides/slide1.xml | 5 | shape | slide | 7 | p:sp |
| pptx-023-tab-stops-list-style-chain | ppt/slides/slide1.xml | 6 | shape | slide | 8 | p:sp |
| pptx-023-tab-stops-list-style-chain | ppt/slides/slide1.xml | 7 | shape | slide | 9 | p:sp |
| pptx-023-tab-stops-list-style-chain | ppt/slides/slide1.xml | 8 | table | slide | — | — |
| pptx-023-tab-stops-list-style-chain | ppt/slides/slide1.xml | 9 | shape | slide | 11 | p:sp |
| pptx-023-tab-stops-list-style-chain | ppt/slides/slide1.xml | 10 | shape | slide | 12 | p:sp |
| pptx-024-scaled-linear-gradient | ppt/slides/slide1.xml | 0 | shape | slide | 2 | p:sp |
| pptx-024-scaled-linear-gradient | ppt/slides/slide1.xml | 1 | shape | slide | 3 | p:sp |
| pptx-024-scaled-linear-gradient | ppt/slides/slide1.xml | 2 | shape | slide | 4 | p:sp |
| pptx-024-scaled-linear-gradient | ppt/slides/slide1.xml | 3 | shape | slide | 5 | p:sp |
| pptx-024-scaled-linear-gradient | ppt/slides/slide1.xml | 4 | shape | slide | 6 | p:sp |
| pptx-024-scaled-linear-gradient | ppt/slides/slide1.xml | 5 | shape | slide | 7 | p:sp |
| pptx-024-scaled-linear-gradient | ppt/slides/slide1.xml | 6 | shape | slide | 8 | p:sp |
| pptx-024-scaled-linear-gradient | ppt/slides/slide1.xml | 7 | shape | slide | 9 | p:sp |
| pptx-024-scaled-linear-gradient | ppt/slides/slide1.xml | 8 | shape | slide | 10 | p:sp |
