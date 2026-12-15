# Test fixtures

These files are copied unchanged from the public specimen corpus of
yukiyokotani/office-open-xml-viewer at commit
20b13d2d4e113bc605f278c606e2fe95502708be (`packages/*/public/corpus/`).
That corpus is self-authored by the upstream project, built from hand-written
XML, and states it is not derived from any private sample
(`tests/corpus/README.md` there). The repository is MIT licensed:

    MIT License
    Copyright (c) 2026 Yuki Yokotani

- docx-001-type-scale.docx
- docx-002-tab-stops-indents.docx
- docx-003-table-iso-216.docx
- docx-006-japanese-columns.docx
- docx-008-numbering.docx
- docx-009-headers-footers.docx
- docx-033-article-sections.docx
- docx-066-cell-clipping.docx
- docx-081-float-page-foot.docx
- pptx-003-table-units.pptx
- pptx-005-japanese-text.pptx
- pptx-007-group-connectors.pptx
- pptx-008-placeholders.pptx
- pptx-020-table-row-growth.pptx
- xlsx-001-number-formats.xlsx
- xlsx-002-cell-borders.xlsx
- xlsx-003-merged-cells-widths.xlsx
- xlsx-004-alignment.xlsx
- xlsx-005-fills-font-colour.xlsx
- xlsx-006-conditional-formatting.xlsx
- xlsx-007-data-bars-colour-scale.xlsx
- xlsx-008-frozen-hidden.xlsx
- xlsx-009-chart.xlsx
- xlsx-010-theme-colours.xlsx
- xlsx-011-page-setup.xlsx
- xlsx-012-formulas-names.xlsx
- xlsx-013-rich-text.xlsx
- xlsx-014-sheets-tabs.xlsx
- xlsx-015-drawing-shapes.xlsx
- xlsx-016-line-chart.xlsx
- xlsx-017-chartex.xlsx
- xlsx-018-category-labels.xlsx
- xlsx-019-zoom-connectors-line-ends.xlsx
- xlsx-020-line-secondary-category-axis.xlsx
- xlsx-021-conditional-formatting-formulas.xlsx

Derived from the files above by this repository (same MIT terms):

- xlsx-012-spans.xlsx: xlsx-012-formulas-names.xlsx with `spans="2:7"` added
  to every `<row>` of sheet1, as Excel writes rows (review 5, finding 1). No
  other part changes.
- xlsx-012-prefixed.xlsx: xlsx-012-formulas-names.xlsx as the Open XML SDK
  writes SpreadsheetML (every element with an `x:` prefix, `xmlns:r` on each
  `<x:sheet>`) and with `ns0:` relationships, as Python's ElementTree writes
  them (review 6, finding 1).
- xlsx-012-indented.xlsx: xlsx-012-formulas-names.xlsx with a line break and
  indentation before every element outside text (review 6, finding 4).
- unreadable/pptx-003-table-units-password-pw.pptx: pptx-003-table-units.pptx
  encrypted with the password `pw` (ECMA-376 agile encryption, an OLE2
  container) by msoffcrypto-tool 5.4.2 (MIT):
  `msoffcrypto-tool -e -p pw pptx-003-table-units.pptx <out>`; decrypting it
  gives the original bytes. In its own folder so tests that open every fixture
  do not take it (p-pptx).

No private or internal sample may be added here. Private samples live outside
the repository; see docs/handover/a1.md.
