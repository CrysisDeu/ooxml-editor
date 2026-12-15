# ui1: the demo before and after the Office-style shell

Each row is one editor state, reached the same way on both builds (the editors' own APIs and real clicks
on the document; the after run also clicks the ribbon tab named in the state). Before: main `860f9c3`
(states 27-30 from a detached worktree of it). After: branch `ui`. Full page, no crops. Handover:
[docs/handover/ui1.md](../../handover/ui1.md).

States 20-26 and 29 use `xlsx-012`, whose sheet turns grid lines off (`showGridLines="0"`): Excel shows it
without grid lines too. State 30 is a sheet that keeps them on.

| # | state | before | after |
|---|---|---|---|
| 1 | PPTX: deck open, slide panel on the left, current slide, notes | [before](before/01.png) | [after](after/01.png) |
| 2 | PPTX: text format (Home), editing a title with bold and red applied to the selection | [before](before/02.png) | [after](after/02.png) |
| 3 | PPTX: Insert > Shapes, a rounded rectangle added and filled, selected | [before](before/03.png) | [after](after/03.png) |
| 4 | PPTX: Insert > Pictures, a picture added and selected | [before](before/04.png) | [after](after/04.png) |
| 5 | PPTX: speaker notes pane under the slide, being edited | [before](before/05.png) | [after](after/05.png) |
| 6 | PPTX: New Slide from a layout, the new slide is current in the slide panel | [before](before/06.png) | [after](after/06.png) |
| 7 | PPTX: Duplicate Slide, the copy follows the original in the panel | [before](before/07.png) | [after](after/07.png) |
| 8 | PPTX: slide 1 dragged to position 3 (reorder), slide panel shows the new order | [before](before/08.png) | [after](after/08.png) |
| 9 | PPTX: Delete Slide, the panel shows one slide less | [before](before/09.png) | [after](after/09.png) |
| 10 | PPTX: view-only mode (?mode=view) | [before](before/10.png) | [after](after/10.png) |
| 11 | Word: document open, page on the canvas, Home tab | [before](before/11.png) | [after](after/11.png) |
| 12 | Word: Styles, paragraph 2 set to a heading style and centred | [before](before/12.png) | [after](after/12.png) |
| 13 | Word: Insert > Table, a 3 x 3 table with the caret in it | [before](before/13.png) | [after](after/13.png) |
| 14 | Word: Insert > Pictures, a picture at the top | [before](before/14.png) | [after](after/14.png) |
| 15 | Word: Find and Replace, matches of 'the' highlighted | [before](before/15.png) | [after](after/15.png) |
| 16 | Word: Review > Track Changes on, an insertion and the changes list | [before](before/16.png) | [after](after/16.png) |
| 17 | Word: Review > New Comment, the comments pane | [before](before/17.png) | [after](after/17.png) |
| 18 | Word: References > Insert Footnote, the footnotes pane | [before](before/18.png) | [after](after/18.png) |
| 19 | Word: view-only mode | [before](before/19.png) | [after](after/19.png) |
| 20 | Excel: workbook open before editing (Edit button) | [before](before/20.png) | [after](after/20.png) |
| 21 | Excel: editing, active cell B3 selected (formula bar, headers) | [before](before/21.png) | [after](after/21.png) |
| 22 | Excel: Home > Font, Fill Color and Borders on A1:C4 | [before](before/22.png) | [after](after/22.png) |
| 23 | Excel: View > Freeze Panes at B2 | [before](before/23.png) | [after](after/23.png) |
| 24 | Excel: Data > Filter turned on | [before](before/24.png) | [after](after/24.png) |
| 25 | Excel: Review > New Note on D2 | [before](before/25.png) | [after](after/25.png) |
| 26 | Excel: view-only mode | [before](before/26.png) | [after](after/26.png) |
| 27 | PPTX: Shape Format (fill, outline, alt text, arrange) with the picture selected | [before](before/27.png) | [after](after/27.png) |
| 28 | Word: Table Layout (rows, columns, merge, width) with the caret in the table | [before](before/28.png) | [after](after/28.png) |
| 29 | Excel: active cell G9 holds a formula (formula bar shows =SUM(Widths)) | [before](before/29.png) | [after](after/29.png) |
| 30 | Excel: a sheet that keeps grid lines on (xlsx-004), editing, B3:C5 selected | [before](before/30.png) | [after](after/30.png) |
