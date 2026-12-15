/**
 * The DOCX commands (f3) in the ribbon: styles, paragraph and character formatting, find and
 * replace, tables, pictures, links, footnotes, comments, tracked changes. Built by the DOCX
 * editor bundle (docx-edit-entry), so view-only mode never loads it. Each control goes into a
 * ribbon slot of index.html (`data-slot`), under the tab and group Word puts it in; the
 * lists (changes, comments, footnotes) open in the task pane on the right. Icons are named
 * in `data-icon`; the shell (ribbon.ts, in the viewer bundle) draws them.
 */
import type { DocxEditor } from "@ooxml-editor/docx-editor";

/** Word's highlight colours ([ECMA-376] ST_HighlightColor), with Word's names. */
const HIGHLIGHT: [string, string][] = [["yellow", "Yellow"], ["green", "Bright Green"], ["cyan", "Turquoise"], ["magenta", "Pink"], ["blue", "Blue"], ["red", "Red"], ["lightGray", "Gray-25%"]];
const FONTS = ["Aptos", "Arial", "Calibri", "Cambria", "Courier New", "Georgia", "Noto Sans", "Segoe UI", "Times New Roman", "Verdana"];
const SIZES = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48, 72];

function el<K extends keyof HTMLElementTagNameMap>(tag: K, props: Partial<HTMLElementTagNameMap[K]> & { dataset?: Record<string, string> } = {}, ...kids: (Node | string)[]): HTMLElementTagNameMap[K] {
  const e = document.createElement(tag);
  const { dataset, ...rest } = props;
  Object.assign(e, rest);
  if (dataset) Object.assign(e.dataset, dataset);
  e.append(...kids);
  return e;
}

/** A plain button for the task pane, keeping the focus (and the IME) in the document. */
function btn(id: string, label: string, title: string, onClick: () => unknown): HTMLButtonElement {
  const b = el("button", { id, title, textContent: label });
  b.addEventListener("pointerdown", (e) => (e.preventDefault(), e.stopPropagation()));
  b.addEventListener("click", () => void onClick());
  return b;
}

/** A ribbon button: icon, optional label, tooltip. `large` is the tall button with the name under the icon. */
function rb(id: string, ic: string, label: string, title: string, onClick: () => unknown, large = false): HTMLButtonElement {
  const b = el("button", { id, title, className: large ? "b lg" : "b" });
  if (!label) b.setAttribute("aria-label", title.replace(/ \(.*$|:.*$/, ""));
  b.dataset.icon = ic;
  if (label) b.append(el("span", { textContent: label }));
  b.addEventListener("pointerdown", (e) => (e.preventDefault(), e.stopPropagation()));
  b.addEventListener("click", () => void onClick());
  return b;
}

/** A ribbon button that opens a native select laid over it (the platform's menu, keyboard and screen-reader support). */
function dd(sel: HTMLSelectElement, ic: string, label: string, title: string, large = false): HTMLLabelElement {
  const l = el("label", { className: `b dd${large ? " lg" : ""}`, title });
  l.dataset.icon = ic;
  if (label) l.append(el("span", { textContent: label }));
  l.append(sel);
  return l;
}

export interface DocxTools {
  destroy(): void;
}

/** Mount the commands into the ribbon slots (`slot(name)`) and the task pane `side`. */
export function mountDocxTools(ed: DocxEditor, slot: (name: string) => HTMLElement, side: HTMLElement): DocxTools {
  const used = new Set<HTMLElement>();
  const put = (name: string, ...kids: (Node | string)[]) => {
    const s = slot(name);
    used.add(s);
    s.append(...kids);
  };
  const row = (...kids: (Node | string)[]) => el("div", { className: "row" }, ...kids);
  side.replaceChildren();
  const back = () => ed.focus();
  const run = (p: Promise<unknown>) => void p.then(back, back);
  // Inputs take the focus; the editor keeps its selection meanwhile, and Enter applies.
  const onEnter = (input: HTMLInputElement, f: () => void) => input.addEventListener("keydown", (e) => {
    if (e.key === "Enter" && !e.isComposing) (e.preventDefault(), f());
    // Escape still reaches the ribbon, which closes the panel and gives the document the focus (review 13, finding 8).
    if (e.key !== "Escape") e.stopPropagation();
  });
  const list = (id: string, values: (string | number)[]) => el("datalist", { id }, ...values.map((v) => el("option", { value: String(v) })));

  // ---- Home > Styles ----
  const styles = ed.paragraphStyles();
  const def = styles.all.find((s) => s.isDefault)?.id;
  const applyStyle = (v: string) => run(ed.setParagraph("pStyle", v === def ? "" : v));
  const style = el("select", { id: "dx-style", title: "Styles: every paragraph style of this file", className: "box" });
  style.append(el("option", { value: "", textContent: "Style…" }));
  for (const q of styles.quick) style.append(el("option", { value: q.id ?? `missing:${q.label}`, textContent: q.id ? q.label : `${q.label} (not in this file)`, disabled: !q.id }));
  const quickIds = new Set(styles.quick.map((q) => q.id));
  const others = styles.all.filter((s) => !quickIds.has(s.id));
  if (others.length) {
    const g = el("optgroup", { label: "This file's styles" });
    for (const s of others) g.append(el("option", { value: s.id, textContent: s.name }));
    style.append(g);
  }
  style.addEventListener("change", () => {
    const v = style.value;
    style.value = "";
    if (v) applyStyle(v);
  });
  // The Styles gallery, as Word's: tiles drawn in each style's look (Word's shortlist first, greyed when the file
  // lacks it, then the file's other paragraph styles), up / down to scroll it by a row, More for the whole list.
  const LOOK: Record<string, string> = { Title: "t", "Heading 1": "h1", "Heading 2": "h2", "Heading 3": "h2", Subtitle: "st" };
  const tiles = el("div", { className: "tiles", role: "group" });
  tiles.setAttribute("aria-label", "Styles");
  const tile = (id: string, label: string, styleId: string | null, look: string) => {
    const b = el("button", { id, className: `b ${look}`, title: styleId ? `${label}: apply the ${label} style to the paragraph` : `${label}: not in this file`, disabled: !styleId });
    b.append(el("span", { className: "sample", textContent: "AaBbCc" }), el("span", { className: "nm", textContent: label }));
    b.addEventListener("pointerdown", (e) => (e.preventDefault(), e.stopPropagation()));
    b.addEventListener("click", () => styleId && applyStyle(styleId));
    return b;
  };
  styles.quick.forEach((q, n) => tiles.append(tile(`dx-qs-${n}`, q.label, q.id, LOOK[q.label] ?? "")));
  others.forEach((st, n) => tiles.append(tile(`dx-st-${n}`, st.name, st.id, LOOK[st.name] ?? "")));
  const scroll = (d: number) => tiles.scrollBy({ top: d * 58 });
  const more = dd(style, "chevron_down", "", "More: every paragraph style of this file");
  more.classList.add("more");
  const gallery = el("div", { className: "gallery" }, tiles, el("div", { className: "gnav" }, rb("dx-st-up", "chevron_up", "", "Previous row of styles", () => scroll(-1)), rb("dx-st-down", "chevron_down", "", "Next row of styles", () => scroll(1)), more));
  put("dx-styles", gallery);

  // ---- Home > Paragraph ----
  const ALIGN: [string, string, string][] = [["left", "text_align_left", "Align Left (Ctrl+L)"], ["center", "text_align_center", "Center (Ctrl+E)"], ["right", "text_align_right", "Align Right (Ctrl+R)"], ["both", "text_align_justify", "Justify (Ctrl+J)"]];
  const line = el("select", { id: "dx-line" });
  line.append(el("option", { value: "", textContent: "Line and Paragraph Spacing", hidden: true }));
  for (const [v, t] of [["240", "1.0"], ["276", "1.15"], ["360", "1.5"], ["480", "2.0"]]) line.append(el("option", { value: v!, textContent: t! }));
  line.addEventListener("change", () => {
    const v = Number(line.value);
    line.value = "";
    if (v) run(ed.setParagraph("spacing", { line: v, lineRule: "auto" }));
  });
  const indent = (d: number) => run(ed.indentBy(d));
  put("dx-para1", rb("dx-outdent", "text_indent_decrease_ltr", "", "Decrease Indent (Ctrl+Shift+M)", () => indent(-720)), rb("dx-indent", "text_indent_increase_ltr", "", "Increase Indent (Ctrl+M)", () => indent(720)), dd(line, "text_line_spacing", "", "Line and Paragraph Spacing"));
  put("dx-para2", ...ALIGN.map(([v, ic, t]) => rb(`dx-align-${v}`, ic, "", t, () => run(ed.setParagraph("jc", v as "left")))));

  // ---- Layout > Paragraph: spacing before / after ----
  const before = el("input", { id: "dx-before", type: "number", min: "0", step: "6", className: "box tiny", title: "Spacing Before (pt), Enter applies" });
  const after = el("input", { id: "dx-after", type: "number", min: "0", step: "6", className: "box tiny", title: "Spacing After (pt), Enter applies" });
  const spacing = () => run(ed.setParagraph("spacing", { before: before.value === "" ? undefined : Math.round(Number(before.value) * 20), after: after.value === "" ? undefined : Math.round(Number(after.value) * 20) }));
  onEnter(before, spacing);
  onEnter(after, spacing);
  put("dx-spacing", el("div", { className: "cap" }, "Spacing"), row(el("label", { className: "chk" }, "Before ", before, " pt")), row(el("label", { className: "chk" }, "After ", after, " pt")));

  // ---- Home > Font ----
  const font = el("input", { id: "dx-font", placeholder: "Font", title: "Font (type a name, Enter applies)", className: "box font" });
  font.setAttribute("list", "dx-fonts");
  onEnter(font, () => run(ed.setCharacter("rFonts", font.value)));
  const size = el("input", { id: "dx-size", type: "number", min: "1", max: "1638", step: "0.5", placeholder: "Size", title: "Font Size (pt), Enter applies", className: "box size" });
  size.setAttribute("list", "dx-sizes");
  onEnter(size, () => run(ed.setCharacter("sz", size.value === "" ? "" : Math.round(Number(size.value) * 2))));
  put("dx-font", font, list("dx-fonts", FONTS), size, list("dx-sizes", SIZES));
  const color = el("input", { id: "dx-color", type: "color", value: "#c00000" });
  const colorBtn = el("label", { className: "b clr", title: "Font Color" });
  colorBtn.dataset.icon = "text_color";
  colorBtn.append(color, el("i", { className: "bar" }));
  color.addEventListener("change", () => (colorBtn.style.setProperty("--c", color.value), run(ed.setCharacter("color", color.value.slice(1)))));
  const hl = el("select", { id: "dx-highlight" });
  hl.append(el("option", { value: "-", textContent: "Text Highlight Color", hidden: true }), el("option", { value: "", textContent: "No Color" }));
  for (const [v, t] of HIGHLIGHT) hl.append(el("option", { value: v, textContent: t }));
  hl.addEventListener("change", () => {
    const v = hl.value;
    hl.value = "-";
    if (v !== "-") run(ed.setCharacter("highlight", v));
  });
  put("dx-char", dd(hl, "highlight", "", "Text Highlight Color"), colorBtn);

  // ---- Home > Editing: find and replace ----
  const q = el("input", { id: "dx-find", placeholder: "Find", className: "box find", title: "Find (Ctrl+F): type, then Enter finds" });
  const r = el("input", { id: "dx-replace", placeholder: "Replace with", className: "box find", title: "Replace with: the text to put instead; Enter replaces this match" });
  // Review 13, finding 8: Word's Replace has its own "Find what" box; it is the Find box's text, in both places.
  const rq = el("input", { id: "dx-replace-find", placeholder: "Find what", className: "box find", title: "Find what (Ctrl+H): the text to replace" });
  const mc = el("input", { id: "dx-case", type: "checkbox" });
  const count = el("span", { id: "dx-count", className: "dx-count" });
  const doFind = () => run(ed.find(q.value, { matchCase: mc.checked }));
  onEnter(q, doFind);
  q.addEventListener("input", () => (rq.value = q.value));
  rq.addEventListener("input", () => (q.value = rq.value));
  /** Replace (one or all): finds the "Find what" text first, so it works without the Find panel (the editor says so when that box is empty). */
  const replace = (all: boolean) =>
    run(
      (async () => {
        await ed.find(rq.value, { matchCase: mc.checked });
        return all ? ed.replaceAll(r.value) : ed.replace(r.value);
      })(),
    );
  onEnter(rq, () => replace(false));
  onEnter(r, () => replace(false));
  mc.addEventListener("change", doFind);
  // Word's Editing group: Find and Replace open small panels with the boxes (Word opens the Navigation pane / a dialog).
  const menu = (id: string, ic: string, label: string, title: string, ...kids: (Node | string)[]) => {
    const b = rb(`${id}-btn`, ic, label, title, () => undefined);
    b.classList.add("dd");
    b.setAttribute("aria-haspopup", "menu");
    b.setAttribute("aria-expanded", "false");
    b.setAttribute("aria-controls", `m-${id}`);
    const m = el("div", { id: `m-${id}`, className: "menu panel", hidden: true }, ...kids);
    m.setAttribute("role", "dialog");
    m.setAttribute("aria-label", label);
    return el("div", { className: "menuwrap" }, b, m);
  };
  // Side by side: each panel opens under its own button and never covers the other.
  put(
    "dx-editing",
    row(menu("dxfind", "search", "Find", "Find (Ctrl+F): find text in the document", row(q, rb("dx-prev", "chevron_up", "", "Previous: go to the previous match", () => run(ed.findNext(-1))), rb("dx-next", "chevron_down", "", "Next: go to the next match", () => run(ed.findNext(1))), count), row(el("label", { className: "chk" }, mc, " Match case"))),
    menu("dxrepl", "arrow_swap", "Replace", "Replace (Ctrl+H): replace text in the document", row(rq), row(r), row(rb("dx-replace-one", "arrow_swap", "Replace", "Replace: replace this match", () => replace(false)), rb("dx-replace-all", "arrow_repeat_all", "Replace All", "Replace All: replace every match", () => replace(true))))),
  );

  // ---- Review > Tracking ----
  const track = el("input", { id: "dx-track", type: "checkbox" });
  const author = el("input", { id: "dx-author", placeholder: "Author", value: "ooxml-editor", title: "User name for new revisions", className: "box short" });
  track.addEventListener("change", () => run(ed.setTrackChanges(track.checked, author.value)));
  const show = el("input", { id: "dx-show", type: "checkbox" });
  show.addEventListener("change", () => run(ed.setShowChanges(show.checked)));
  onEnter(author, () => run(ed.setTrackChanges(track.checked, author.value)));
  const toggle = (input: HTMLInputElement, ic: string, label: string, title: string, large = false) => {
    const l = el("label", { className: `b${large ? " lg" : ""}`, title });
    l.dataset.icon = ic;
    l.append(el("span", { textContent: label }), input);
    // The checkbox lies over the button; aria-pressed mirrors it for the look.
    const sync = () => l.setAttribute("aria-pressed", String(input.checked));
    input.addEventListener("change", sync);
    sync();
    return Object.assign(l, { sync });
  };
  const trackBtn = toggle(track, "document_edit", "Track Changes", "Track Changes (Ctrl+Shift+E): record typing, deleting and formatting as revisions", true);
  const showBtn = toggle(show, "eye", "Show Markup", "Show Markup: draw tracked changes (slower on long files)");
  for (const i of [track, show]) Object.assign(i.style, { position: "absolute", inset: "0", opacity: "0", margin: "0", width: "100%", height: "100%", cursor: "pointer" });
  let panel: "" | "changes" | "comments" | "notes" = "";
  let drawn = "";
  const drawChanges = (force = false) => {
    if (panel !== "changes") return;
    const list = ed.revisions();
    // Redraw only when the list changed: a redraw between pointerdown and click would lose the click.
    const sig = JSON.stringify(list);
    if (sig === drawn && !force) return;
    drawn = sig;
    side.replaceChildren(
      el("h2", { textContent: `Revisions (${list.length})` }),
      el("div", {}, btn("dx-accept-all", "Accept All", "Accept every change", () => run(ed.resolveRevision(null, true))), " ", btn("dx-reject-all", "Reject All", "Reject every change", () => run(ed.resolveRevision(null, false))), " ", btn("dx-changes-close", "Close", "Close the pane", () => ((panel = ""), (drawn = ""), side.replaceChildren(), pressPanes()))),
      el("ul", { className: "dx-revs" }, ...list.map((r) => el("li", { dataset: { rev: r.id } }, el("b", { textContent: r.kind }), ` ${r.author}`, el("span", { textContent: r.text ? `“${r.text}”` : r.date }), btn(`dx-acc-${r.id}`, "Accept", "Accept this change", () => run(ed.resolveRevision(r.id, true))), " ", btn(`dx-rej-${r.id}`, "Reject", "Reject this change", () => run(ed.resolveRevision(r.id, false)))))),
    );
  };

  // ---- Insert > Tables; Table Layout ----
  // Insert > Table: Word's grid (point at the size, click to insert), and Insert Table… with rows and columns typed.
  const tblRows = el("input", { id: "dx-tbl-rows", type: "number", min: "1", max: "100", value: "2", title: "Number of rows", className: "box tiny" });
  const tblCols = el("input", { id: "dx-tbl-cols", type: "number", min: "1", max: "63", value: "3", title: "Number of columns", className: "box tiny" });
  const GR = 8, GC = 10;
  const label = el("div", { className: "cap", textContent: "Insert Table" });
  const grid = el("div", { id: "dx-tbl-grid", className: "tgrid", role: "grid" });
  const mark = (r: number, c: number) => {
    for (const cell of grid.children as HTMLCollectionOf<HTMLElement>) cell.classList.toggle("on", Number(cell.dataset.r) <= r && Number(cell.dataset.c) <= c);
    label.textContent = r && c ? `${c}x${r} Table` : "Insert Table";
  };
  const pop = el("div", { id: "dx-tbl-pop", className: "pop", hidden: true });
  const closePop = () => ((pop.hidden = true), mark(0, 0), tblBtn.setAttribute("aria-expanded", "false"));
  const insert = (r: number, c: number) => (closePop(), run(ed.insertTable(r, c)));
  for (let r = 1; r <= GR; r++)
    for (let c = 1; c <= GC; c++) {
      const cell = el("button", { className: "tcell", dataset: { r: String(r), c: String(c) } });
      cell.setAttribute("aria-label", `${c}x${r} Table`);
      cell.addEventListener("pointerdown", (e) => (e.preventDefault(), e.stopPropagation()));
      cell.addEventListener("pointerenter", () => mark(r, c));
      cell.addEventListener("focus", () => mark(r, c));
      cell.addEventListener("click", () => insert(r, c));
      grid.append(cell);
    }
  const ok = el("button", { id: "dx-tbl-ok", className: "b", textContent: "OK", title: "Insert a table of the rows and columns typed" });
  ok.addEventListener("click", () => insert(Number(tblRows.value), Number(tblCols.value)));
  pop.append(label, grid, el("div", { className: "cap sep", textContent: "Insert Table…" }), row(el("label", { className: "chk" }, "Columns ", tblCols), el("label", { className: "chk" }, "Rows ", tblRows), ok));
  pop.addEventListener("keydown", (e) => (e.key === "Escape" && (closePop(), back()), e.stopPropagation()));
  const tblBtn = rb("dx-tbl-insert", "table_add", "Table", "Table: point at the number of rows and columns, then click", () => {
    if (!pop.hidden) return closePop();
    pop.hidden = false;
    tblBtn.setAttribute("aria-expanded", "true");
  }, true);
  tblBtn.classList.add("dd");
  tblBtn.setAttribute("aria-haspopup", "true");
  document.addEventListener("pointerdown", (e) => !pop.hidden && !(e.target as HTMLElement).closest("#dx-tbl-pop, #dx-tbl-insert") && closePop(), true);
  put("dx-tables", el("div", { className: "popwrap" }, tblBtn, pop));
  const T = (id: string, ic: string, label: string, title: string, f: () => Promise<void>, large = false) => rb(`dx-tbl-${id}`, ic, label, title, () => run(f()), large);
  put(
    "dx-rowscols",
    el("div", { className: "gb rows" }, T("row-delete", "table_delete_row", "Delete Row", "Delete Rows", () => ed.deleteTableRow()), T("col-delete", "table_delete_column", "Delete Column", "Delete Columns", () => ed.deleteTableColumn())),
    T("row-above", "table_insert_row", "Insert Above", "Insert Above", () => ed.insertTableRow(-1), true),
    T("row-below", "table_insert_row", "Insert Below", "Insert Below", () => ed.insertTableRow(1), true),
    el("div", { className: "gb rows" }, T("col-left", "table_insert_column", "Insert Left", "Insert Left", () => ed.insertTableColumn(-1)), T("col-right", "table_insert_column", "Insert Right", "Insert Right", () => ed.insertTableColumn(1))),
  );
  put("dx-merge", T("merge", "table_cells_merge", "Merge Cells", "Merge Cells (in one row)", () => ed.mergeTableCells(), true), T("split", "table_cells_split", "Split Cells", "Split Cells", () => ed.splitTableCell(), true));
  const colW = el("input", { id: "dx-colw", type: "number", min: "0.2", step: "0.1", title: "Width of the caret's column (cm), Enter applies", className: "box tiny" });
  onEnter(colW, () => run(ed.setTableColumnWidth(Math.round((Number(colW.value) / 2.54) * 1440))));
  put("dx-cellsize", row(el("label", { className: "chk", title: "Width of the caret's column" }, "Width ", colW, " cm")));

  // ---- Insert > Illustrations (and the Picture Format commands for the picture at the caret) ----
  const imgFile = el("input", { id: "dx-image-file", type: "file", accept: "image/png,image/jpeg,image/gif", hidden: true });
  imgFile.addEventListener("change", () => {
    const f = imgFile.files?.[0];
    imgFile.value = "";
    if (f) void f.arrayBuffer().then((b) => run(ed.insertImage(new Uint8Array(b), imgAlt.value)));
  });
  const imgW = el("input", { id: "dx-img-w", type: "number", min: "1", title: "Width of the picture at the caret (px), Enter applies", className: "box tiny" });
  onEnter(imgW, () => run(ed.resizePicture(Number(imgW.value))));
  const imgAlt = el("input", { id: "dx-img-alt", placeholder: "Alt Text", title: "Alt Text of the picture at the caret (or of the next picture), Enter applies", className: "box short" });
  onEnter(imgAlt, () => run(ed.setPictureAlt(imgAlt.value)));
  put("dx-pictures", imgFile, rb("dx-image", "image", "Pictures", "Pictures: insert a picture from this device (PNG, JPEG, GIF); paste works too", () => imgFile.click(), true), el("div", { className: "gb rows" }, row(el("label", { className: "chk" }, "Width ", imgW, " px")), row(imgAlt)));

  // ---- Insert > Links ----
  const url = el("input", { id: "dx-link-url", placeholder: "https://…", title: "Address of the link, Enter applies", className: "box find" });
  onEnter(url, () => run(ed.setLink(url.value)));
  put("dx-links", rb("dx-link", "link", "Link", "Link (Ctrl+K): link the selection, or change the link at the caret", () => run(ed.setLink(url.value)), true), el("div", { className: "gb rows" }, url, rb("dx-unlink", "link_dismiss", "Remove Link", "Remove Link at the caret", () => run(ed.removeLink()))));

  // ---- Insert > Pages ----
  put("dx-pages", rb("dx-pagebreak", "document_page_break", "Page Break", "Page Break (Ctrl+Enter)", () => run(ed.insertPageBreak()), true));

  // ---- Review > Comments ----
  const ctext = el("input", { id: "dx-comment-text", placeholder: "Comment on the selection", className: "box find" });
  onEnter(ctext, () => run(ed.addComment(ctext.value).then(() => (ctext.value = ""))));
  const drawComments = async (force = false) => {
    if (panel !== "comments") return;
    const list = await ed.comments();
    const sig = JSON.stringify(list);
    if (sig === drawn && !force) return;
    drawn = sig;
    const top = list.filter((c) => !c.parent);
    const item = (c: (typeof list)[number], depth: number): HTMLElement => {
      const edit = el("textarea", { id: `dx-c-${c.id}-text`, value: c.text, rows: 2 });
      edit.addEventListener("keydown", (e) => e.stopPropagation());
      const reply = el("input", { id: `dx-c-${c.id}-reply-text`, placeholder: "Reply", size: 16 });
      onEnter(reply, () => run(ed.replyComment(c.id, reply.value)));
      return el(
        "li",
        { dataset: { comment: c.id }, className: c.done ? "dx-done" : "" },
        el("b", { textContent: c.author }), ` ${c.done ? "· resolved" : ""}`, el("span", { textContent: c.date }),
        edit,
        el("div", {}, btn(`dx-c-${c.id}-save`, "Save", "Save the text", () => run(ed.editComment(c.id, edit.value))), " ", btn(`dx-c-${c.id}-resolve`, c.done ? "Reopen" : "Resolve", "Resolve", () => run(ed.resolveComment(c.id, !c.done))), " ", btn(`dx-c-${c.id}-delete`, "Delete", "Delete the comment and its replies", () => run(ed.deleteComment(c.id)))),
        ...(depth ? [] : [el("div", {}, reply, " ", btn(`dx-c-${c.id}-reply`, "Reply", "Reply", () => run(ed.replyComment(c.id, reply.value))))]),
        el("ul", {}, ...list.filter((r) => r.parent === c.id).map((r) => item(r, depth + 1))),
      );
    };
    side.replaceChildren(el("h2", { textContent: `Comments (${list.length})` }), btn("dx-comments-close", "Close", "Close the pane", () => ((panel = ""), (drawn = ""), side.replaceChildren(), pressPanes())), el("ul", { className: "dx-comments" }, ...top.map((c) => item(c, 0))));
  };
  const open = (which: "changes" | "comments" | "notes") => {
    panel = panel === which ? "" : which;
    drawn = "";
    pressPanes();
    if (panel === "changes") drawChanges(true);
    else if (panel === "comments") void drawComments(true);
    else if (panel === "notes") void drawNotes(true);
    else side.replaceChildren();
  };
  const commentsBtn = rb("dx-comments", "comment_multiple", "Show Comments", "Show Comments: open the comments pane", () => open("comments"), true);
  put("dx-comments", el("div", { className: "gb rows" }, ctext, rb("dx-comment-add", "comment_add", "New Comment", "New Comment (Ctrl+Alt+M): comment on the selected text", () => run(ed.addComment(ctext.value).then(() => (ctext.value = ""))))), commentsBtn);

  // ---- References > Footnotes ----
  const fnText = el("input", { id: "dx-fn-text", placeholder: "Footnote text", className: "box find" });
  onEnter(fnText, () => run(ed.insertFootnote(fnText.value).then(() => (fnText.value = ""))));
  const drawNotes = async (force = false) => {
    if (panel !== "notes") return;
    const list = await ed.footnotes();
    const sig = JSON.stringify(list);
    if (sig === drawn && !force) return;
    drawn = sig;
    side.replaceChildren(
      el("h2", { textContent: `Footnotes (${list.length})` }),
      btn("dx-notes-close", "Close", "Close the pane", () => ((panel = ""), (drawn = ""), side.replaceChildren(), pressPanes())),
      el("ol", {}, ...list.map((n) => {
        const ta = el("textarea", { id: `dx-fn-${n.id}-text`, value: n.text, rows: 2 });
        ta.addEventListener("keydown", (e) => e.stopPropagation());
        return el("li", { dataset: { note: n.id } }, ta, btn(`dx-fn-${n.id}-save`, "Save", "Save the footnote", () => run(ed.editFootnote(n.id, ta.value))));
      })),
    );
  };
  const notesBtn = rb("dx-notes", "text_footnote", "Show Notes", "Show Notes: open the footnotes pane", () => open("notes"), true);
  put("dx-footnotes", rb("dx-fn-add", "document_footer", "Insert Footnote", "Insert Footnote (Alt+Ctrl+F): insert a footnote at the caret, with the text at the right", () => run(ed.insertFootnote(fnText.value).then(() => (fnText.value = ""))), true), el("div", { className: "gb rows" }, fnText), notesBtn);

  const changes = rb("dx-changes", "text_bullet_list_square_edit", "Reviewing Pane", "Reviewing Pane: list the tracked changes, accept or reject", () => open("changes"), true);
  put("dx-tracking", trackBtn, el("div", { className: "gb rows" }, showBtn, row(el("label", { className: "chk", title: "User name" }, author))), changes);
  const pressPanes = () => {
    changes.setAttribute("aria-pressed", String(panel === "changes"));
    commentsBtn.setAttribute("aria-pressed", String(panel === "comments"));
    notesBtn.setAttribute("aria-pressed", String(panel === "notes"));
  };

  ed.subscribe((s) => {
    count.textContent = s.find ? `${s.find.current + 1}/${s.find.count}` : "";
    track.checked = s.track.on;
    show.checked = s.track.showChanges;
    trackBtn.sync();
    showBtn.sync();
    if (!s.pending) (drawChanges(), void drawComments(), void drawNotes());
  });
  return { destroy: () => (used.forEach((s) => s.replaceChildren()), side.replaceChildren()) };
}
