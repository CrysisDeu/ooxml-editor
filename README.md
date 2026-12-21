# OOXML Editor · DOCX, XLSX & PPTX viewer and editor

Preview and edit Word, Excel and PowerPoint files inside a web app. Documents open in the browser, so a user can review an AI-generated report, correct a spreadsheet or change a slide without uploading it to a conversion service.

**[Try the playground](https://crysisdeu.github.io/ooxml-editor/)** · [Embed in a web app](#embed-in-a-web-app) · [Run from source](#quick-start) · [Format support](#features) · [Save verification](#the-lossless-promise)

| Try a sample | Preview | Edit |
|---|---|---|
| Word document | [DOCX viewer](https://crysisdeu.github.io/ooxml-editor/viewer/index.html?mode=view&file=samples/article.docx) | [Edit a document](https://crysisdeu.github.io/ooxml-editor/viewer/index.html?mode=edit&file=samples/article.docx) |
| Excel workbook | [XLSX viewer](https://crysisdeu.github.io/ooxml-editor/viewer/index.html?mode=view&file=samples/chart.xlsx) | [Edit a spreadsheet](https://crysisdeu.github.io/ooxml-editor/viewer/index.html?mode=edit&file=samples/chart.xlsx) |
| PowerPoint presentation | [PPTX viewer](https://crysisdeu.github.io/ooxml-editor/viewer/index.html?mode=view&file=samples/slides.pptx) | [Edit a slide](https://crysisdeu.github.io/ooxml-editor/viewer/index.html?mode=edit&file=samples/slides.pptx) |

![Editing text on a PowerPoint slide in the browser](docs/images/pptx-text.png)

- **Local rendering.** The TypeScript UI uses [@silurus/ooxml](https://ooxml.silurus.dev/) for rendering and IronCalc for spreadsheet recalculation. The browser loads WebAssembly, fonts and workers from static assets. No Python, Office installation or document backend is required.
- **On-demand editing.** Read-only previews skip the editor modules. Editable views support downloading the result or handing it back to your app.
- **Targeted saves.** The editors patch XML ranges and preserve untouched package parts byte for byte. The [round-trip test harness](docs/lossless.md) checks the scope of edits offline. Font substitutions and unsupported features can still affect rendering.

## Embed in a web app

The [browser package](https://crysisdeu.github.io/ooxml-editor/ooxml-editor.tgz) is an npm-compatible tarball served by GitHub Pages. You can also build it with `npm run build:web` after `npm ci` and install `dist/pages/ooxml-editor.tgz`. Use a versioned copy for reproducible deployments.

```sh
npm install https://crysisdeu.github.io/ooxml-editor/ooxml-editor.tgz
# Copy into a new static directory. Repeat this step after upgrades.
mkdir -p public/office
cp -R node_modules/@crysisdeu/ooxml-editor/assets/. public/office/
```

Add `<div id="preview" style="height:75vh"></div>` to your page.

```js
import { mountOffice } from "@crysisdeu/ooxml-editor";

const preview = mountOffice(document.querySelector("#preview"), {
  file: "/files/report.docx",
  mode: "view",
});
// Call preview.destroy() when the view unmounts.
```

### Edit a file returned by an AI agent

Pass a browser File or a Blob with its original filename. The integration uses a same-origin iframe and revokes its temporary object URL when destroyed.

```js
import { mountOffice } from "@crysisdeu/ooxml-editor";

export function reviewDraft(container, blob, saveDraft) {
  return mountOffice(container, {
    file: blob,
    name: "proposal.pptx",
    mode: "edit",
    onSave: (bytes, name) => saveDraft(new File([bytes], name)),
  });
}
```

Omit `onSave` to download the edited file. With a callback, your app handles storage, errors and confirmation. Excel sends the workbook on **Download**. For a custom static path, set `assets: "/my-app/office/"`. For URLs with access tokens, fetch them in the host and pass a Blob. Use a separate origin for untrusted files and a plain iframe without same-origin callbacks.

### Plain HTML

With the assets served at `/office/`, no JavaScript wrapper is needed. Encode the file URL with `encodeURIComponent` when constructing the query. URLs must be fetchable from the viewer origin.

```html
<iframe title="Quarterly report" src="/office/index.html?mode=view&file=/files/report.docx"
        width="100%" height="800"></iframe>
```

Static hosting needs JavaScript MIME types for `.mjs` and `.js` and `application/wasm` for `.wasm`. Opening `index.html` directly via `file://` is unsupported.

The screenshots below are full-page captures of the demo app (`npm run demo`) at 1400 px wide, made on free
templates from SlidesCarnival (CC BY 4.0, see [Sample document credits](#sample-document-credits)); every one
shows a real edit made through the ribbon, the mouse or the keyboard. The template files are not in this
repository.

## Features

### PowerPoint (PPTX)

| | |
|---|---|
| **Slides**: add a slide from a layout, duplicate, delete, drag to reorder in the slide list. | ![A travel deck with a duplicated slide and a new slide in the slide list](docs/images/pptx-slides.png) |
| **Text**: click a placeholder or text box and type (IME, undo/redo); bold, italic, underline, colour, size, alignment, bullets, line spacing. | ![A deck title with the last word made italic and underlined, and 2026 typed after it](docs/images/pptx-text.png) |
| **Tables**: click a cell, type, Tab and Shift+Tab between cells. | ![A SWOT table: a bullet added in one cell, then Tab moved to the next cell and its text retyped](docs/images/pptx-table.png) |
| **Shapes and pictures**: insert basic shapes and lines, insert a picture from a file or the clipboard, move, resize, z-order, alt text. | ![A rounded rectangle with text and a resized, moved chart picture on a new slide](docs/images/pptx-shapes.png) |
| **Speaker notes**: edit the notes of a slide in the notes pane. | ![Speaker notes being typed under a slide](docs/images/pptx-notes.png) |

Also: copy, cut and paste of shapes and slides, within a deck and between decks. Full list:
[docs/stories/pptx.md](docs/stories/pptx.md).

### Word (DOCX)

| | |
|---|---|
| **Styles and formatting**: the style gallery, font, size, colour, highlight, bold, italic, underline, alignment, indents, spacing. | ![An HR report: a paragraph set to Heading 1 and a phrase made bold and teal](docs/images/docx-styles.png) |
| **Tables**: insert from the grid picker, type, Tab to the next cell (Tab in the last cell adds a row), rows and columns. | ![A policy document with a new two-column table, and the grid picker open over a 4x3 choice](docs/images/docx-table.png) |
| **Pictures**: insert from a file, set the width and the alt text. | ![A line-chart picture inserted and centred in a quarterly report](docs/images/docx-image.png) |
| **Tracked changes and comments**: insertions and deletions with author and date, accept or reject; comments with replies, resolve, edit, delete. | ![A tracked insertion and deletion in a quarterly report, and a comment in the side panel](docs/images/docx-review.png) |
| **Find and replace**: every match highlighted, match case, next and previous, replace one or all. | ![Every match of "quarter" highlighted, with the Replace panel open](docs/images/docx-find.png) |

Also: typing, Enter and joins, lists, headers and footers, page breaks, hyperlinks, footnotes. Full list:
[docs/stories/docx.md](docs/stories/docx.md).

### Excel (XLSX)

| | |
|---|---|
| **Formula bar and grid**: type values and formulas in a cell or the formula bar; IronCalc recalculates. | ![An inventory report: a formula being typed in a cell under the totals](docs/images/xlsx-formula.png) |
| **Cell formats and borders**: font, size, colour, fill, borders, number formats, alignment, wrap, indent, format painter. | ![An HR report: a block made bold with a green fill and all borders, a column set to two decimals in blue](docs/images/xlsx-format.png) |
| **Merge**: merge and centre, unmerge; row heights and column widths. | ![A note merged and centred across the table, bold, in a taller row](docs/images/xlsx-merge.png) |
| **Freeze panes**: freeze rows, columns or both. | ![The header rows and first column frozen while the sheet scrolls down and right](docs/images/xlsx-freeze.png) |
| **Sort and filter**: sort a block with or without a header row; auto filter by values. | ![An inventory table sorted by value, largest first, and filtered by category, with filter buttons on the header](docs/images/xlsx-sort-filter.png) |
| **Data validation**: dropdown lists from items or a range. | ![The dropdown list of a Status cell open, showing Active, Paused, Completed, Scheduled](docs/images/xlsx-dropdown.png) |
| **Notes**: add, edit and delete cell notes. | ![A note shown on hover over an attendance cell](docs/images/xlsx-note.png) |
| **Sheet tabs**: add, rename, move and delete sheets; tab colours and hidden sheets are kept. | ![Sheet tabs: two new sheets added and renamed](docs/images/xlsx-tabs.png) |

Also: insert and delete rows and columns, fill down and right, find and replace. Full list:
[docs/stories/xlsx.md](docs/stories/xlsx.md).

### View-only mode

Add `?mode=view` to the demo address: it loads no editor code and shows the file read-only.

| PPTX | DOCX | XLSX |
|---|---|---|
| ![A consulting deck in view-only mode](docs/images/pptx-view.png) | ![A multi-page quarterly report in view-only mode](docs/images/docx-view.png) | ![A campaign report workbook in view-only mode](docs/images/xlsx-view.png) |

See [Plain HTML](#plain-html) for a static iframe embed.

## Quick start

Needs Node.js 24 (tested with 24.19) and npm.

```bash
git clone https://github.com/CrysisDeu/ooxml-editor.git
cd ooxml-editor
npm ci                  # also applies the small fixes in scripts/patch-ooxml.mjs to @silurus/ooxml
npm run build
npm run demo            # http://127.0.0.1:8780/ (PORT=0 picks a free port)
```

Open a `.pptx`, `.xlsx` or `.docx` file with **Open**. The server binds 127.0.0.1 only and files stay in the
browser. For an XLSX file, press **Edit workbook** to start editing.

To build the full site and npm tarball, use `npm run build:web`. The standalone viewer is in
`apps/demo/dist/` and the Pages site is in `dist/pages/`. Run `OOXML_CHROMIUM=/path/to/chrome npm run test:web`
to check all three formats at a nested URL. See [deployment notes](web/DEPLOY.md).

## Tests

```bash
npm test                # private-sample guard, story check, build, all unit tests
```

The browser tests need Chromium and LibreOffice; the harness needs libxml2's `xmllint` on `PATH`
(Debian/Ubuntu: `libxml2-utils`):

```bash
export OOXML_CHROMIUM=/path/to/chrome   # e.g. a Playwright Chromium build
export OOXML_SOFFICE=/path/to/soffice   # default /usr/local/bin/soffice
npm run build
npm run e2e             # PPTX
npm run e2e:docx        # DOCX
npm run e2e:stories     # the generated story cases (PPTX, XLSX, DOCX) in the browser
(cd packages/xlsx-editor && node e2e/run.mjs)   # XLSX
node scripts/sweep.mjs docx 0 3        # real-file false-alarm sweep, shard 0 of 3 (also pptx, xlsx)
```

How to run each suite, the corpus variables, the property-test seeds and the resource limits are in
[CONTRIBUTING.md](CONTRIBUTING.md).

## The lossless promise

Every editor saves through `packages/opc-patch` and declares what it changed. The harness
(`packages/roundtrip-harness`, rules L1-L14) checks that nothing else changed: every other part is
byte-identical, the edited parts differ only in the declared elements, the result validates against the
ECMA-376 schemas and reopens, and the change matches what the user actually did. Check one save by hand:

```bash
node packages/roundtrip-harness/dist/src/cli.js original.pptx saved.pptx --edit ppt/slides/slide1.xml#a:t
```

What the rules and the expected-result oracle cannot prove is listed in
[docs/lossless.md](docs/lossless.md) ("What these rules cannot prove" and "What the expected-result oracle cannot
prove"). Independent reviews are in [docs/reviews/](docs/reviews/), the latest state in
[docs/handover/r18.md](docs/handover/r18.md).

## Packages

| package | what it is |
|---|---|
| `packages/opc-patch` | Open a package, read parts, locate XML elements with source offsets, replace a range, save losslessly. The interface every editor uses: `src/types.ts`. |
| `packages/pptx-editor` | PPTX editing ([docs/handover/f1.md](docs/handover/f1.md)). |
| `packages/xlsx-editor` | XLSX editing with IronCalc recalculation ([docs/handover/f2.md](docs/handover/f2.md)). |
| `packages/docx-editor` | DOCX editing ([docs/handover/f3.md](docs/handover/f3.md)). |
| `packages/ooxml-keys` | `keyOf`: the L11 key of an element, shared by the harness and the editors. |
| `packages/input-recorder` | Records what the user did in the app shell, for the harness's expected-result oracle (L14, [r17](docs/handover/r17.md)). |
| `packages/roundtrip-harness` | Checks a save against [docs/lossless.md](docs/lossless.md). CLIs: `ooxml-roundtrip`, `ooxml-probe`, `ooxml-resave`, `ooxml-run-all`. |
| `apps/demo` | One demo page for all three formats in one Office-style shell (icons from `@fluentui/svg-icons`, MIT; [ui1](docs/handover/ui1.md), [ui2](docs/handover/ui2.md)), and the browser tests. |

`npm install` applies small fixes to `@silurus/ooxml` (`scripts/patch-ooxml.mjs`; each with its upstream diff in
`scripts/ooxml-patches/upstream/`). The XLSX viewer gets metric-compatible stand-ins for the Office fonts
(Fontsource Carlito, Caladea, Arimo, Tinos, Cousine, Gelasio; OFL-1.1).

Private samples never go in this repository (`.gitignore`, and `npm run check-private` fails on a tracked one).

## Licence

MIT ([LICENSE](LICENSE)). Dependencies, copied files and their licences:
[THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md).

This project is not affiliated with, endorsed by or sponsored by Microsoft. Office file formats are
ECMA-376 / ISO/IEC 29500 standards; the demo's ribbon uses the familiar command names so people find commands
where they expect them, with its own badge and colours.

## Sample document credits

The screenshots show these free templates from [SlidesCarnival](https://www.slidescarnival.com/), used under
[Creative Commons Attribution 4.0 International](https://creativecommons.org/licenses/by/4.0/) (see SlidesCarnival's
[templates licence](https://www.slidescarnival.com/terms-of-use)). The photos inside them come from Pexels and
Pixabay, as each template's own credits say. The screenshots show the templates edited in this app. The template
files themselves are not redistributed here.

| template | screenshots |
|---|---|
| [Tourism in Spain](https://www.slidescarnival.com/template/tourism-in-spain/157840) | `pptx-slides`, `pptx-text`, `pptx-shapes`, `pptx-notes` |
| [Minimal Branding Kit](https://www.slidescarnival.com/template/minimal-branding-kit/38657) | `pptx-table` |
| [McKinsey Consulting Report](https://www.slidescarnival.com/template/mckinsey-consulting-report-slides/209874) | `pptx-view` |
| [Monthly HR Report Doc](https://www.slidescarnival.com/template/monthly-hr-report-doc/343062) | `docx-styles` |
| [SaaS Policy](https://www.slidescarnival.com/template/saas-policy/343558) | `docx-table` |
| [Small Business Quarterly Report Doc](https://www.slidescarnival.com/template/small-business-quarterly-report-doc/343013) | `docx-view`, `docx-image`, `docx-review`, `docx-find` |
| [Campaign Performance Report Sheet](https://www.slidescarnival.com/template/campaign-performance-report-sheet/343191) | `xlsx-view`, `xlsx-freeze`, `xlsx-dropdown` |
| [Monthly Inventory Report Sheet](https://www.slidescarnival.com/template/monthly-inventory-report-sheet/343060) | `xlsx-formula`, `xlsx-sort-filter` |
| [HR Annual Report Sheet](https://www.slidescarnival.com/template/hr-annual-report-sheet/343095) | `xlsx-format`, `xlsx-note` |
| [Market Share Report Sheet](https://www.slidescarnival.com/template/market-share-report-sheet/343188) | `xlsx-merge`, `xlsx-tabs` |

All templates: author SlidesCarnival (Canva Pty Ltd), licence CC BY 4.0. The two chart pictures inserted in
`pptx-shapes` and `docx-image` were drawn for these screenshots.
