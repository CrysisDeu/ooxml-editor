# OOXML Editor · DOCX, XLSX & PPTX for React, JavaScript and Electron

Embed a document viewer and editor in your app. Open a Word document, Excel workbook or PowerPoint deck from your storage, let people edit it in place, then save the changed bytes through your own API. Files are processed on the device.

**[Try the live demo](https://crysisdeu.github.io/ooxml-editor/)** · [React example](examples/react) · [JavaScript](#embed-in-a-web-app) · [Cloud drive](#edit-a-cloud-drive-file-and-save-it-back) · [Electron](#embed-in-electron) · [Format support](#features)

```jsx
import { OfficeEditor } from "@crysisdeu/ooxml-editor/react";

<OfficeEditor file={file} onSave={bytes => drive.write(id, bytes)} />
```

Rendering comes from **[Yuki Yokotani’s office-open-xml-viewer](https://github.com/yukiyokotani/office-open-xml-viewer)** ([@silurus/ooxml](https://ooxml.silurus.dev/), MIT). This project adds the editing UI, targeted XML patches, save verification and integration APIs.

| Try a sample | Preview | Edit |
|---|---|---|
| Word document | [DOCX viewer](https://crysisdeu.github.io/ooxml-editor/viewer/index.html?mode=view&file=samples/article.docx) | [Edit a document](https://crysisdeu.github.io/ooxml-editor/viewer/index.html?mode=edit&file=samples/article.docx) |
| Excel workbook | [XLSX viewer](https://crysisdeu.github.io/ooxml-editor/viewer/index.html?mode=view&file=samples/chart.xlsx) | [Edit a spreadsheet](https://crysisdeu.github.io/ooxml-editor/viewer/index.html?mode=edit&file=samples/chart.xlsx) |
| PowerPoint presentation | [PPTX viewer](https://crysisdeu.github.io/ooxml-editor/viewer/index.html?mode=view&file=samples/slides.pptx) | [Edit a slide](https://crysisdeu.github.io/ooxml-editor/viewer/index.html?mode=edit&file=samples/slides.pptx) |

![Editing text on a PowerPoint slide in the browser](docs/images/pptx-text.png)

- **Local rendering.** TypeScript controls the UI. WebAssembly renders files and IronCalc recalculates spreadsheets. No Python, Office installation or document backend is required.
- **On-demand editing.** Read-only previews skip the editor modules. Editable views support downloading the result or handing it back to your app.
- **Targeted saves.** The editors patch XML ranges and preserve untouched package parts byte for byte. The [round-trip test harness](docs/lossless.md) checks the scope of edits offline. Font substitutions and unsupported features can still affect rendering.

## Embed in a web app

Install the [GitHub preview release](https://github.com/CrysisDeu/ooxml-editor/releases/tag/v0.1.0-preview.2) directly with npm. The package includes the renderer, workers and WebAssembly. The default import requires no public folder, asset copy or CDN.

```sh
npm install https://github.com/CrysisDeu/ooxml-editor/releases/download/v0.1.0-preview.2/ooxml-editor.tgz
```

### React

Pass a File from a file input, a URL, or bytes with a filename. React 18+ is an optional peer dependency. See the [runnable Vite app](examples/react).

```jsx
import { OfficeEditor, OfficeViewer } from "@crysisdeu/ooxml-editor/react";

export function Document({ file, readOnly, save, showError }) {
  return readOnly
    ? <OfficeViewer file={file} onError={showError} />
    : <OfficeEditor file={file} onSave={save} onError={showError} />;
}
```

Keep the file reference stable while editing. Changing the file, name, mode or asset path opens a new session. Inline callback changes keep the current session. Use a React key tied to the document ID if the host reuses the same URL for different files. Omit `onSave` to download a copy.

### JavaScript

Add `<div id="preview" style="height:75vh"></div>` to your page. The JavaScript helper defaults to read-only.

```js
import { mountOffice } from "@crysisdeu/ooxml-editor";

const preview = mountOffice(document.querySelector("#preview"), {
  file: "/files/report.docx",
});
// Call preview.destroy() when the view unmounts.
```

### Edit a cloud drive file and save it back

Keep credentials, permissions and version checks in your app. Fetch the file once and pass its bytes to the editor. Capture the original ID when mounting so that changing the selection in the drive cannot redirect a save to a different file.

```js
import { mountOffice } from "@crysisdeu/ooxml-editor";

// Your storage adapter returns { bytes, version } and supports conditional writes.
export async function openDriveFile(container, drive, { id, name, canEdit }, showError) {
  const current = await drive.read(id);
  let version = current.version;
  return mountOffice(container, {
    name,                            // e.g. "Budget.xlsx"
    file: current.bytes,             // Blob, Uint8Array or ArrayBuffer
    mode: canEdit ? "edit" : "view",
    async onSave(bytes) {
      const saved = await drive.write(id, bytes, { ifMatch: version });
      version = saved.version;
    },
    onError: showError,
  });
}
```

The host must enforce permissions and reject stale writes. Show a conflict or retry action if a save fails. Check `editor.saving` before navigating away. While a write is pending, another save triggers `onError`. A successful write does not include edits made after Save was pressed. Remount the editor to open a different file.

### Embed in Electron

Run the [desktop example](web/electron.cjs) after building the site with `npm run build:web`:

```sh
npx --yes --package=electron@45.8.2 electron web/electron.cjs
```

The example serves bundled assets through a [registered app protocol](https://www.electronjs.org/docs/latest/api/protocol), with no localhost server. On custom schemes, Excel uses the viewer’s default font fallback because its optional font stylesheet requires HTTP(S). Text metrics can differ from the web preview. Keep the renderer sandboxed. For a desktop file manager, expose a narrow, permission-checked storage API through a [preload bridge](https://www.electronjs.org/docs/latest/tutorial/context-isolation). Use the same adapter as the drive example and pass bytes instead of filesystem paths.

### Local files and AI drafts

Pass a browser File directly or a Blob with a name such as `proposal.pptx`. The helper mounts a same-origin iframe and releases its temporary URL on `destroy()`. Omit `onSave` to download a copy. With a callback, your app handles storage, errors and confirmation. Excel sends bytes when the user presses its Save button.

The direct import uses a same-origin iframe with local blob URLs for modules, workers and WASM. It uses the default font fallback. For sites with restrictive content security policies or custom fonts, use the static deployment below. Fetch private URLs in the host and pass bytes to keep access tokens out of the frame address. Serve untrusted files on an isolated origin using a plain iframe without same-origin callbacks.

### Plain HTML

For a static deployment, copy the contents of `node_modules/@crysisdeu/ooxml-editor/assets/` to a directory served by your app. Set `assets: "/office/"` on the JavaScript or React API to use that directory explicitly. With the assets served at `/office/`, no JavaScript wrapper is needed. Encode the file URL with `encodeURIComponent` when constructing the query. URLs must be fetchable from the viewer origin.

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
