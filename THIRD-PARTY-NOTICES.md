# Third-party notices

This repository's own code is MIT licensed ([LICENSE](LICENSE), copyright CrysisDeu). It uses, or holds copies of,
the works below. Each keeps its own licence. Versions are the exact pins in `package-lock.json`.

## npm dependencies (installed, not copied into the repository)

`run` = needed by the editors, the demo or the harness; `dev` = build and test tools only.

| package | version | licence | use | source |
|---|---|---|---|---|
| @silurus/ooxml | 0.91.2 | MIT | run | <https://ooxml.silurus.dev> |
| @ironcalc/wasm-xlsx (IronCalc) | 0.9.1 | MIT OR Apache-2.0 | run | <https://github.com/ironcalc/IronCalc> |
| @zip.js/zip.js | 2.25.1 | BSD-3-Clause | run | <https://gildas-lormeau.github.io/zip.js> |
| saxes | 6.0.0 | ISC | run | <https://github.com/lddubeau/saxes> |
| xmlchars | 2.2.0 | MIT | run | (saxes dependency) |
| diff (jsdiff) | 9.0.0 | BSD-3-Clause | run | <https://github.com/kpdecker/jsdiff> |
| fast-formula-parser | 1.0.19 | MIT | run | <https://github.com/LesterLyu/fast-formula-parser> |
| bahttext | 1.1.0 | MIT | run | (fast-formula-parser dependency) |
| bessel | 1.0.2 | Apache-2.0 | run | (fast-formula-parser dependency) |
| chevrotain | 7.1.2 | Apache-2.0 | run | (fast-formula-parser dependency) |
| regexp-to-ast | 0.5.0 | MIT | run | (chevrotain dependency) |
| jstat | 1.9.6 | MIT | run | (fast-formula-parser dependency) |
| file-type | 22.3.0 | MIT | run | <https://github.com/sindresorhus/file-type> |
| @borewit/text-codec | 0.2.3 | MIT | run | (file-type dependency) |
| @tokenizer/inflate | 0.6.1 | MIT | run | (file-type dependency) |
| @tokenizer/token | 0.3.0 | MIT | run | (file-type dependency) |
| strtok3 | 10.8.0 | MIT | run | (file-type dependency) |
| token-types | 6.2.0 | MIT | run | (file-type dependency) |
| ieee754 | 1.2.1 | BSD-3-Clause | run | (token-types dependency) |
| uint8array-extras | 1.6.0 | MIT | run | (file-type dependency) |
| debug | 4.4.3 | MIT | run | (@tokenizer/inflate dependency) |
| ms | 2.1.3 | MIT | run | (debug dependency) |
| playwright-core | 1.57.0 | Apache-2.0 | run (harness, tests) | <https://playwright.dev> |
| @fontsource/carlito | 5.3.1 | OFL-1.1 | run (demo fonts) | <https://fontsource.org/fonts/carlito> |
| @fontsource/caladea | 5.3.1 | OFL-1.1 | run (demo fonts) | <https://fontsource.org/fonts/caladea> |
| @fontsource/arimo | 5.3.1 | OFL-1.1 | run (demo fonts) | <https://fontsource.org/fonts/arimo> |
| @fontsource/tinos | 5.3.1 | OFL-1.1 | run (demo fonts) | <https://fontsource.org/fonts/tinos> |
| @fontsource/cousine | 5.3.1 | OFL-1.1 | run (demo fonts) | <https://fontsource.org/fonts/cousine> |
| @fontsource/gelasio | 5.3.1 | OFL-1.1 | run (demo fonts) | <https://fontsource.org/fonts/gelasio> |
| @fluentui/svg-icons (Fluent UI System Icons) | 1.1.348 | MIT | dev (icons inlined into the demo build) | <https://github.com/microsoft/fluentui-system-icons> |
| esbuild (and its `@esbuild/*` platform binaries) | 0.25.12 | MIT | dev | <https://github.com/evanw/esbuild> |
| fast-check | 4.11.0 | MIT | dev | <https://fast-check.dev> |
| pure-rand | 8.4.2 | MIT | dev | (fast-check dependency) |
| typescript | 5.9.3 | Apache-2.0 | dev | <https://www.typescriptlang.org> |
| @types/node | 24.10.1 | MIT | dev | <https://github.com/DefinitelyTyped/DefinitelyTyped> |
| undici-types | 7.16.0 | MIT | dev | (@types/node dependency) |

## What `npm install` and the demo build put next to those packages

- **@silurus/ooxml (MIT, Copyright (c) 2026 Yuki Yokotani; its own bundled third-party notices ship in the package as `THIRD_PARTY_NOTICES.md`).** `scripts/patch-ooxml.mjs` edits the installed, minified build in
  place (11 table entries). `scripts/ooxml-patches/cf-icon.js` is a painter injected by one of them, and
  `scripts/ooxml-patches/upstream/*.patch` are source diffs against upstream v0.91.2. Both are changes to MIT code and
  are offered under the same MIT terms.
- **Fonts (SIL Open Font License 1.1).** `apps/demo/build.mjs` copies the Fontsource woff2 files of Carlito, Caladea,
  Arimo, Tinos, Cousine and Gelasio into `apps/demo/dist/fonts` and copies each font's licence next to them
  (`LICENSE-<font>.txt`). The fonts are not stored in this repository.
- **Fluent UI System Icons (MIT, Copyright (c) 2020 Microsoft Corporation).** The demo build inlines the 20 px regular
  SVGs named in `apps/demo/src/icons.json`. The SVGs are not stored in this repository.

## Files copied into this repository

| path | what | licence |
|---|---|---|
| `packages/roundtrip-harness/schemas/ecma-376/` | ECMA-376 5th edition XML schemas (Parts 1, 2 and 4), unmodified | Ecma International copyright notice, quoted in full in [schemas/NOTICE.md](packages/roundtrip-harness/schemas/NOTICE.md) |
| `packages/roundtrip-harness/schemas/w3c/xml.xsd` | the W3C schema for the `xml:` namespace, unmodified | W3C Software and Document License, see [schemas/NOTICE.md](packages/roundtrip-harness/schemas/NOTICE.md) |
| `packages/opc-patch/test/fixtures/` | test documents copied from the public specimen corpus of yukiyokotani/office-open-xml-viewer (commit 20b13d2), and four files derived from them | MIT, Copyright (c) 2026 Yuki Yokotani; list and derivations in [fixtures/NOTICE.md](packages/opc-patch/test/fixtures/NOTICE.md) |
| `packages/opc-patch/test/fixtures/unreadable/pptx-003-table-units-password-pw.pptx` | a fixture above, encrypted with msoffcrypto-tool 5.4.2 (MIT); the tool is not included | MIT (the fixture's licence) |
| `packages/xlsx-editor/cases/gen/ms-examples.raw.json`, `ms-functions.json`, `ms-shortcuts.json`, `ms-excel-controls.json`, `packages/xlsx-editor/cases/functions.examples.json` | example tables, function and shortcut names and control IDs extracted from Microsoft's public Excel help pages and the OfficeDev/office-fluent-ui-command-identifiers list, used as expected results of tests | © Microsoft. Microsoft's documentation terms apply; office-fluent-ui-command-identifiers is MIT. Quoted as test oracles with each source linked in `docs/stories/xlsx.md` |
| `docs/stories/*.md` | short quotes and names from Microsoft's PowerPoint, Word and Excel help pages, each row linking its source | © Microsoft, quoted for reference |
| `packages/xlsx-editor/cases/gen/lo-values.json` | values computed by LibreOffice 26.8 for function examples Microsoft prints no result for | output of LibreOffice (MPL-2.0); no LibreOffice code is included |

## Test files that are not in this repository

The e2e tests and sweeps read public corpora from sibling folders outside the repository (the Apache POI test data,
Apache-2.0; the office-open-xml-viewer corpus, MIT; LibreOffice and other public bug-tracker attachments). They are
fetched by each person and are not redistributed here. Private samples are never added (`npm run check-private`).

## Trademarks

Microsoft, Excel, PowerPoint, Word and Office are trademarks of Microsoft Corporation. This project is not affiliated
with, endorsed by or sponsored by Microsoft.
