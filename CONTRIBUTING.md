# Contributing to ooxml-editor

Thank you for helping. This project has one promise: a save changes only what the user edited. Every rule
below exists to keep that promise checkable.

## Setup

- Node.js 24 (tested with 24.19) and npm. No other global tools are needed for the unit tests.
- For the browser tests: a Chromium build (e.g. Playwright's) in `OOXML_CHROMIUM`, and LibreOffice
  (`soffice`, default `/usr/local/bin/soffice`, or set `OOXML_SOFFICE`).
- For the harness's schema rule (L13): libxml2's `xmllint` on `PATH` (Debian/Ubuntu: `libxml2-utils`; macOS
  ships it).

```bash
npm ci                  # installs exact versions from package-lock.json and runs scripts/patch-ooxml.mjs
npm run build           # TypeScript packages, then the demo bundle in apps/demo/dist
npm run demo            # http://127.0.0.1:8780/ (PORT=0 picks a free port; binds 127.0.0.1 only)
```

`npm run clean` removes the build output.

## Running the tests

| what | command | notes |
|---|---|---|
| everything fast | `npm test` | `check-no-private`, `check-stories`, clean build, then every unit test and unit story case |
| one unit file | `node --test packages/<pkg>/dist/test/<name>.test.js` | after `npm run build` |
| story check | `npm run check-stories` | every row of `docs/stories/*.md` must name a test that exists |
| PPTX browser | `npm run e2e` | needs `OOXML_CHROMIUM`, LibreOffice |
| DOCX browser | `npm run e2e:docx` | same |
| XLSX browser | `(cd packages/xlsx-editor && node e2e/run.mjs)` | same |
| story cases in the browser | `npm run e2e:stories` | `OOXML_CASES=<regex>` runs only matching case ids |
| property tests | part of `npm test` (`packages/*/test/properties.test.ts`) and `npm run e2e` (`apps/demo/e2e/properties.e2e.mjs`) | `OOXML_FC_SEED`, `OOXML_FC_RUNS`, `OOXML_FC_SHRINK=1`, `OOXML_FC_KNOWN=1`: see [docs/stories/properties.md](docs/stories/properties.md) |
| seeded bugs | `node scripts/seed-props.mjs` | runs the property test against each seeded bug in a scratch copy; every seed must be FOUND |
| real-file sweep | `node scripts/sweep.mjs <docx\|pptx\|xlsx> <shard> <of> [--poi\|--r6 … --r12]` | must report 0 false alarms (exit code 1 otherwise) |

The sweep and the optional e2e corpora read their folders from environment variables named at the top of each
script (`OOXML_DOCX_CORPUS`, `OOXML_PPTX_CORPUS`, `OOXML_POI`, `OOXML_POI_CORPUS`, `OOXML_R6_CORPUS` …
`OOXML_R12_CORPUS`, …). A corpus whose variable is unset, or whose folder is missing, is skipped with a
message. Set `OOXML_E2E_OUT` (outside the repository) to keep the saves and `results.json`.

### Resource limits

The browser tests and the sweep start LibreOffice and Chromium many times. On a shared machine:

- Cap LibreOffice at 4 GB of address space and a time limit, through a wrapper in `OOXML_SOFFICE`:

  ```bash
  cat > ~/bin/soffice-capped <<'EOF'
  #!/bin/sh
  exec timeout -k 5 120 prlimit --as=4294967296 /usr/local/bin/soffice "$@"
  EOF
  chmod +x ~/bin/soffice-capped
  export OOXML_SOFFICE=~/bin/soffice-capped
  ```

- Run at most 8 sweep shards at the same time.
- Clean up after a run: delete your saves and scratch folders under `/tmp` (`ooxml-e2e-*`, `ooxml-docx-*`,
  sweep output, anything you put in `OOXML_E2E_OUT` or `OOXML_SCRATCH`). `/tmp` runs out of inodes before it
  runs out of space.

## Rules every change keeps

1. **Every save passes the lossless check.** Editors save through `packages/opc-patch` and declare the
   elements they changed; the harness (`packages/roundtrip-harness`, rules L1-L14 in
   [docs/lossless.md](docs/lossless.md)) must PASS every save the tests make. Never re-serialize a whole part.
2. **A new edit operation adds only a narrow, declared allowance.** If a new operation needs the harness to
   accept a new kind of change, add the narrowest key or rule for exactly that change, document it in
   `docs/lossless.md`, and add a test that makes the *same* change *without* declaring it and shows the harness
   still FAILs it.
3. **Old bad saves stay caught.** The review tests (`packages/roundtrip-harness/test/review*.test.ts`) and the
   broken-save corpora from earlier reviews count how many bad saves FAIL. A change may raise those counts and
   must never lower them; a good save that starts to FAIL is a false alarm and must be fixed, not allowed.
4. **Every new behaviour gets a story row with a source.** Add a row to `docs/stories/docx.md`, `xlsx.md`,
   `pptx.md` or `properties.md` with a link to where the expected behaviour comes from: Microsoft's support or
   Learn pages first, then the Open XML SDK docs or ECMA-376, then LibreOffice. The row names its test (story
   tables) or its action and expect words (case tables); the format is in
   [docs/stories/README.md](docs/stories/README.md). Ids are stable: add, never renumber. `npm run check-stories`
   must pass. A known failure is a `bug` row with a repro, not a deleted row.
5. **Rules that hold for any edit sequence are property tests** with [fast-check](https://fast-check.dev/)
   (`packages/*/test/properties.test.ts`), from a fixed seed, with a row in `docs/stories/properties.md`.
6. **Tests are deterministic.** Wait on a condition, not on a fixed sleep; bind port 0; no network beyond
   127.0.0.1.

## Dependencies

Prefer what is already in the repository, then the platform. A new dependency must be:

- widely used and actively maintained;
- under MIT, Apache-2.0 or BSD (no GPL, AGPL or other copyleft);
- pinned to an exact version (`"name": "1.2.3"`, no `^` or `~`) and committed in `package-lock.json`;
- listed in [THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md), with one line in your pull request saying what it
  does and why the existing code could not.

Changes to `@silurus/ooxml` go through `scripts/patch-ooxml.mjs` with the matching upstream diff in
`scripts/ooxml-patches/upstream/`, so they can be offered upstream.

## Files that must never be committed

- Private documents, decks or workbooks, including "just for a test". Only the public fixtures listed in
  `packages/opc-patch/test/fixtures/NOTICE.md` are allowed; `npm run check-private` fails on any other Office
  or PDF file in the index.
- Secrets, tokens, company or personal email addresses.
- Absolute local paths (anything that starts with your own home or work folder). Point at a sibling folder with
  `path.resolve(repo, "../<folder>")` or an environment variable instead.
- Build output (`dist/`, `node_modules/`), test saves and logs. Stage files by name (`git add <path>`), never
  `git add -A`.

## Commits and pull requests

- One logical change per pull request, with the tests and docs that belong to it.
- Commit subject: `<area>: <what changed>`, imperative, lowercase, no period, at most 72 characters, e.g.
  `xlsx-editor: keep the sort state when a filter is cleared`. The body says what and why.
- Before you open the pull request: `npm test` passes; the browser suite for the format you touched passes; for
  a change to saving or to the harness, a sweep shard of that format reports 0 false alarms. Paste the result
  lines in the description.
- A UI change includes before and after screenshots of the demo.

## Reporting a bug

Open an issue with:

1. The file that shows it, if you can share it: the smallest file that still shows the bug. If the file is
   private, do not attach it; describe it, or rebuild the problem in a new file from scratch.
2. The steps: which format, which command or keys, in which order.
3. What you expected (with a link to the Microsoft page or ECMA-376 section if you have one) and what happened.
4. For a bad save: the original and the saved file, and the harness output:

   ```bash
   node packages/roundtrip-harness/dist/src/cli.js original.docx saved.docx
   ```

5. Browser and operating system, and the commit you ran.
