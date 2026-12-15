# Stories and properties: the format

`docx.md`, `xlsx.md` and `pptx.md` list what a person expects from Word, Excel and PowerPoint,
from Microsoft's own pages, and the test that holds the editor to it. `properties.md` lists rules
that hold for any edit sequence, each with a fast-check property test. `scripts/check-stories.mjs`
(run by `npm test`) fails on any row that breaks the rules below.

## Statuses

| status | meaning | must name |
|---|---|---|
| `tested` | a test checks the expected result and passes | a test (story table) or action + expect words (case table) |
| `bug` | the editor claims the feature, the test shows it fails | the same; the test runs as a todo test and the row says the repro |
| `not supported` | the editor does not do it | nothing; the expected-result cell says why after "Editor:" |
| `not tested` | not allowed: check-stories fails on it | — |

Every row needs a source link (`[text](https://…)`), Microsoft's support or learn pages first, then
Open XML SDK docs, ECMA-376, LibreOffice. Ids are stable: never renumber, only add.

## Story tables (one row, named tests)

Columns: `id | user can … | expected result | source | test | status`. The test cell names tests as
`` `path :: test name` `` (several split by `<br>`): a file under the repo and the first argument of
a `test(...)`, `it(...)` or `check(...)` call in it. A template name (`` `x ${y}` ``) matches any
text in each `${…}`.

## Case tables (one row, many generated tests)

A case table is a table with an `action` column, right under a marker line:

```
<!-- cases runner=<runner file> handlers=<handlers file> -->
| id | user can … | expected result | action | contexts | expect | source | status |
|---|---|---|---|---|---|---|---|
| PT-014 | make selected text bold (Ctrl+B) | The selected text is bold. | `select 0:0-0:2; format b on` | `*; -empty` | `run-attr b=1 at 0:1; well-formed` | [Keyboard shortcuts](https://…) | tested |
```

- **action**: steps in a code span, split by `;`. A step is `verb rest`; the handlers file defines
  each verb. Text in `"…"` is a JSON string (`\n`, `\"`, `\uXXXX`; `;` inside quotes is kept).
- **contexts**: the starting states the row runs in, split by `;` or `,`: names, `*` (every
  context of the handlers file), `@group` (a list the handlers file exports as
  `groups = { name: [contexts] }`), `-name` (leave one out). One test per context, named
  `<id>@<context>`.
- **expect**: checks, same syntax as action; each throws when the result is wrong.
- A literal `|` in a cell is written `\|`.

The **runner** is a test file holding only:

```js
import { runCases } from "<relative path>/scripts/story-cases.mjs";
await runCases("docs/stories/<format>.md", import.meta.url);
```

It runs the case tables of that markdown file whose marker names this runner
(`OOXML_CASES=<regex>` runs only matching case ids). Unit runners live in
`packages/<pkg>/cases/*.test.mjs` (run by `npm test` after the build); browser runners in
`apps/demo/e2e/*.cases.e2e.mjs` (add them to the e2e scripts).

The **handlers** file is an ES module (`.mjs`) exporting:

```js
export const contexts = { name: { setup(env, row, name) { return state; }, teardown?(state) {} }, … };
export const actions = { verb(state, arg, row) {}, … };   // may be async
export const expects = { verb(state, arg, row) {}, … };   // throw (node:assert) on a miss
export async function open() { return env; }               // optional, once per runner
export async function close(env) {}                        // optional
```

check-stories imports it without a build, so it imports `dist/` or a browser only inside those
functions, never at the top. A supported row whose action, expect or context word is not exported
fails check-stories, so a row can never pass by doing nothing. check-stories prints, per file, the
rows by status and the number of generated cases.
