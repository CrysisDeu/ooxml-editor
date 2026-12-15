#!/usr/bin/env node
// Story and property coverage: every row of docs/stories/*.md that the editor supports must name a
// test that exists ("not tested" is an error: test the row, or mark it "not supported" with why).
// A "bug" row names a test too (a todo test that shows the bug). Case tables (a table with an
// `action` column under a `<!-- cases runner=… handlers=… -->` line, scripts/story-cases.mjs) are
// checked against their handlers module: every word a supported row uses must have a handler, and
// the generated cases are counted. In properties.md every row's test file must use fast-check. A test is named
// `path :: name`: a file under the repo and the first argument of a test(...) / it(...) call
// in it, or of a check(...) call in the XLSX e2e scenarios (their checks are named that way), or of a
// prop / P / tprop / rule call in the property tests (packages/*/cases/props*.mjs).
// A test whose name is a template literal (`... ${x} ...`) matches any text in each ${...}.
//
//   node scripts/check-stories.mjs        exit 1 and a list of problems when a row is wrong
import fs from "node:fs";
import path from "node:path";
import { readCaseTables, validate, loadHandlers } from "./story-cases.mjs";

const R = path.resolve(path.dirname(new URL(import.meta.url).pathname), "..");
const DIR = path.join(R, "docs/stories");
const STATUSES = new Set(["tested", "not tested", "not supported", "bug"]);
const problems = [];
const counts = {};

/** Test names declared in a file: literal names, and template names as patterns. */
const names = new Map();
function namesOf(file) {
  if (names.has(file)) return names.get(file);
  const src = fs.readFileSync(path.join(R, file), "utf8");
  const exact = new Set();
  const patterns = [];
  const re = /\b(?:test|it|check|prop|P|tprop|rule)\(\s*(?:"((?:\\.|[^"\\])*)"|'((?:\\.|[^'\\])*)'|`((?:\\.|[^`\\])*)`)/g;
  for (const m of src.matchAll(re)) {
    if (m[3] !== undefined && m[3].includes("${")) {
      const parts = m[3].split(/\$\{[^}]*\}/).map((p) => p.replace(/[.*+?^$()[\]{}|\\]/g, "\\$&"));
      patterns.push(new RegExp(`^${parts.join(".+")}$`));
    } else exact.add((m[1] ?? m[2] ?? m[3]).replace(/\\(.)/g, "$1"));
  }
  const out = { exact, patterns };
  names.set(file, out);
  return out;
}

function cells(line) {
  return line.trim().replace(/^\|/, "").replace(/\|$/, "").split(/(?<!\\)\|/).map((c) => c.trim());
}

for (const f of fs.readdirSync(DIR).filter((f) => f.endsWith(".md") && f !== "README.md").sort()) {
  const lines = fs.readFileSync(path.join(DIR, f), "utf8").split("\n");
  const ids = new Set();
  const c = (counts[f] = { rows: 0, tested: 0, "not tested": 0, "not supported": 0, bug: 0, caseRows: 0, cases: 0 });
  let head = null;
  lines.forEach((line, n) => {
    const at = `${f}:${n + 1}`;
    if (!line.trim().startsWith("|")) {
      head = null;
      return;
    }
    const row = cells(line);
    if (!head) {
      head = row.map((h) => h.toLowerCase());
      if (!head.includes("test") || !head.includes("status") || !head.includes("id")) head = { skip: true };
      return;
    }
    if (head.skip || row.every((x) => /^:?-+:?$/.test(x))) return;
    const get = (k) => row[head.indexOf(k)] ?? "";
    const id = get("id");
    const status = get("status");
    const source = get("source");
    const refs = [...get("test").matchAll(/`([^`]+?)\s::\s([^`]+)`/g)].map((m) => ({ file: m[1].trim(), name: m[2].trim() }));
    c.rows++;
    if (!id) problems.push(`${at}: a row with no id`);
    else if (ids.has(id)) problems.push(`${at}: id ${id} twice`);
    ids.add(id);
    if (!STATUSES.has(status)) problems.push(`${at}: ${id}: status "${status}" is not one of ${[...STATUSES].join(", ")}`);
    else c[status]++;
    if (!/\]\(https:\/\/[^)]+\)/.test(source) && !/no answer found/i.test(source)) problems.push(`${at}: ${id}: the source names no link`);
    if ((status === "tested" || status === "bug") && !refs.length) problems.push(`${at}: ${id}: "${status}" but names no test`);
    if (status === "not tested") problems.push(`${at}: ${id}: "not tested": give it a test, or mark it "not supported" and say why`);
    if (status === "not supported" && refs.length) problems.push(`${at}: ${id}: "not supported" but names a test (mark it tested)`);
    if (f === "properties.md" && status !== "not supported")
      for (const r of refs) if (fs.existsSync(path.join(R, r.file)) && !/from "fast-check"|props-common\.mjs"/.test(fs.readFileSync(path.join(R, r.file), "utf8"))) problems.push(`${at}: ${id}: ${r.file} does not use fast-check, so it is no property test`);
    for (const r of refs) {
      if (!fs.existsSync(path.join(R, r.file))) {
        problems.push(`${at}: ${id}: no file ${r.file}`);
        continue;
      }
      const { exact, patterns } = namesOf(r.file);
      if (!exact.has(r.name) && !patterns.some((p) => p.test(r.name))) problems.push(`${at}: ${id}: no test "${r.name}" in ${r.file}`);
    }
  });
}

for (const f of fs.readdirSync(DIR).filter((f) => f.endsWith(".md") && f !== "README.md").sort()) {
  for (const t of readCaseTables(path.join(DIR, f))) {
    const c = counts[f];
    const at = `${f}:${t.line}`;
    const m = t.marker;
    if (!m?.runner || !m?.handlers) {
      problems.push(`${at}: a case table needs a "<!-- cases runner=<file> handlers=<file> -->" line right above it`);
      continue;
    }
    if (!fs.existsSync(path.join(R, m.runner))) problems.push(`${at}: no runner ${m.runner}`);
    else if (!/runCases\(/.test(fs.readFileSync(path.join(R, m.runner), "utf8")) || !fs.readFileSync(path.join(R, m.runner), "utf8").includes(`docs/stories/${f}`)) problems.push(`${at}: ${m.runner} does not call runCases("docs/stories/${f}", …)`);
    if (!fs.existsSync(path.join(R, m.handlers))) {
      problems.push(`${at}: no handlers ${m.handlers}`);
      continue;
    }
    const v = validate(t, await loadHandlers(m.handlers));
    problems.push(...v.problems.map((p) => p.replace(`docs/stories/${f}`, f)));
    for (const r of t.rows) if (r.status in c) (c[r.status]++, c.rows++, c.caseRows++);
    c.cases += v.cases.length;
  }
}
for (const [f, c] of Object.entries(counts)) console.log(`${f}: ${c.rows} rows (${c.caseRows} in case tables), ${c.tested} tested, ${c.bug} bug, ${c["not tested"]} not tested, ${c["not supported"]} not supported; ${c.cases} generated cases`);
if (problems.length) {
  console.error(`\n${problems.length} problem(s):\n${problems.join("\n")}`);
  process.exit(1);
}
console.log("stories: every named test exists, every tested row names one");
