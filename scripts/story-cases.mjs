// Data-driven story cases: a "case table" in docs/stories/*.md is a table whose rows are run as
// tests. Each row names steps (`action`), the starting states it is run in (`contexts`) and the
// checks on the result (`expect`); one row becomes one test per context. The words in those cells
// are looked up in a handlers module the table names, so a row with a word no handler knows is a
// check-stories error, never a silent pass. Format: FORMAT.md in the handover folder, and the
// "Case tables" section of docs/stories/README.md.
//
//   import { runCases } from "../../../scripts/story-cases.mjs";
//   await runCases("docs/stories/pptx.md", import.meta.url);   // in a runner file
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";

export const REPO = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
export const STATUSES = new Set(["tested", "not tested", "not supported", "bug"]);
const MARK = /^<!--\s*cases\s+(.*?)\s*-->$/;

/** Split a markdown table row into cells (`\|` is a literal pipe). */
export function cells(line) {
  return line.trim().replace(/^\|/, "").replace(/\|$/, "").split(/(?<!\\)\|/).map((c) => c.trim().replace(/\\\|/g, "|"));
}

/** `a; b "x; y"; c` inside one or more code spans -> ["a", 'b "x; y"', "c"]. Empty or "—" -> []. */
export function steps(cell) {
  const code = [...cell.matchAll(/`([^`]*)`/g)].map((m) => m[1]).join("; ");
  const src = code || (/^[—–-]?$/.test(cell.trim()) ? "" : cell);
  const out = [];
  let cur = "", q = false, esc = false;
  for (const ch of src) {
    if (ch === '"' && !esc) q = !q;
    esc = q && ch === "\\" && !esc;
    if (ch === ";" && !q) {
      if (cur.trim()) out.push(cur.trim());
      cur = "";
    } else cur += ch;
  }
  if (cur.trim()) out.push(cur.trim());
  return out;
}

/** `verb rest of the step` -> { verb, arg }; `arg` is the text after the first space ("" when none). */
export function parseStep(s) {
  const m = /^(\S+)\s*([\s\S]*)$/.exec(s);
  return { verb: m[1], arg: m[2] };
}

/** Every case table of one markdown file: the marker line, then a table with an `action` column. */
export function readCaseTables(mdFile) {
  const abs = path.isAbsolute(mdFile) ? mdFile : path.join(REPO, mdFile);
  const lines = fs.readFileSync(abs, "utf8").split("\n");
  const tables = [];
  let marker = null, t = null;
  lines.forEach((line, n) => {
    const s = line.trim();
    const m = MARK.exec(s);
    if (m) {
      marker = Object.fromEntries([...m[1].matchAll(/(\w+)=(\S+)/g)].map((x) => [x[1], x[2]]));
      marker.line = n + 1;
      return;
    }
    if (!s.startsWith("|")) {
      if (t) tables.push(t);
      t = null;
      if (s) marker = null;
      return;
    }
    const row = cells(s);
    if (!t) {
      const head = row.map((h) => h.toLowerCase().replace(/\s*…$/, ""));
      if (!head.includes("action")) return void (marker = null);
      t = { file: abs, md: path.relative(REPO, abs), line: n + 1, marker, head, rows: [] };
      marker = null;
      return;
    }
    if (t.rows.length === 0 && row.every((x) => /^:?-+:?$/.test(x))) return;
    const get = (k) => row[t.head.indexOf(k)] ?? "";
    t.rows.push({ line: n + 1, id: get("id"), story: get("user can"), expected: get("expected result"), action: steps(get("action")), contexts: steps(get("contexts").replace(/,/g, ";")), expect: steps(get("expect")), source: get("source"), status: get("status") });
  });
  if (t) tables.push(t);
  return tables;
}

/** The contexts a row runs in: names, `*` (every context of the handlers), `@group` (a list the handlers export in `groups`), `-name` removes one. */
export function contextsOf(row, handlers) {
  const all = Object.keys(handlers.contexts ?? {});
  let out = [];
  for (const c of row.contexts) {
    if (c === "*") out.push(...all);
    else if (c.startsWith("@")) out.push(...(handlers.groups?.[c.slice(1)] ?? [`<no group ${c}>`]));
    else if (c.startsWith("-")) out = out.filter((x) => x !== c.slice(1));
    else out.push(c);
  }
  return [...new Set(out)];
}

/** Problems with one table against its handlers (unknown words), and its generated case ids. */
export function validate(table, handlers) {
  const problems = [];
  const cases = [];
  const at = (r) => `${table.md}:${r.line}: ${r.id}`;
  const ids = new Set();
  for (const r of table.rows) {
    if (!r.id) problems.push(`${table.md}:${r.line}: a case row with no id`);
    if (ids.has(r.id)) problems.push(`${at(r)}: id twice`);
    ids.add(r.id);
    if (!STATUSES.has(r.status)) problems.push(`${at(r)}: status "${r.status}" is not one of ${[...STATUSES].join(", ")}`);
    if (!/\]\(https:\/\/[^)]+\)/.test(r.source)) problems.push(`${at(r)}: the source names no link`);
    if (r.status === "not supported") continue;
    if (r.status === "not tested") problems.push(`${at(r)}: "not tested": a supported row must run (give it action/expect words) or say why it is not supported`);
    if (!r.action.length) problems.push(`${at(r)}: no action`);
    if (!r.expect.length) problems.push(`${at(r)}: no expect`);
    for (const s of r.action) if (!handlers.actions?.[parseStep(s).verb]) problems.push(`${at(r)}: no action handler "${parseStep(s).verb}"`);
    for (const s of r.expect) if (!handlers.expects?.[parseStep(s).verb]) problems.push(`${at(r)}: no expect handler "${parseStep(s).verb}"`);
    const ctx = contextsOf(r, handlers);
    if (!ctx.length) problems.push(`${at(r)}: no context`);
    for (const c of ctx) {
      if (!handlers.contexts?.[c]) problems.push(`${at(r)}: no context "${c}"`);
      else cases.push(`${r.id}@${c}`);
    }
  }
  return { problems, cases };
}

export async function loadHandlers(rel) {
  return import(pathToFileURL(path.join(REPO, rel)).href);
}

/**
 * Register one node:test test per (row, context) of every case table in `mdFile` whose marker
 * names this runner. A `bug` row runs as a todo test (its failure is reported, not counted).
 * Per case: `state = await contexts[c].setup(env, row)`, each action `actions[verb](state, arg, row)`,
 * each check `expects[verb](state, arg, row)` (throws on a miss), then `contexts[c].teardown?.(state)`.
 * `env` is what the handlers' `open()` returned (once per runner); `close(env)` runs at the end.
 */
export async function runCases(mdFile, runnerUrl, opts = {}) {
  const { test, before, after } = await import("node:test");
  const runner = path.relative(REPO, fileURLToPath(runnerUrl));
  const only = process.env.OOXML_CASES ? new RegExp(process.env.OOXML_CASES) : null;
  const tables = readCaseTables(mdFile).filter((t) => t.marker?.runner === runner);
  if (!tables.length) throw new Error(`${mdFile}: no case table names runner=${runner}`);
  const envs = new Map();
  for (const t of tables) {
    const h = await loadHandlers(t.marker.handlers);
    const { problems } = validate(t, h);
    if (problems.length) throw new Error(problems.join("\n"));
    if (!envs.has(h)) {
      const slot = { env: undefined };
      envs.set(h, slot);
      before(async () => { slot.env = await h.open?.(); });
      after(async () => { await h.close?.(slot.env); });
    }
    const slot = envs.get(h);
    for (const r of t.rows) {
      if (r.status === "not supported") continue;
      for (const c of contextsOf(r, h)) {
        const name = `${r.id}@${c}`;
        if (only && !only.test(name)) continue;
        test(name, { todo: r.status === "bug" ? `bug: ${r.expected}` : undefined, timeout: opts.timeout ?? 60_000 }, async () => {
          const ctx = h.contexts[c];
          const state = await ctx.setup(slot.env, r, c);
          try {
            for (const s of r.action) {
              const { verb, arg } = parseStep(s);
              await h.actions[verb](state, arg, r);
            }
            for (const s of r.expect) {
              const { verb, arg } = parseStep(s);
              await h.expects[verb](state, arg, r);
            }
          } finally {
            await ctx.teardown?.(state);
          }
        });
      }
    }
  }
}
