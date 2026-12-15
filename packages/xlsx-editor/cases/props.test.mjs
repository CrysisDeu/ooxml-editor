// Property tests for docs/stories/properties.md, XLSX: each PR-xx rule in its own test, over
// random edit sequences (driver.mjs: XlsxEditSession with IronCalc) on the public workbooks.
// fast-check, fixed seed, at least 200 sequences per rule.
import assert from "node:assert/strict";
import { indexXml, openPackage } from "@ooxml-editor/opc-patch";
import { registerPackageProps, prop, fresh } from "../../opc-patch/cases/props-common.mjs";
import { drive, sequence } from "./driver.mjs";

const run = (file, cmds) => drive(file, cmds);
registerPackageProps("xlsx", { sequence: sequence(), run });
/** A rule over the saved package: `rule(load result) -> problems`; it holds when the save adds no problem. */
const P = (name, rule) => prop(name, sequence(), run, async (r) => assert.deepEqual(await fresh(rule, r.orig, await r.save()), []));

const local = (n) => n.replace(/^.*:/, "");
const sheetsOf = (names) => names.filter((n) => /^xl\/worksheets\/[^/]+\.xml$/.test(n));
const CELL = /^([A-Z]{1,3})([1-9][0-9]{0,6})$/;
const colOf = (s) => [...s].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
function ref(a) {
  const m = CELL.exec(a);
  if (!m) return null;
  const col = colOf(m[1]), row = +m[2];
  return col <= 16384 && row <= 1048576 ? { col, row } : null;
}
function rng(s) {
  const [a, b = a] = s.split(":");
  const x = ref(a), y = ref(b);
  return x && y && x.row <= y.row && x.col <= y.col ? { top: x.row, left: x.col, bottom: y.row, right: y.col } : null;
}

P("PR-04 xlsx: every cell, row, merge and dimension reference stays a valid A1 reference, in order, without overlap", async ({ pkg, names }) => {
  const out = [];
  for (const n of sheetsOf(names)) {
    const idx = indexXml(await pkg.readText(n));
    let lastRow = 0;
    for (const row of idx.elements.filter((e) => local(e.name) === "row")) {
      const r = +(row.attributes.r ?? 0);
      if (row.attributes.r !== undefined && !(r > lastRow && r <= 1048576)) out.push(`${n}: row ${row.attributes.r} after ${lastRow}`);
      if (row.attributes.r !== undefined) lastRow = r;
      let lastCol = 0;
      for (const c of idx.children(row).filter((e) => local(e.name) === "c")) {
        if (c.attributes.r === undefined) continue;
        const x = ref(c.attributes.r);
        if (!x) out.push(`${n}: bad cell ref ${c.attributes.r}`);
        else {
          if (row.attributes.r !== undefined && x.row !== r) out.push(`${n}: ${c.attributes.r} in row ${r}`);
          if (x.col <= lastCol) out.push(`${n}: ${c.attributes.r} out of order`);
          lastCol = x.col;
        }
      }
    }
    const merges = idx.elements.filter((e) => local(e.name) === "mergeCell").map((e) => e.attributes.ref);
    const gs = [];
    for (const m of merges) {
      const g = rng(m);
      if (!g || (g.top === g.bottom && g.left === g.right)) out.push(`${n}: merge ${m}`);
      else {
        for (const h of gs) if (g.top <= h.bottom && g.bottom >= h.top && g.left <= h.right && g.right >= h.left) out.push(`${n}: merges ${m} overlap`);
        gs.push(g);
      }
    }
    const dim = idx.elements.find((e) => local(e.name) === "dimension")?.attributes.ref;
    if (dim && !rng(dim)) out.push(`${n}: dimension ${dim}`);
  }
  return out;
});

P("PR-37 xlsx: every shared-string cell points at an existing string, and uniqueCount counts the strings", async ({ pkg, names }) => {
  const out = [];
  const sst = names.includes("xl/sharedStrings.xml") ? indexXml(await pkg.readText("xl/sharedStrings.xml")) : null;
  const n = sst ? sst.elements.filter((e) => local(e.name) === "si" && local(sst.elements[e.parent]?.name ?? "") === "sst").length : 0;
  const uc = sst?.elements.find((e) => local(e.name) === "sst")?.attributes.uniqueCount;
  if (uc !== undefined && +uc !== n) out.push(`uniqueCount ${uc}, ${n} strings`);
  for (const s of sheetsOf(names)) {
    const t = await pkg.readText(s);
    for (const m of t.matchAll(/<(?:\w+:)?c\b(?=[^>]*\bt="s")[^>]*>\s*<(?:\w+:)?v>(\d+)<\/(?:\w+:)?v>/g)) if (+m[1] >= n) out.push(`${s}: string ${m[1]} of ${n}`);
  }
  return out;
});

P("PR-38 xlsx: every cell style index is in cellXfs, and every xf's font, fill and border exist", async ({ pkg, names }) => {
  const out = [];
  const st = indexXml(await pkg.readText("xl/styles.xml"));
  const count = (name) => {
    const box = st.elements.find((e) => local(e.name) === name);
    return box ? st.children(box).length : 0;
  };
  const xfBox = st.elements.find((e) => local(e.name) === "cellXfs");
  const xfs = xfBox ? st.children(xfBox) : [];
  const [fonts, fills, borders] = [count("fonts"), count("fills"), count("borders")];
  xfs.forEach((x, i) => {
    if (+(x.attributes.fontId ?? 0) >= fonts) out.push(`xf ${i}: fontId ${x.attributes.fontId} of ${fonts}`);
    if (+(x.attributes.fillId ?? 0) >= fills) out.push(`xf ${i}: fillId ${x.attributes.fillId} of ${fills}`);
    if (+(x.attributes.borderId ?? 0) >= borders) out.push(`xf ${i}: borderId ${x.attributes.borderId} of ${borders}`);
  });
  for (const s of sheetsOf(names)) {
    const t = await pkg.readText(s);
    for (const m of t.matchAll(/<(?:\w+:)?(?:c|row|col)\b[^>]*\ss="(\d+)"/g)) if (+m[1] >= xfs.length) out.push(`${s}: style ${m[1]} of ${xfs.length}`);
  }
  return out;
});

const BAD = /[:\\/?*[\]]/;
P("PR-39 xlsx: sheet names stay unique ignoring case, 1 to 31 characters, without the characters Excel forbids, not starting or ending with an apostrophe", async ({ pkg }) => {
  const wb = indexXml(await pkg.readText("xl/workbook.xml"));
  const ns = wb.elements.filter((e) => local(e.name) === "sheet").map((e) => e.attributes.name);
  const out = [];
  const seen = new Set();
  for (const n of ns) {
    if (seen.has(n.toLowerCase())) out.push(`sheet ${n} twice`);
    seen.add(n.toLowerCase());
    if (!n.length || [...n].length > 31 || BAD.test(n) || /^'|'$/.test(n)) out.push(`sheet name ${JSON.stringify(n)}`);
  }
  return out;
});

P("PR-40 xlsx: sheet ids are unique and every sheet's r:id is a worksheet relationship of the workbook", async ({ pkg }) => {
  const wb = indexXml(await pkg.readText("xl/workbook.xml"));
  const rels = await pkg.readText("xl/_rels/workbook.xml.rels");
  const out = [];
  const ids = wb.elements.filter((e) => local(e.name) === "sheet").map((e) => e.attributes.sheetId);
  ids.forEach((x, i) => ids.indexOf(x) !== i && out.push(`sheetId ${x} twice`));
  for (const e of wb.elements.filter((x) => local(x.name) === "sheet")) {
    const rid = e.attributes["r:id"];
    if (!new RegExp(`<Relationship\\b(?=[^>]*Id="${rid}")(?=[^>]*Type="[^"]*/(worksheet|chartsheet|dialogsheet|xlMacrosheet)")`).test(rels)) out.push(`${e.attributes.name}: r:id ${rid}`);
  }
  return out;
});

P("PR-41 xlsx: every defined name points at a sheet that exists, or at #REF!", async ({ pkg }) => {
  const wb = indexXml(await pkg.readText("xl/workbook.xml"));
  const sheets = new Set(wb.elements.filter((e) => local(e.name) === "sheet").map((e) => e.attributes.name.toLowerCase()));
  const out = [];
  for (const d of wb.elements.filter((e) => local(e.name) === "definedName")) {
    const f = wb.text.slice(d.contentStart, d.contentEnd).replace(/&apos;/g, "'").replace(/&amp;/g, "&");
    for (const m of f.matchAll(/(?:'((?:[^']|'')+)'|([A-Za-z_\u0080-\uFFFF][\w.\u0080-\uFFFF]*))!/g)) {
      const name = (m[1] ?? m[2]).replace(/''/g, "'");
      if (!sheets.has(name.toLowerCase()) && !/^\[\d+\]/.test(name)) out.push(`${d.attributes.name}: ${name} is not a sheet`);
    }
  }
  return out;
});

P("PR-42 xlsx: each sheet's dimension covers every cell it holds", async ({ pkg, names }) => {
  const out = [];
  for (const n of sheetsOf(names)) {
    const t = await pkg.readText(n);
    const dim = /<(?:\w+:)?dimension ref="([^"]+)"/.exec(t)?.[1];
    const g = dim && rng(dim);
    if (!g) continue;
    for (const m of t.matchAll(/<(?:\w+:)?c r="([A-Z]+[0-9]+)"[^>]*?(\/>|>[\s\S]*?<\/(?:\w+:)?c>)/g)) {
      if (!/<(?:\w+:)?(v|f|is)\b/.test(m[2])) continue;
      const x = ref(m[1]);
      if (x && (x.row < g.top || x.row > g.bottom || x.col < g.left || x.col > g.right)) out.push(`${n}: ${m[1]} outside ${dim}`);
    }
  }
  return out;
});

P("PR-43 xlsx: inside a merged area only the top-left cell holds a value", async ({ pkg, names }) => {
  const out = [];
  for (const n of sheetsOf(names)) {
    const t = await pkg.readText(n);
    const gs = [...t.matchAll(/<(?:\w+:)?mergeCell ref="([^"]+)"/g)].map((m) => rng(m[1])).filter(Boolean);
    for (const m of t.matchAll(/<(?:\w+:)?c r="([A-Z]+[0-9]+)"[^>]*?(\/>|>[\s\S]*?<\/(?:\w+:)?c>)/g)) {
      if (!/<(?:\w+:)?(v|f|is)\b/.test(m[2])) continue;
      const x = ref(m[1]);
      for (const g of gs) if (x.row >= g.top && x.row <= g.bottom && x.col >= g.left && x.col <= g.right && !(x.row === g.top && x.col === g.left)) out.push(`${n}: ${m[1]} has a value inside a merge`);
    }
  }
  return out;
});

P("PR-44 xlsx: every calculation chain entry names a formula cell", async ({ pkg, names }) => {
  if (!names.includes("xl/calcChain.xml")) return [];
  const wb = indexXml(await pkg.readText("xl/workbook.xml"));
  const ids = wb.elements.filter((e) => local(e.name) === "sheet").map((e) => e.attributes.sheetId);
  const rels = await pkg.readText("xl/_rels/workbook.xml.rels");
  const partOf = (sheetId) => {
    const e = wb.elements.find((x) => local(x.name) === "sheet" && x.attributes.sheetId === sheetId);
    const t = e && new RegExp(`<Relationship\\b(?=[^>]*Id="${e.attributes["r:id"]}")[^>]*Target="([^"]+)"`).exec(rels)?.[1];
    return t ? (t.startsWith("/") ? t.slice(1) : "xl/" + t) : null;
  };
  const out = [];
  let i = ids[0];
  const cache = new Map();
  for (const m of (await pkg.readText("xl/calcChain.xml")).matchAll(/<(?:\w+:)?c\b([^>]*)\/?>/g)) {
    const r = /\br="([^"]+)"/.exec(m[1])?.[1];
    i = /\bi="(\d+)"/.exec(m[1])?.[1] ?? i;
    const part = partOf(i);
    if (!part || !names.includes(part)) {
      out.push(`calcChain ${r}: sheet ${i}`);
      continue;
    }
    if (!cache.has(part)) cache.set(part, await pkg.readText(part));
    const cell = new RegExp(`<(?:\\w+:)?c r="${r}"[^>]*?(/>|>[\\s\\S]*?</(?:\\w+:)?c>)`).exec(cache.get(part));
    if (!cell || !/<(?:\w+:)?f\b/.test(cell[1])) out.push(`calcChain ${r} on ${part}: not a formula cell`);
  }
  return out;
});

prop("PR-11 xlsx: a refused edit writes nothing", sequence(8), (file, cmds) => drive(file, cmds, {
  each: ({ s, r, before, c }) => {
    if (r === "refused") assert.ok(s.bytes.length === before.length && s.bytes.every((x, i) => x === before[i]), `refused ${c.k} changed the bytes`);
  },
}), async () => {});
prop("PR-45 xlsx: a value typed into a cell reads back as typed (text) or as its number", sequence(1).map((x) => x), (file, cmds) => drive(file, cmds, {
  each: async ({ s, c, r }) => {
    if (c.k !== "edit" || typeof r === "string") return;
    const sheet = (await s.sheetNames())[0];
    const got = await s.contentFor(sheet, r.cell.ref);
    const v = c.input;
    if (v === "" ) return assert.equal(got, "");
    if (/^=/.test(v)) return assert.equal(got.replace(/\s/g, "").toUpperCase(), v.replace(/\s/g, "").toUpperCase());
    if (/^-?\d+(\.\d+)?$/.test(v)) return assert.equal(Number(got), Number(v));
    if (/%$|^\d{4}-\d\d-\d\d$|^TRUE$/.test(v)) return;
    assert.equal(got, v);
  },
}), async () => {});
