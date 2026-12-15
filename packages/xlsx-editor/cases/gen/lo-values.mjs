#!/usr/bin/env node
// LibreOffice's value for every example in ../functions.examples.json, written to lo-values.json.
// functions-md.mjs uses it where Microsoft prints no result (the brief's third source, after
// Microsoft's pages and the Open XML specifications). Each example is one sheet of one workbook,
// entered as functions.handlers.mjs enters it, formulas with no saved value; LibreOffice is told
// to recalculate on load and writes every sheet to CSV. Needs soffice (OOXML_SOFFICE).
//   node packages/xlsx-editor/cases/gen/lo-values.mjs
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { execFileSync } from "node:child_process";
import { fileURLToPath } from "node:url";

const HERE = path.dirname(fileURLToPath(import.meta.url));
const SOFFICE = process.env.OOXML_SOFFICE ?? "soffice";
const H = await import("../functions.handlers.mjs");
await H.mods();
const E = await import("../expected.mjs");
const D = await import("../story-driver.mjs");
const { zip } = await D.load();
const { toFileFormula } = await import("../../dist/src/session.js");
const X = JSON.parse(fs.readFileSync(path.join(HERE, "../functions.examples.json"), "utf8"));
const work = fs.mkdtempSync(path.join(os.tmpdir(), "stories-lo-"));
const profile = path.join(work, "profile");
fs.mkdirSync(path.join(profile, "user"), { recursive: true });
fs.writeFileSync(
  path.join(profile, "user/registrymodifications.xcu"),
  `<?xml version="1.0" encoding="UTF-8"?><oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema"><item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="OOXMLRecalcMode" oor:op="fuse"><value>0</value></prop></item></oor:items>`,
);
const esc = (s) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
const col = (n) => {
  let s = "";
  for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
};
function cellXml(ref, v) {
  if (v === "") return "";
  if (v.startsWith("'")) return `<c r="${ref}" t="inlineStr"><is><t xml:space="preserve">${esc(v.slice(1))}</t></is></c>`;
  if (v.startsWith("=")) return `<c r="${ref}"><f>${esc(toFileFormula(v))}</f></c>`;
  if (/^#(N\/A|VALUE!|REF!|DIV\/0!|NUM!|NAME\?|NULL!)$/.test(v)) return `<c r="${ref}" t="e"><v>${v}</v></c>`;
  const p = E.parseExpected(v);
  if (p.type === "bool") return `<c r="${ref}" t="b"><v>${p.value ? 1 : 0}</v></c>`;
  if (p.type === "number") return `<c r="${ref}"><v>${p.value}</v></c>`;
  return `<c r="${ref}" t="inlineStr"><is><t xml:space="preserve">${esc(v)}</t></is></c>`;
}
function parseCsv(s) {
  const out = [];
  let row = [], cur = "", q = false;
  for (let i = 0; i < s.length; i++) {
    const ch = s[i];
    if (q) {
      if (ch === '"') {
        if (s[i + 1] === '"') (cur += '"'), i++;
        else q = false;
      } else cur += ch;
    } else if (ch === '"') q = true;
    else if (ch === ",") row.push(cur), (cur = "");
    else if (ch === "\n") row.push(cur), out.push(row), (row = []), (cur = "");
    else if (ch !== "\r") cur += ch;
  }
  if (cur || row.length) row.push(cur), out.push(row);
  return out;
}
const keys = Object.keys(X.examples);
const out = {};
for (let b = 0; b < keys.length; b += 150) {
  const part = keys.slice(b, b + 150);
  const w = new zip.ZipWriter(new zip.Uint8ArrayWriter());
  const ns = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
  const T = (s) => new zip.TextReader(s);
  await w.add("[Content_Types].xml", T(`<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>${part.map((_, k) => `<Override PartName="/xl/worksheets/sheet${k + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join("")}</Types>`));
  await w.add("_rels/.rels", T(`<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`));
  await w.add("xl/workbook.xml", T(`<?xml version="1.0"?><workbook ${ns}><sheets>${part.map((_, k) => `<sheet name="e${k + 1}" sheetId="${k + 1}" r:id="rId${k + 1}"/>`).join("")}</sheets></workbook>`));
  await w.add("xl/_rels/workbook.xml.rels", T(`<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${part.map((_, k) => `<Relationship Id="rId${k + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${k + 1}.xml"/>`).join("")}</Relationships>`));
  for (let k = 0; k < part.length; k++) {
    const ex = X.examples[part[k]];
    const g = H.gridOf({ ...ex, grid: X.tables[ex.table] });
    const rows = g.map((r, ri) => `<row r="${ri + 1}">${r.map((v, ci) => cellXml(col(ci + 1) + (ri + 1), v)).join("")}</row>`).join("");
    await w.add(`xl/worksheets/sheet${k + 1}.xml`, T(`<?xml version="1.0"?><worksheet ${ns}><sheetData>${rows}</sheetData></worksheet>`));
  }
  const dir = path.join(work, `b${b}`);
  fs.mkdirSync(dir);
  fs.writeFileSync(path.join(dir, "in.xlsx"), await w.close());
  execFileSync("timeout", ["120", "prlimit", "--as=4294967296", SOFFICE, "--headless", `-env:UserInstallation=file://${profile}`, "--convert-to", "csv:Text - txt - csv (StarCalc):44,34,76,1,,1033,false,true,false,false,false,-1", "--outdir", dir, path.join(dir, "in.xlsx")], { stdio: "ignore" });
  for (let k = 0; k < part.length; k++) {
    const f = path.join(dir, `in-e${k + 1}.csv`);
    if (!fs.existsSync(f)) continue;
    const ex = X.examples[part[k]];
    const v = (parseCsv(fs.readFileSync(f, "utf8"))[ex.row - 1] ?? [])[ex.col - 1];
    // LibreOffice's own error codes (Err:502) and #NAME? (a function it does not have) are no answer.
    if (v !== undefined && !/^Err:\d+$|^#NAME\?$/.test(v)) out[part[k]] = v;
  }
}
fs.rmSync(work, { recursive: true, force: true });
fs.writeFileSync(path.join(HERE, "lo-values.json"), JSON.stringify(out, null, 0) + "\n");
console.log(`${Object.keys(out).length} of ${keys.length} examples have a LibreOffice value`);
