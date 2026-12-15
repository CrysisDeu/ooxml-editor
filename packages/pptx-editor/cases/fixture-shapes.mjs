// Lists every top-level text shape (p:sp with a p:txBody) of every slide of the public PPTX
// fixtures, for the text case contexts (text.handlers.mjs). The list is written to
// fixture-shapes.json, so check-stories can count the cases without a build; the runner checks
// the file is current.   node packages/pptx-editor/cases/fixture-shapes.mjs [--write]
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";

const here = path.dirname(fileURLToPath(import.meta.url));
const FIX = path.resolve(here, "../../opc-patch/test/fixtures");
export const JSON_PATH = path.join(here, "fixture-shapes.json");

export async function listShapes() {
  const { openPackage, indexXml } = await import("@ooxml-editor/opc-patch");
  const out = [];
  for (const f of fs.readdirSync(FIX).filter((x) => /^pptx-.*\.pptx$/.test(x)).sort()) {
    const pkg = await openPackage(new Uint8Array(fs.readFileSync(path.join(FIX, f))));
    for (const part of pkg.entries.map((e) => e.name).filter((n) => /^ppt\/slides\/slide\d+\.xml$/.test(n)).sort()) {
      const idx = indexXml(await pkg.readText(part));
      const tree = idx.elements.find((e) => e.name === "p:spTree");
      for (const sp of idx.children(tree).filter((e) => e.name === "p:sp")) {
        const id = idx.elements.find((e) => e.name === "p:cNvPr" && e.start > sp.start && e.end < sp.end)?.attributes.id;
        if (id && idx.elements.some((e) => e.name === "p:txBody" && e.start > sp.start && e.end < sp.end)) out.push({ name: `${f.replace(/^pptx-(\d+).*$/, "f$1")}-${part.replace(/^.*slide(\d+)\.xml$/, "s$1")}-${id}`, file: f, part, id });
      }
    }
  }
  return out;
}

if (process.argv[1] === fileURLToPath(import.meta.url)) {
  const list = await listShapes();
  if (process.argv.includes("--write")) fs.writeFileSync(JSON_PATH, JSON.stringify(list, null, 1) + "\n");
  console.log(list.length, list.map((x) => x.name).join(" "));
}
