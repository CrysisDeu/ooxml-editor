// main.js is the viewer for all three formats and never imports edit code.
// The PPTX editor (editor.js), the XLSX editor (xlsx-editor.js) and the DOCX
// editor (docx-editor.js) are separate entries, loaded only by dynamic imports
// in main.ts outside view-only mode.
// The XLSX editor also needs its engine worker and the IronCalc WASM, written
// next to them as plain files.
import * as esbuild from "esbuild";
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";

fs.rmSync("dist", { recursive: true, force: true });

// The ribbon's icons (src/ribbon.ts): Fluent UI System Icons, @fluentui/svg-icons (MIT), 20 px regular,
// only the names in src/icons.json, inlined into main.js as strings. Every data-icon of index.html must be listed.
const ICON_NAMES = JSON.parse(fs.readFileSync("src/icons.json", "utf8"));
const ICON_DIR = path.join(path.dirname(fileURLToPath(import.meta.resolve("@fluentui/svg-icons/package.json"))), "icons");
const unlisted = [...fs.readFileSync("index.html", "utf8").matchAll(/data-icon="([a-z0-9_]+)"/g)].map((m) => m[1]).filter((n) => !ICON_NAMES.includes(n));
if (unlisted.length) throw new Error(`index.html uses icons missing from src/icons.json: ${[...new Set(unlisted)].join(", ")}`);
const fluentIcons = {
  name: "fluent-icons",
  setup(b) {
    b.onResolve({ filter: /^virtual:fluent-icons$/ }, () => ({ path: "fluent-icons", namespace: "fluent-icons" }));
    b.onLoad({ filter: /.*/, namespace: "fluent-icons" }, () => ({
      contents: `export default ${JSON.stringify(Object.fromEntries(ICON_NAMES.map((n) => [n, fs.readFileSync(path.join(ICON_DIR, `${n}_20_regular.svg`), "utf8").trim()])))};`,
      loader: "js",
    }));
  },
};
// p-xlsx: main.js is built alone, with no shared chunk: since it imports a module (the XLSX open-problem
// words), a split build made it load esbuild's shared runtime chunk, a request view-only must not make.
// Its dynamic imports of the editor entries stay imports of the files the second build writes.
const ENTRY_FILES = { "./edit-entry.js": "./editor.js", "./xlsx-entry.js": "./xlsx-editor.js", "./docx-edit-entry.js": "./docx-editor.js" };
await esbuild.build({
  entryPoints: { main: "src/main.ts" },
  bundle: true,
  format: "esm",
  target: "es2022",
  outdir: "dist",
  entryNames: "[name]",
  external: ["@silurus/ooxml", "@silurus/ooxml/*"],
  plugins: [fluentIcons, { name: "editor-entries", setup: (b) => b.onResolve({ filter: /^\.\/(edit-entry|xlsx-entry|docx-edit-entry)\.js$/ }, (a) => ({ path: ENTRY_FILES[a.path], external: true })) }],
  sourcemap: true,
  logLevel: "warning",
});
await esbuild.build({
  entryPoints: { editor: "src/edit-entry.ts", "xlsx-editor": "src/xlsx-entry.ts", "docx-editor": "src/docx-edit-entry.ts", "docx-view-fallback": "src/docx-view-fallback.ts" },
  bundle: true,
  splitting: true,
  format: "esm",
  target: "es2022",
  outdir: "dist",
  chunkNames: "chunks/[name]-[hash]",
  entryNames: "[name]",
  external: ["@silurus/ooxml", "@silurus/ooxml/*"],
  sourcemap: true,
  metafile: true,
  logLevel: "warning",
});
await esbuild.build({
  entryPoints: { "xlsx-engine-worker": fileURLToPath(import.meta.resolve("@ooxml-editor/xlsx-editor")).replace(/index\.js$/, "engine-worker.js") },
  bundle: true,
  format: "esm",
  target: "es2022",
  outdir: "dist",
  sourcemap: true,
  logLevel: "warning",
});
const ironcalc = path.dirname(fileURLToPath(import.meta.resolve("@ironcalc/wasm-xlsx")));
fs.copyFileSync(path.join(ironcalc, "wasm_bg.wasm"), "dist/ironcalc.wasm");
// xlsx-style: metric-compatible stand-ins for the Office fonts a host often lacks (Carlito for Calibri, Caladea
// for Cambria, Arimo / Tinos / Cousine for Arial / Times New Roman / Courier New, Gelasio for Georgia;
// Fontsource, OFL-1.1), served from dist/fonts as one stylesheet the XLSX viewer's fontCss() source reads.
// Only the unicode-range subsets a workbook paints are fetched, and none when the host has the Office font.
const FONT_PKGS = ["carlito", "caladea", "arimo", "tinos", "cousine", "gelasio"];
fs.mkdirSync("dist/fonts", { recursive: true });
let fontCssText = "";
for (const pkg of FONT_PKGS) {
  const dir = path.dirname(fileURLToPath(import.meta.resolve(`@fontsource/${pkg}/LICENSE`)));
  for (const face of ["400", "700", "400-italic", "700-italic"]) {
    const css = fs.readFileSync(path.join(dir, `${face}.css`), "utf8");
    fontCssText += css.replace(/src: url\(\.\/files\/([\w.-]+\.woff2)\) format\('woff2'\), url\(\.\/files\/[\w.-]+\.woff\) format\('woff'\);/g, (_, f) => {
      fs.copyFileSync(path.join(dir, "files", f), path.join("dist/fonts", f));
      return `src: url(./${f}) format('woff2');`;
    });
  }
  fs.copyFileSync(path.join(dir, "LICENSE"), `dist/fonts/LICENSE-${pkg}.txt`);
}
if (/url\(\.\/files\//.test(fontCssText)) throw new Error("fonts: a Fontsource src line has an unexpected shape");
fs.writeFileSync("dist/fonts/office-fonts.css", fontCssText);
fs.copyFileSync("index.html", "dist/index.html");
// Keep the files referenced by the import map next to the app, including
// lazily loaded workers, chunks and WASM. A project subpath must work too.
const vendor = path.dirname(fileURLToPath(import.meta.resolve("@silurus/ooxml/pptx")));
fs.cpSync(vendor, "dist/vendor/ooxml", {
  recursive: true,
  filter: (p) => !p.endsWith(".map") && !p.endsWith(".d.ts"),
});
for (const [, asset] of fs.readFileSync("index.html", "utf8").matchAll(/"(\.\/vendor\/ooxml\/[^"]+|\.\/main.js)"/g)) {
  fs.accessSync(path.join("dist", asset));
}
console.log("built apps/demo/dist");
