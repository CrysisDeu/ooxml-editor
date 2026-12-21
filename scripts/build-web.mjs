// Run after npm run build. Produce a relocatable site and an installable tarball.
import { browserRuntime } from "./browser-runtime.mjs";
import fs from "node:fs";
import path from "node:path";
import { execFileSync } from "node:child_process";
import { fileURLToPath } from "node:url";

process.chdir(fileURLToPath(new URL("../", import.meta.url)));
const pkg = "dist/package";
const site = "dist/pages";
const fixtures = "packages/opc-patch/test/fixtures";
for (const dir of [pkg, site]) fs.rmSync(dir, { recursive: true, force: true });
fs.cpSync("web/package", pkg, { recursive: true });
if (process.env.OOXML_PACKAGE_VERSION) {
  const file = pkg + "/package.json";
  const manifest = JSON.parse(fs.readFileSync(file, "utf8"));
  manifest.version = process.env.OOXML_PACKAGE_VERSION;
  fs.writeFileSync(file, JSON.stringify(manifest, null, 2) + "\n");
}
fs.cpSync("apps/demo/dist", pkg + "/assets", { recursive: true, filter: p => !p.endsWith(".map") });
await browserRuntime(pkg + "/assets", pkg + "/runtime");
for (const file of ["LICENSE", "THIRD-PARTY-NOTICES.md"]) fs.copyFileSync(file, pkg + "/" + file);
fs.mkdirSync(pkg + "/licenses");
for (const mod of ["@silurus/ooxml", "@ironcalc/wasm-xlsx", "@zip.js/zip.js", "saxes", "xmlchars", "@fluentui/svg-icons"]) {
  const dir = "node_modules/" + mod;
  for (const file of fs.readdirSync(dir).filter(f => /^(license|licence|notice|copying|third[-_]party[-_]notices)/i.test(f))) {
    if (fs.statSync(path.join(dir, file)).isFile()) {
      fs.copyFileSync(path.join(dir, file), pkg + "/licenses/" + mod.replace("/", "-") + "-" + file);
    }
  }
}
fs.cpSync("web/site", site, { recursive: true });
fs.cpSync(pkg + "/assets", site + "/viewer", { recursive: true });
fs.cpSync(pkg + "/licenses", site + "/licenses", { recursive: true });
for (const file of ["LICENSE", "THIRD-PARTY-NOTICES.md"]) fs.copyFileSync(file, site + "/" + file);
fs.copyFileSync(pkg + "/index.js", site + "/embed.js");
fs.mkdirSync(site + "/viewer/samples");
for (const [name, file] of Object.entries({
  "article.docx": "docx-033-article-sections.docx",
  "chart.xlsx": "xlsx-016-line-chart.xlsx",
  "slides.pptx": "pptx-003-table-units.pptx",
  "NOTICE.md": "NOTICE.md",
})) fs.copyFileSync(fixtures + "/" + file, site + "/viewer/samples/" + name);
for (const name of ["pptx-text", "docx-styles", "xlsx-formula"]) {
  fs.copyFileSync("docs/images/" + name + ".png", site + "/" + name + ".png");
}
fs.writeFileSync(site + "/.nojekyll", "");
const [pack] = JSON.parse(execFileSync("npm", ["pack", "--json", "--ignore-scripts", "--pack-destination", "../pages"], { cwd: pkg, encoding: "utf8" }));
for (const file of ["assets/index.html", "assets/main.js", "assets/vendor/ooxml/pptx.mjs",
  "assets/xlsx-engine-worker.js", "assets/ironcalc.wasm", "index.js", "index.d.ts", "runtime/main.js", "react.js", "react.d.ts"]) {
  if (!pack.files.some(entry => entry.path === file)) throw new Error("Missing package file: " + file);
}
if (pack.size >= 100 * 1024 ** 2) throw new Error("Tarball exceeds the Pages file size budget");
fs.renameSync(site + "/" + pack.filename, site + "/ooxml-editor.tgz");
console.log("Static site:", site, "Package:", pack.size, "bytes", pack.integrity);
