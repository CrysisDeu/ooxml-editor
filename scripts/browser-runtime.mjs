// Make the static build portable through ordinary ESM imports. Each entry
// exports its module source and the worker/wasm payloads it actually references.
// Blob URLs are allocated per editor instance and revoked on destroy.
import fs from "node:fs";
import path from "node:path";
import { build } from "esbuild";

export async function browserRuntime(input, output) {
  const root = path.resolve(input);
  const vendor = path.join(root, "vendor/ooxml");
  fs.mkdirSync(output, { recursive: true });
  const emit = (name, value) => fs.writeFileSync(path.join(output, name + ".js"),
    "export default " + JSON.stringify(value) + ";\n");
  const html = fs.readFileSync(path.join(root, "index.html"), "utf8")
    .replace(/<script type="importmap">[^]*?<\/script>/, "")
    .replace('src="./main.js"', 'src="__OFFICE_ENTRY__"');
  if (!html.includes("__OFFICE_ENTRY__")) throw new Error("Missing entry point");
  emit("shell", html);

  const entries = {
    main: ["main.js"], docx: ["docx"], pptx: ["pptx"],
    xlsx: ["xlsx", "chart-ex", "three-d", "region-map", "tiff"],
    "edit-pptx": ["editor.js"], "edit-docx": ["docx-editor.js", "docx-view-fallback.js"],
    "edit-xlsx": ["xlsx-editor.js"],
  };
  const modules = new Map(Object.values(entries).flat().map(name => [
    name.endsWith(".js") ? path.join(root, name) : path.join(vendor, name + ".mjs"), name,
  ]));
  const marker = name => "ooxml-asset:" + name;
  for (const [group, names] of Object.entries(entries)) {
    const files = {};
    const pending = new Map([...modules].filter(([, name]) => names.includes(name)));
    for (const [file, key] of pending) {
      if (file.endsWith(".wasm")) {
        files[key] = { wasm: fs.readFileSync(file, "base64") };
        continue;
      }
      const result = await build({
        entryPoints: [file], format: "esm", bundle: true, write: false,
        target: "es2022", minify: true, legalComments: "inline",
        plugins: [{ name: "office-asset-graph", setup(ctx) {
          ctx.onResolve({filter: /.*/}, args => {
            if (!args.importer) return;
            const target = args.path.startsWith("@silurus/ooxml/")
              ? path.join(vendor, args.path.split("/").at(-1) + ".mjs")
              : path.resolve(args.resolveDir, args.path);
            if (modules.has(target)) return { path: marker(modules.get(target)), external: true };
          });
          ctx.onLoad({filter: /[.]m?js$/}, ({path: source}) => {
            let code = fs.readFileSync(source, "utf8");
            if (source === path.join(root, "main.js")) {
              code = code.replace('"./docx-view-fallback.js"', '"ooxml-asset:docx-view-fallback.js"');
            }
            code = code.replace(/new URL\(["']([^"']+)["'],\s*(import\.meta\.url|location\.href)\)/g,
              (original, relative) => {
                if (!/\.(?:wasm|m?js)$/.test(relative)) return original;
                // wasm-bindgen keeps a default name even though the app
                // supplies the IronCalc URL explicitly.
                const asset = path.resolve(path.dirname(source),
                  source.endsWith("/xlsx-engine-worker.js") && path.basename(relative) === "wasm_bg.wasm"
                    ? "ironcalc.wasm" : relative);
                if (!asset.startsWith(root + path.sep)) throw new Error("Unexpected asset: " + relative);
                const id = path.relative(root, asset).split(path.sep).join("/");
                pending.set(asset, id);
                return "new URL(" + JSON.stringify(marker(id)) + ")";
              });
            return { contents: code, loader: "js" };
          });
        }}],
      });
      files[key] = { js: result.outputFiles[0].text };
    }
    emit(group, files);
    console.log("Browser runtime", group, Object.keys(files).join(", "));
  }
}
