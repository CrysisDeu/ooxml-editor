// Keep all import specifiers literal so bundlers can split by format.
// No fetch of executable code from another origin, and no public/ directory.
const viewers = {
  docx: () => import("./runtime/docx.js"),
  xlsx: () => import("./runtime/xlsx.js"),
  pptx: () => import("./runtime/pptx.js"),
};
const editors = {
  docx: () => import("./runtime/edit-docx.js"),
  xlsx: () => import("./runtime/edit-xlsx.js"),
  pptx: () => import("./runtime/edit-pptx.js"),
};
export async function prepareFrame(frame, params, urls, active) {
  let name = params.get("name");
  if (!name && params.has("file")) name = decodeURIComponent(new URL(params.get("file")).pathname);
  const ext = name?.split(".").pop().toLowerCase();
  const formats = !params.has("file") ? Object.keys(viewers)
    : [ext === "docx" || ext === "docm" ? "docx" : ext === "xlsx" || ext === "xlsm" ? "xlsx" : "pptx"];
  const [shell, ...parts] = await Promise.all([
    import("./runtime/shell.js"), import("./runtime/main.js"),
    ...formats.map(fmt => viewers[fmt]()),
    ...(params.get("mode") === "edit" ? formats.map(fmt => editors[fmt]()) : []),
  ]);
  if (!active()) return;
  const files = Object.assign(Object.create(null), ...parts.map(part => part.default));
  const resolved = new Map();
  function resolve(id) {
    if (resolved.has(id)) return resolved.get(id);
    const file = files[id];
    // Dynamic imports in main for formats outside this instance are unreachable:
    // the host remounts when the selected file changes.
    if (!file) return "ooxml-unused:" + id;
    const payload = file.wasm
      ? new Blob([Uint8Array.from(atob(file.wasm), c => c.charCodeAt(0))], { type: "application/wasm" })
      : new Blob([file.js.replace(/ooxml-asset:([a-zA-Z0-9_.\/-]+)/g,
          (_, dep) => resolve(dep))], { type: "text/javascript" });
    const url = URL.createObjectURL(payload);
    urls.push(url);
    resolved.set(id, url);
    return url;
  }
  frame.setAttribute("data-office", params.toString());
  frame.srcdoc = shell.default.replace("__OFFICE_ENTRY__", resolve("main.js"));
}
