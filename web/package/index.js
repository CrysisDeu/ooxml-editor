/** Mount a same-origin static Office viewer. Local files never need an upload URL. */
export function mountOffice(container, { assets = "/office/", file, name, mode = "view", onSave } = {}) {
  if (!["view", "edit"].includes(mode)) throw new TypeError("Expected view or edit");
  const base = new URL(assets, document.baseURI);
  if (base.origin !== location.origin || !/^https?:$/.test(base.protocol)) {
    throw new TypeError("Serve Office assets from your app's origin");
  }
  if (!base.pathname.endsWith("/")) base.pathname += "/";
  const url = new URL("index.html", base);
  url.searchParams.set("mode", mode);
  let blob;
  if (file instanceof Blob) {
    name ||= file.name;
    if (!name) throw new TypeError("Pass a name with the extension for a Blob");
    blob = URL.createObjectURL(file);
    url.searchParams.set("file", blob);
  } else if (file != null) {
    url.searchParams.set("file", new URL(file, document.baseURI).href);
  }
  if (name) url.searchParams.set("name", name);
  const frame = document.createElement("iframe");
  frame.title = name || "Office document";
  frame.style.cssText = "display:block;width:100%;height:100%;border:0";
  frame.referrerPolicy = "no-referrer";
  if (onSave) {
    frame.addEventListener("load", () => {
      frame.contentWindow.addEventListener("ooxml:save", (event) => {
        event.preventDefault();
        onSave(event.detail.bytes, event.detail.name);
      });
    });
  }
  frame.src = url.href;
  container.appendChild(frame);
  return {
    frame,
    destroy() {
      frame.remove();
      if (blob) URL.revokeObjectURL(blob);
      blob = undefined;
    },
  };
}
