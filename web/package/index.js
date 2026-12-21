/** Embed Office assets served from the same origin as the web or Electron app. */
export function mountOffice(container, { assets, file, name, mode = "view", onSave, onError } = {}) {
  if (!["view", "edit"].includes(mode)) throw new TypeError("Expected view or edit");
  const base = new URL(assets ?? "./", document.baseURI);
  // Chromium knows the app's registered Electron scheme. Compare protocol and
  // host explicitly since URL.origin may be "null" for non-HTTP schemes.
  if (!base.host || base.protocol === "file:" || base.protocol !== location.protocol ||
      base.host !== location.host || base.username || base.password) {
    throw new TypeError("Serve Office assets from your app's origin");
  }
  if (!base.pathname.endsWith("/")) base.pathname += "/";
  const url = new URL("index.html", base);
  url.searchParams.set("mode", mode);
  if (file != null) url.searchParams.set("embedded", "1");
  let blob;
  if (file instanceof ArrayBuffer || ArrayBuffer.isView(file)) file = new Blob([file]);
  if (file instanceof Blob) {
    name ||= file.name;
    if (!name) throw new TypeError("Provide a name with the extension for binary data");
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
  const runtimeUrls = [];
  let disposed = false;
  let writing = false;
  async function save(event) {
    event.preventDefault();
    if (disposed) return;
    if (writing) {
      onError?.(new Error("Save already in progress. Save again when it finishes."));
      return;
    }
    writing = true;
    try {
      await onSave(event.detail.bytes, name || event.detail.name);
    } catch (error) {
      if (onError) onError(error);
      else console.error("Could not save Office file", error);
    } finally {
      writing = false;
    }
  }
  function attach() {
    if (!disposed && frame.contentWindow.location.href === (assets ? url.href : "about:srcdoc")) {
      frame.contentWindow.addEventListener("ooxml:save", save);
    }
  }
  if (onSave) frame.addEventListener("load", attach);
  if (assets) frame.src = url.href;
  else {
    frame.srcdoc = '<p style="font:14px system-ui;color:#53647b">Loading Office viewer…</p>';
    import("./runtime.js").then(({ prepareFrame }) =>
      prepareFrame(frame, url.searchParams, runtimeUrls, () => !disposed)
    ).catch(error => {
      if (disposed) return;
      frame.srcdoc = "<p>Could not load the Office viewer.</p>";
      if (onError) onError(error);
      else console.error(error);
    });
  }
  container.appendChild(frame);
  return {
    frame,
    get saving() { return writing; },
    destroy() {
      if (disposed) return;
      disposed = true;
      frame.removeEventListener("load", attach);
      frame.remove();
      if (blob) URL.revokeObjectURL(blob);
      for (const url of runtimeUrls) URL.revokeObjectURL(url);
    },
  };
}
