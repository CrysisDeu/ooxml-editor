import test from "node:test";
import assert from "node:assert/strict";
import { mountOffice } from "./package/index.js";
globalThis.location = new URL("https://app.example/tools/");
const frameWindow = new EventTarget();
globalThis.document = {
  baseURI: location.href,
  createElement: () => Object.assign(new EventTarget(), {
    contentWindow: frameWindow, style: {}, remove() { this.removed = true; },
  }),
};
const host = { appendChild() {} };
test("nested paths and a signed source URL stay intact", () => {
  const file = "https://files.example/a%20b.xlsx?q=1&signature=a+b";
  const { frame } = mountOffice(host, { assets: "./embed", file });
  const url = new URL(frame.src);
  assert.equal(url.pathname, "/tools/embed/index.html");
  assert.equal(url.searchParams.get("file"), file);
  assert.equal(url.searchParams.get("mode"), "view");
});
test("local bytes, save and cleanup", async () => {
  let saved;
  const { frame, destroy } = mountOffice(host, { file: new Blob(["hello"]), name: "演示.pptx",
    mode: "edit", onSave: (bytes, name) => { saved = [bytes[0], name]; } });
  const params = new URL(frame.src).searchParams;
  assert.equal(params.get("name"), "演示.pptx");
  assert.equal(params.get("mode"), "edit");
  const blob = params.get("file");
  assert.equal(await (await fetch(blob)).text(), "hello");
  frame.dispatchEvent(new Event("load"));
  const event = new CustomEvent("ooxml:save", { cancelable: true,
    detail: { bytes: new Uint8Array([42]), name: "演示.edited.pptx" } });
  assert.equal(frameWindow.dispatchEvent(event), false);
  assert.deepEqual(saved, [42, "演示.edited.pptx"]);
  destroy();
  assert.ok(frame.removed);
  await assert.rejects(fetch(blob));
});
test("reject invalid mount options", () => {
  assert.throws(() => mountOffice(host, { assets: "https://elsewhere.example/" }));
  assert.throws(() => mountOffice(host, { file: new Blob() }));
  assert.throws(() => mountOffice(host, { mode: "unknown" }));
});
