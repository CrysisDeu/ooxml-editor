import test from "node:test";
import assert from "node:assert/strict";
import { mountOffice } from "./package/index.js";
globalThis.location = new URL("https://app.example/tools/");

globalThis.document = {
  baseURI: location.href,
  createElement: () => Object.assign(new EventTarget(), {
    contentWindow: new EventTarget(), style: {}, remove() { this.removed = true; },
  }),
};
const host = { appendChild(frame) { frame.contentWindow.location = new URL(frame.src); } };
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
  const { frame, destroy } = mountOffice(host, { assets: "/office/", file: new Blob(["hello"]), name: "演示.pptx",
    mode: "edit", onSave: (bytes, name) => { saved = [bytes[0], name]; } });
  const params = new URL(frame.src).searchParams;
  assert.equal(params.get("name"), "演示.pptx");
  assert.equal(params.get("mode"), "edit");
  const blob = params.get("file");
  assert.equal(await (await fetch(blob)).text(), "hello");
  frame.dispatchEvent(new Event("load"));
  const event = new CustomEvent("ooxml:save", { cancelable: true,
    detail: { bytes: new Uint8Array([42]), name: "演示.edited.pptx" } });
  assert.equal(frame.contentWindow.dispatchEvent(event), false);
  assert.deepEqual(saved, [42, "演示.pptx"]);
  destroy();
  assert.ok(frame.removed);
  await assert.rejects(fetch(blob));
});
test("reject invalid mount options", () => {
  assert.throws(() => mountOffice(host, { assets: "https://elsewhere.example/" }));
  assert.throws(() => mountOffice(host, { file: new Blob() }));
  assert.throws(() => mountOffice(host, { mode: "unknown" }));
});
test("Electron renderer can pass an exact byte slice using its app origin", async () => {
  const previous = globalThis.location;
  try {
    globalThis.location = new URL("app://workspace/home.html");
    document.baseURI = location.href;
    const doc = mountOffice(host, { assets: "/office/", name: "budget.xlsx", file: Uint8Array.of(9, 1, 2, 8).subarray(1, 3) });
    const url = new URL(doc.frame.src);
    assert.equal(url.host, "workspace");
    assert.equal(url.searchParams.get("embedded"), "1");
    assert.deepEqual([...new Uint8Array(await (await fetch(url.searchParams.get("file"))).arrayBuffer())], [1, 2]);
    assert.throws(() => mountOffice(host, { assets: "app://different/office/" }));
    doc.destroy();
  } finally {
    globalThis.location = previous;
    document.baseURI = previous.href;
  }
});
test("save conflicts and failed writes are reported to the host", async () => {
  let reject, writes = 0;
  const errors = [];
  const doc = mountOffice(host, { assets: "/office/", file: "/private/1", name: "team.docx", mode: "edit",
    onSave: () => { writes++; return new Promise((_, fail) => { reject = fail; }); },
    onError: err => errors.push(err.message) });
  doc.frame.dispatchEvent(new Event("load"));
  const send = () => doc.frame.contentWindow.dispatchEvent(new CustomEvent("ooxml:save", {
    cancelable: true, detail: { name: "team.edited.docx", bytes: new Uint8Array(4) },
  }));
  assert.equal(send(), false);
  assert.ok(doc.saving);
  assert.equal(send(), false);
  assert.equal(writes, 1);
  reject(new Error("Version changed"));
  await new Promise(resolve => setImmediate(resolve));
  assert.equal(doc.saving, false);
  assert.match(errors[0], /progress/);
  assert.equal(errors[1], "Version changed");
  doc.destroy();
});
