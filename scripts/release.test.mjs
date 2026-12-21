import { test } from "node:test";
import assert from "node:assert/strict";
import { release, shouldPublish } from "./release.mjs";

test("only explicit stable and numbered preview tags are valid", () => {
  assert.deepEqual(release("v1.2.3"), { version: "1.2.3", channel: "latest" });
  assert.deepEqual(release("v0.1.0-preview.3"), { version: "0.1.0-preview.3", channel: "preview" });
  for (const tag of ["main", "v01.2.3", "v1.0", "v1.0.0-beta", "v1.0.0-preview.01", "v1.0.0\n", "v1.2.3+build"]) {
    assert.throws(() => release(tag));
  }
});

test("check each channel independently and compare version numbers numerically", () => {
  const metadata = { "dist-tags": { preview: "1.1.0-preview.9", latest: "1.0.2" }, versions: {} };
  assert.ok(shouldPublish(metadata, "1.1.0-preview.10", "hash"));
  assert.ok(shouldPublish(metadata, "1.0.3", "hash"));
  assert.throws(() => shouldPublish(metadata, "1.1.0-preview.8", "hash"));
  assert.throws(() => shouldPublish(metadata, "0.9.9", "hash"));
  metadata["dist-tags"].latest = "0.0.0-stage";
  assert.ok(shouldPublish(metadata, "1.0.0", "hash"));
  delete metadata["dist-tags"].latest;
  assert.ok(shouldPublish(metadata, "1.0.0", "hash"));
});

test("the first stable release can replace the initial preview on latest", () => {
  const metadata = { "dist-tags": { latest: "0.1.0-preview.2", preview: "0.1.0-preview.2" }, versions: {} };
  assert.ok(shouldPublish(metadata, "0.1.0", "hash"));
  assert.ok(shouldPublish(metadata, "0.1.0-preview.3", "hash"));
  assert.throws(() => shouldPublish(metadata, "0.0.9", "hash"));
});

test("allow retries only for identical npm tarballs", () => {
  const metadata = { versions: { "1.0.0": { dist: { integrity: "hash" } } } };
  assert.equal(shouldPublish(metadata, "1.0.0", "hash"), false);
  assert.throws(() => shouldPublish(metadata, "1.0.0", "changed"));
});
