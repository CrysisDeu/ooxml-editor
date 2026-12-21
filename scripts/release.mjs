import assert from "node:assert/strict";
import { appendFileSync } from "node:fs";
import { pathToFileURL } from "node:url";

const pattern = /^v(0|[1-9]\d*)\.(0|[1-9]\d*)\.(0|[1-9]\d*)(?:-preview\.(0|[1-9]\d*))?$/;

export function release(tag) {
  const match = pattern.exec(tag);
  assert(match && match[0] === tag, "Expected vX.Y.Z or vX.Y.Z-preview.N");
  assert(match.slice(1).every(n => n === undefined || Number.isSafeInteger(Number(n))));
  return { version: tag.slice(1), channel: match[4] === undefined ? "latest" : "preview" };
}

export function shouldPublish(metadata, version, integrity) {
  const { channel } = release("v" + version);
  const existing = metadata.versions[version];
  if (existing) {
    assert.equal(existing.dist.integrity, integrity, "Published bytes differ. Use a new version.");
    return false;
  }
  const current = metadata["dist-tags"][channel];
  // npm can leave a placeholder on latest until the first stable release.
  if (current && current !== "0.0.0-stage") {
    // npm can assign the first preview to both latest and preview.
    const parts = v => {
      const parsed = release("v" + v);
      const values = v.split(/\.|-preview\./).map(Number);
      if (parsed.channel === "latest") values.push(Infinity);
      return values;
    };
    const previous = parts(current);
    const diff = parts(version).map((n, i) => n - previous[i]).find(n => n !== 0);
    assert(diff > 0, "Refusing to move " + channel + " backwards from " + current);
  }
  return true;
}

if (process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href) {
  const [tag, integrity] = process.argv.slice(2);
  const { version, channel } = release(tag);
  const output = line => appendFileSync(process.env.GITHUB_OUTPUT, line + "\n");
  output("version=" + version);
  output("channel=" + channel);
  if (integrity) {
    const response = await fetch("https://registry.npmjs.org/@crysisdeu%2fooxml-editor",
      { signal: AbortSignal.timeout(30000) });
    assert(response.ok, "Cannot verify the existing package on npm: " + response.status);
    output("publish=" + shouldPublish(await response.json(), version, integrity));
  }
}
