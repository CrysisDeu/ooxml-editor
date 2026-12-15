#!/usr/bin/env node
/**
 * Make test saves with opc-patch.
 *
 * usage: ooxml-resave <in> <out>                 save with no edit
 *        ooxml-resave --edit-first-at <in> <out> replace the text of the first
 *                                                 non-empty <a:t> on a slide
 * Prints the declared edit (part#element) for ooxml-roundtrip --edit, or "".
 */
import fs from "node:fs";
import { openPackage, type OpcPackage } from "@ooxml-editor/opc-patch";
import { slideParts } from "./pptx-parts.js";

export const EDIT_TEXT = "Edited \u2713 \u6539 & <ok>";
const escapeText = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");

/** Replace the content of the first non-empty a:t in slide order. Returns part#a:t. */
export async function editFirstAt(pkg: OpcPackage): Promise<string> {
  for (const part of await slideParts(pkg)) {
    const idx = await pkg.indexXml(part);
    const at = idx.elements.find((e) => e.name === "a:t" && !e.selfClosing && e.contentEnd > e.contentStart);
    if (!at) continue;
    await pkg.editPart(part, [{ start: at.contentStart, end: at.contentEnd, insert: escapeText(EDIT_TEXT) }]);
    return `${part}#a:t`;
  }
  throw new Error("no slide has a non-empty <a:t>");
}

async function main() {
  const args = process.argv.slice(2);
  const edit = args[0] === "--edit-first-at";
  const [input, output] = edit ? args.slice(1) : args;
  if (!input || !output) {
    console.error("usage: ooxml-resave [--edit-first-at] <in> <out>");
    process.exit(2);
  }
  const pkg = await openPackage(new Uint8Array(fs.readFileSync(input)));
  const declared = edit ? await editFirstAt(pkg) : "";
  fs.writeFileSync(output, await pkg.save());
  console.log(declared);
}

if (import.meta.url === `file://${process.argv[1]}`) {
  main().catch((e) => {
    console.error(e);
    process.exit(1);
  });
}
