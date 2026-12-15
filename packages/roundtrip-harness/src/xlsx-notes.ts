/**
 * XLSX L10 allowance for cell notes (f2, docs/handover/f2.md allowance N5): a note shows
 * as a small red mark in its cell's corner, so a save that adds or deletes a note repaints
 * that cell of the sheet the notes belong to, although the sheet part itself may be
 * unchanged. The cells are taken only from DECLARED `comment:<ref>` keys of the comments
 * part that the sheet's own relationships name, or, for a comments part the save declares
 * as added (a sheet's first note), from every note in it; each is then masked like a
 * changed cell, and the rest of the sheet is still compared pixel for pixel.
 */
import type { OpcPackage } from "@ooxml-editor/opc-patch";
import type { DeclaredEdit } from "./check.js";

const relsOf = (part: string) => {
  const i = part.lastIndexOf("/");
  return `${part.slice(0, i + 1)}_rels/${part.slice(i + 1)}.rels`;
};

function resolve(from: string, target: string): string {
  if (target.startsWith("/")) return target.slice(1);
  const parts = from.split("/").slice(0, -1);
  for (const p of target.split("/")) {
    if (p === "..") parts.pop();
    else if (p !== "." && p) parts.push(p);
  }
  return parts.join("/");
}

/** Sheet part -> the cells whose note the save declares (comment:<ref> keys of that sheet's comments part). */
export async function declaredNoteCells(pkg: OpcPackage, sheets: readonly string[], edits: readonly DeclaredEdit[], added: readonly string[] = []): Promise<Map<string, string[]>> {
  const out = new Map<string, string[]>();
  for (const sheet of sheets) {
    const rels = relsOf(sheet);
    if (!pkg.entries.some((e) => e.name === rels)) continue;
    const text = await pkg.readText(rels);
    for (const m of text.matchAll(/<(?:[\w.-]+:)?Relationship\b[^>]*>/g)) {
      const type = /\bType="([^"]*)"/.exec(m[0])?.[1] ?? "";
      const target = /\bTarget="([^"]*)"/.exec(m[0])?.[1];
      if (!/\/comments$/.test(type) || !target || /\bTargetMode="External"/.test(m[0])) continue;
      const part = resolve(sheet, target);
      let cells = edits.filter((e) => e.part === part).flatMap((e) => (e.changed ?? []).map((k) => /^comment:([A-Z]{1,3}\d+)(#\d+)?$/.exec(k)?.[1]).filter((r): r is string => !!r));
      if (added.includes(part) && pkg.entries.some((e) => e.name === part)) {
        const t = await pkg.readText(part);
        cells = [...cells, ...[...t.matchAll(/<(?:[\w.-]+:)?comment\b[^>]*?\bref="([A-Z]{1,3}\d+)"/g)].map((x) => x[1]!)];
      }
      if (cells.length) out.set(sheet, [...new Set([...(out.get(sheet) ?? []), ...cells])]);
    }
  }
  return out;
}
