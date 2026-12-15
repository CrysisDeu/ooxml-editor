#!/usr/bin/env node
/**
 * API probe: does every element @silurus/ooxml reports map back to one XML
 * element through the PUBLIC API (shapeId, origin, getSlideIndexByPartName)?
 *
 * usage: ooxml-probe [--redact] [--detail] <file.pptx>... > probe.json
 * --redact prints no shape names (use it for private samples).
 */
import fs from "node:fs";
import path from "node:path";
import { openPackage, type XmlIndex } from "@ooxml-editor/opc-patch";
import { openViewer, probeDeck } from "./viewer.js";
import { readRels, relOfType, shapesById, slideParts, type ShapeXml } from "./pptx-parts.js";

interface Row {
  slide: number;
  part: string;
  elementIndex: number;
  origin: string;
  type: string;
  shapeId: string | null;
  name: string | null;
  resolvedPart: string | null;
  xml: string; // "p:sp" etc, or "missing" / "dup:N" / "no-id"
  insideGroup: boolean;
  placeholder: boolean;
  emptyPlaceholder: boolean;
  table: boolean;
}

async function main() {
  const args = process.argv.slice(2);
  const redact = args.includes("--redact");
  const detail = args.includes("--detail");
  const files = args.filter((a) => !a.startsWith("--"));
  const viewer = await openViewer();
  const report: unknown[] = [];
  try {
    for (const file of files) {
      const bytes = new Uint8Array(fs.readFileSync(file));
      const pkg = await openPackage(bytes);
      const parts = await slideParts(pkg);
      const probe = await probeDeck(viewer, bytes, parts);
      const cache = new Map<string, Promise<XmlIndex>>();
      const idx = (p: string) => {
        let v = cache.get(p);
        if (!v) cache.set(p, (v = pkg.indexXml(p)));
        return v;
      };
      const rows: Row[] = [];
      for (let s = 0; s < probe.slideCount; s++) {
        const slidePart = parts[s]!;
        const layout = relOfType(await readRels(pkg, slidePart), "slideLayout");
        const master = layout ? relOfType(await readRels(pkg, layout), "slideMaster") : undefined;
        for (const e of probe.slides[s] ?? []) {
          const target = e.origin === "slide" ? slidePart : e.origin === "layout" ? layout : e.origin === "master" ? master : undefined;
          let xml = "no-id";
          let hit: ShapeXml | undefined;
          if (e.shapeId !== null && target) {
            const found = shapesById(await idx(target)).get(e.shapeId) ?? [];
            xml = found.length === 0 ? "missing" : found.length > 1 ? `dup:${found.length}` : found[0]!.element.name;
            if (found.length === 1) hit = found[0];
          }
          rows.push({
            slide: s,
            part: slidePart,
            elementIndex: e.elementIndex,
            origin: e.origin,
            type: e.type,
            shapeId: e.shapeId,
            name: redact ? null : e.name,
            resolvedPart: target ?? null,
            xml,
            insideGroup: hit?.insideGroup ?? false,
            placeholder: hit?.placeholder ?? false,
            emptyPlaceholder: !!hit && hit.placeholder && !hit.hasText,
            table: hit?.table ?? false,
          });
        }
      }
      // Groups in the slide XML, and whether the viewer reports the group itself.
      let xmlGroups = 0, groupsReported = 0, groupChildrenInXml = 0;
      for (let s = 0; s < parts.length; s++) {
        const shapes = shapesById(await idx(parts[s]!));
        const reported = new Set(rows.filter((r) => r.slide === s && r.origin === "slide").map((r) => r.shapeId));
        for (const list of shapes.values()) for (const sh of list) {
          if (sh.element.name === "p:grpSp" && sh.element.depth > 2) {
            xmlGroups++;
            if (reported.has(sh.id)) groupsReported++;
          }
          if (sh.insideGroup) groupChildrenInXml++;
        }
      }
      const partIndexOk = parts.every((p, i) => probe.partIndex[p]?.bare === i);
      const partIndexSlashOk = parts.every((p, i) => probe.partIndex[p]?.slash === i);
      const count = (f: (r: Row) => boolean) => rows.filter(f).length;
      const summary = {
        file: redact ? path.basename(file) : file,
        slides: probe.slideCount,
        slidePartsInPresentationXml: parts.length,
        getSlideIndexByPartName: { bare: partIndexOk, leadingSlash: partIndexSlashOk },
        elements: rows.length,
        byOrigin: Object.fromEntries(["slide", "layout", "master", "unknown"].map((o) => [o, count((r) => r.origin === o)])),
        byType: rows.reduce<Record<string, number>>((m, r) => ((m[r.type] = (m[r.type] ?? 0) + 1), m), {}),
        noShapeId: count((r) => r.shapeId === null),
        resolvedUnique: count((r) => !["no-id", "missing"].includes(r.xml) && !r.xml.startsWith("dup")),
        missingInXml: count((r) => r.xml === "missing"),
        duplicateIdInPart: count((r) => r.xml.startsWith("dup")),
        resolvedTo: rows.reduce<Record<string, number>>((m, r) => ((m[r.xml] = (m[r.xml] ?? 0) + 1), m), {}),
        groupChildrenReported: count((r) => r.insideGroup),
        groupChildrenInSlideXml: groupChildrenInXml,
        groupsInSlideXml: xmlGroups,
        groupElementsReported: groupsReported,
        tablesReported: count((r) => r.type === "table"),
        tablesResolvedToATbl: count((r) => r.type === "table" && r.table),
        placeholdersOnSlides: count((r) => r.origin === "slide" && r.placeholder),
        emptyPlaceholdersOnSlides: count((r) => r.origin === "slide" && r.emptyPlaceholder),
      };
      report.push(detail ? { ...summary, rows } : summary);
      process.stderr.write(`${summary.file}: ${summary.elements} elements, ${summary.resolvedUnique} resolved\n`);
    }
  } finally {
    await viewer.close();
  }
  process.stdout.write(JSON.stringify(report, null, 1) + "\n");
}

main().catch((e) => {
  console.error(e);
  process.exit(1);
});
