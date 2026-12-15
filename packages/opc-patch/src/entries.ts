/**
 * Adding and removing ZIP entries on a package that `save()` already wrote.
 * Every kept entry is copied with passThrough (same compressed bytes, method and
 * CRC, as `save()` does); new entries are appended at the end, deflated.
 * shortcut: a second zip pass after save(); fold into Package when a third editor needs it.
 * (xlsx-editor/src/package-io.ts has the text-only copy this came from.)
 */
import { configure, Uint8ArrayReader, Uint8ArrayWriter, ZipReader, ZipWriter, type Entry, type FileEntry } from "@zip.js/zip.js";
import { readEntryData } from "./zip-read.js";

configure({ useWebWorkers: false });

export interface AddedEntry {
  name: string;
  data: string | Uint8Array;
}

export async function addRemoveEntries(bytes: Uint8Array, add: readonly AddedEntry[], remove: readonly string[]): Promise<Uint8Array> {
  if (!add.length && !remove.length) return bytes;
  const entries: Entry[] = await new ZipReader(new Uint8ArrayReader(bytes)).getEntries();
  // Part names are case-insensitive (OPC).
  const kept = entries.filter((e) => !remove.includes(e.filename));
  const names = new Set(kept.map((e) => e.filename.toLowerCase()));
  for (const a of add) {
    if (names.has(a.name.toLowerCase())) throw new Error(`entry ${a.name} exists`);
    names.add(a.name.toLowerCase());
  }
  const writer = new ZipWriter(new Uint8ArrayWriter(), { zip64: false, dataDescriptor: false, extendedTimestamp: false });
  for (const e of kept) {
    if (e.directory) {
      await writer.add(e.filename, undefined, { directory: true, lastModDate: e.lastModDate });
      continue;
    }
    const f = e as FileEntry;
    const raw = await readEntryData(f, { passThrough: true });
    await writer.add(e.filename, new Uint8ArrayReader(raw), { passThrough: true, entry: f, uncompressedSize: f.uncompressedSize, crc32: f.crc32 ?? f.signature ?? 0 });
  }
  const enc = new TextEncoder();
  for (const a of add) await writer.add(a.name, new Uint8ArrayReader(typeof a.data === "string" ? enc.encode(a.data) : a.data), { compressionMethod: 8, level: 6 });
  return writer.close();
}
