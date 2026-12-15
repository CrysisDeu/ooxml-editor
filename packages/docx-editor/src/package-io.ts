/**
 * Adding ZIP entries (new media, a new comments part), which opc-patch cannot do yet.
 * Runs after opc-patch has saved its range edits: every kept entry is copied with
 * passThrough (same compressed bytes, method and CRC), new entries are appended,
 * deflated. The same approach as xlsx-editor/src/package-io.ts.
 * shortcut: a second zip pass; replace with opc-patch addPart when it has one.
 */
import { configure, Uint8ArrayReader, Uint8ArrayWriter, ZipReader, ZipWriter, type Entry, type FileEntry } from "@zip.js/zip.js";

configure({ useWebWorkers: false });

export async function addEntries(bytes: Uint8Array, add: readonly { name: string; data: Uint8Array }[]): Promise<Uint8Array> {
  if (!add.length) return bytes;
  const entries: Entry[] = await new ZipReader(new Uint8ArrayReader(bytes)).getEntries();
  // Part names are case-insensitive (OPC).
  const names = new Set(entries.map((e) => e.filename.toLowerCase()));
  for (const a of add) if (names.has(a.name.toLowerCase())) throw new Error(`entry ${a.name} exists`);
  const writer = new ZipWriter(new Uint8ArrayWriter(), { zip64: false, dataDescriptor: false, extendedTimestamp: false });
  for (const e of entries) {
    if (e.directory) {
      await writer.add(e.filename, undefined, { directory: true, lastModDate: e.lastModDate });
      continue;
    }
    const f = e as FileEntry;
    const raw = await f.getData(new Uint8ArrayWriter(), { passThrough: true });
    await writer.add(e.filename, new Uint8ArrayReader(raw), { passThrough: true, entry: f, uncompressedSize: f.uncompressedSize, crc32: f.crc32 ?? f.signature ?? 0 });
  }
  for (const a of add) await writer.add(a.name, new Uint8ArrayReader(a.data), { compressionMethod: 8, level: 6 });
  return writer.close();
}
