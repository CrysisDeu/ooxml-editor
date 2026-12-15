/**
 * Adding and removing ZIP entries, which opc-patch cannot do yet (requested in
 * docs/handover/b4.md). Runs AFTER opc-patch has saved its range edits: every
 * kept entry is copied with passThrough (same compressed bytes, method and
 * CRC, as opc-patch does); new entries are appended at the end, deflated.
 * shortcut: a second zip pass; replace with opc-patch addPart/deletePart when it has them.
 */
import { configure, TextReader, Uint8ArrayReader, Uint8ArrayWriter, ZipReader, ZipWriter, type Entry, type FileEntry } from "@zip.js/zip.js";
import { readEntryData } from "@ooxml-editor/opc-patch";

configure({ useWebWorkers: false });

export async function addRemoveEntries(bytes: Uint8Array, add: readonly { name: string; text: string }[], remove: readonly string[]): Promise<Uint8Array> {
  if (!add.length && !remove.length) return bytes;
  const entries: Entry[] = await new ZipReader(new Uint8ArrayReader(bytes)).getEntries();
  // Part names are case-insensitive (OPC), so xl/worksheets/Sheet1.xml and sheet1.xml clash.
  const names = new Set(entries.map((e) => e.filename.toLowerCase()));
  for (const a of add) if (names.has(a.name.toLowerCase())) throw new Error(`entry ${a.name} exists`);
  const writer = new ZipWriter(new Uint8ArrayWriter(), { zip64: false, dataDescriptor: false, extendedTimestamp: false });
  for (const e of entries) {
    if (remove.includes(e.filename)) continue;
    if (e.directory) {
      await writer.add(e.filename, undefined, { directory: true, lastModDate: e.lastModDate });
      continue;
    }
    const f = e as FileEntry;
    const raw = await readEntryData(f, { passThrough: true });
    await writer.add(e.filename, new Uint8ArrayReader(raw), { passThrough: true, entry: f, uncompressedSize: f.uncompressedSize, crc32: f.crc32 ?? f.signature ?? 0 });
  }
  for (const a of add) await writer.add(a.name, new TextReader(a.text), { compressionMethod: 8, level: 6 });
  return writer.close();
}
