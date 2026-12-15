import {
  configure,
  Uint8ArrayReader,
  Uint8ArrayWriter,
  ZipReader,
  ZipWriter,
  type Entry,
  type FileEntry,
} from "@zip.js/zip.js";
import { indexXml } from "./xml-index.js";
import { readEntryData } from "./zip-read.js";
import type { OpcPackage, PartEntry, TextEdit, XmlIndex } from "./types.js";

// Workers would need a served script URL; parts are small enough to inflate inline.
configure({ useWebWorkers: false });

const utf8Decoder = new TextDecoder("utf-8", { fatal: true, ignoreBOM: true });
const utf8Encoder = new TextEncoder();

/** Decode UTF-8 so that re-encoding returns the same bytes, or throw. */
export function decodeXmlText(bytes: Uint8Array): string {
  if (bytes.length >= 2 && ((bytes[0] === 0xff && bytes[1] === 0xfe) || (bytes[0] === 0xfe && bytes[1] === 0xff))) {
    throw new Error("UTF-16 XML parts are not supported");
  }
  return utf8Decoder.decode(bytes);
}

function isFile(e: Entry): e is FileEntry {
  return !e.directory;
}

class Package implements OpcPackage {
  readonly entries: readonly PartEntry[];
  private readonly zipEntries = new Map<string, Entry>();
  /** Current text of parts changed by editPart. */
  private readonly edited = new Map<string, string>();
  private readonly order: string[];

  constructor(zipEntries: Entry[]) {
    this.order = zipEntries.map((e) => e.filename);
    this.entries = zipEntries.map((e) => ({
      name: e.filename,
      directory: e.directory,
      compressionMethod: e.compressionMethod,
      compressedSize: e.compressedSize,
      uncompressedSize: e.uncompressedSize,
      crc32: e.crc32 ?? e.signature ?? 0,
    }));
    // Part names are equivalent case-insensitively (ECMA-376 Part 2, 6.2.2.3), and a package must not hold two
    // equivalent names (M1.12): POI duplicate-filename-case-insensitive.xlsx is refused as POI refuses it.
    const seen = new Set<string>();
    for (const e of zipEntries) {
      const key = e.filename.toLowerCase();
      if (seen.has(key)) throw new Error(`duplicate zip entry ${e.filename}`);
      seen.add(key);
      this.zipEntries.set(e.filename, e);
    }
  }

  get editedParts(): readonly string[] {
    return this.order.filter((n) => this.edited.has(n));
  }

  private entry(name: string): FileEntry {
    const e = this.zipEntries.get(name);
    if (!e || !isFile(e)) throw new Error(`no part ${name}`);
    return e;
  }

  async readPart(name: string): Promise<Uint8Array> {
    const text = this.edited.get(name);
    if (text !== undefined) return utf8Encoder.encode(text);
    return readEntryData(this.entry(name), { checkCrc32: true });
  }

  async readText(name: string): Promise<string> {
    return this.edited.get(name) ?? decodeXmlText(await this.readPart(name));
  }

  async indexXml(name: string): Promise<XmlIndex> {
    return indexXml(await this.readText(name));
  }

  async editPart(name: string, edits: readonly TextEdit[]): Promise<void> {
    const text = await this.readText(name);
    const sorted = [...edits].sort((a, b) => a.start - b.start);
    let out = "";
    let at = 0;
    for (const e of sorted) {
      if (!(Number.isInteger(e.start) && Number.isInteger(e.end) && e.start >= at && e.end >= e.start && e.end <= text.length)) {
        throw new Error(`bad or overlapping edit [${e.start}, ${e.end}) on ${name}`);
      }
      out += text.slice(at, e.start) + e.insert;
      at = e.end;
    }
    out += text.slice(at);
    indexXml(out); // throws on malformed output; the part stays as it was
    // Text back to the original (e.g. after undo): drop the edit so save copies the original bytes.
    const original = decodeXmlText(await readEntryData(this.entry(name), { checkCrc32: true }));
    if (out === original) this.edited.delete(name);
    else this.edited.set(name, out);
  }

  async save(): Promise<Uint8Array> {
    // No data descriptors: LibreOffice refuses a stored entry that has one, and
    // sizes are known up front. No extended-timestamp extra fields we did not read.
    const writer = new ZipWriter(new Uint8ArrayWriter(), { zip64: false, dataDescriptor: false, extendedTimestamp: false });
    for (const name of this.order) {
      const e = this.zipEntries.get(name)!;
      if (!isFile(e)) {
        await writer.add(name, undefined, { directory: true, lastModDate: e.lastModDate });
        continue;
      }
      const text = this.edited.get(name);
      if (text === undefined) {
        // Copy the compressed bytes exactly; zip.js takes method, CRC and sizes from `entry`.
        const raw = await readEntryData(e, { passThrough: true });
        await writer.add(name, new Uint8ArrayReader(raw), {
          passThrough: true,
          entry: e,
          uncompressedSize: e.uncompressedSize,
          crc32: e.crc32 ?? e.signature ?? 0,
        });
      } else {
        await writer.add(name, new Uint8ArrayReader(utf8Encoder.encode(text)), {
          compressionMethod: e.compressionMethod,
          level: e.compressionMethod === 0 ? 0 : 6,
          lastModDate: e.lastModDate,
        });
      }
    }
    return writer.close();
  }
}

export async function openPackage(bytes: Uint8Array): Promise<OpcPackage> {
  const reader = new ZipReader(new Uint8ArrayReader(bytes));
  const entries = await reader.getEntries();
  return new Package(entries);
}
