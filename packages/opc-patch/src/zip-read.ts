/**
 * Reading one ZIP entry's data, with one narrow tolerance (p-xlsx, POI 56957.xlsx).
 *
 * zip.js refuses an entry whose local header disagrees with its central directory
 * record ("Ambiguous archive"), because two readers could then read different
 * files. POI 56957.xlsx (and the writer that made it) sets the language encoding
 * flag (bit 11, "names are UTF-8") in the central directory and not in the local
 * headers. For a name that is pure ASCII that bit changes nothing: both readings
 * give the same name and the same data. Only that case is read; any other
 * mismatch (another bit, the compression method, CRC or sizes) still throws.
 */
import { Uint8ArrayWriter, type FileEntry } from "@zip.js/zip.js";

const BITFLAG_WARNING = "mismatched local file header (general purpose bit flag)";
/** Bits zip.js compares: encrypted, data descriptor, strong encryption, language encoding (zip.js BITFLAG_AMBIGUITY_MASK). */
const COMPARED_BITS = 0x1 | 0x8 | 0x40 | 0x800;
const LANGUAGE_ENCODING = 0x800;

type ReadOptions = { checkCrc32?: boolean; passThrough?: boolean };

export async function readEntryData(e: FileEntry, options: ReadOptions): Promise<Uint8Array> {
  try {
    return await e.getData(new Uint8ArrayWriter(), options);
  } catch (err) {
    if ((err as Error).message !== "Ambiguous archive" || (err as { reason?: string }).reason !== BITFLAG_WARNING) throw err;
    const data = await e.getData(new Uint8ArrayWriter(), { ...options, checkLocalDirectory: false });
    const local = e.localDirectory?.rawBitFlag;
    const name = e.rawFilename ?? new Uint8Array();
    const central = e.rawBitFlag;
    const onlyEncodingBit = local !== undefined && central !== undefined && ((local ^ central) & COMPARED_BITS) === LANGUAGE_ENCODING;
    const ascii = name.every((b) => b < 0x80);
    const others = (e.warnings ?? []).filter((w) => w.reason !== BITFLAG_WARNING);
    if (!onlyEncodingBit || !ascii || others.length) throw err;
    return data;
  }
}
