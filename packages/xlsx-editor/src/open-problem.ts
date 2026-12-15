/**
 * Why a workbook cannot be opened, in words a user can act on (p-xlsx).
 *
 * No imports: the demo's viewer page uses it in view-only mode, which loads no
 * editing code. It reads the first bytes (an encrypted or legacy file is an OLE2
 * compound file, not a ZIP) and, after a failed open, the error message.
 */

const OLE2 = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
const ZIP = [0x50, 0x4b, 0x03, 0x04];

const startsWith = (b: Uint8Array, sig: readonly number[]) => b.length >= sig.length && sig.every((x, i) => b[i] === x);

/** "EncryptionInfo" in UTF-16LE: the stream name an encrypted OOXML file has inside its OLE2 container (MS-OFFCRYPTO 2.3.4). */
function hasUtf16(b: Uint8Array, s: string): boolean {
  const n = s.length * 2;
  outer: for (let i = 0; i + n <= b.length; i++) {
    for (let k = 0; k < s.length; k++) if (b[i + 2 * k] !== s.charCodeAt(k) || b[i + 2 * k + 1] !== 0) continue outer;
    return true;
  }
  return false;
}

/** A problem the first bytes show, before anything parses the file; null when they look like a ZIP package. */
export function bytesProblem(bytes: Uint8Array): string | null {
  if (!bytes.length) return "The file is empty.";
  if (startsWith(bytes, OLE2)) {
    return hasUtf16(bytes, "EncryptionInfo")
      ? "This workbook is encrypted (password-protected). Open it in Excel, remove the password (File > Info > Protect Workbook > Encrypt with Password), save it and open it again."
      : "This is an old binary Excel file (.xls) or another OLE2 file, not an .xlsx package. Save it as .xlsx in Excel or LibreOffice and open it again.";
  }
  if (!startsWith(bytes, ZIP)) return "This is not an .xlsx file: an .xlsx is a ZIP package, and this file does not start like one.";
  return null;
}

// zip.js's errors, and @silurus/ooxml's viewer's ("not a readable ZIP package").
const ZIP_ERRORS =
  /not a readable ZIP package|ZIP central directory|End of central directory not found|Central directory header not found|Local file header not found|Invalid CRC32|Invalid signature|Entry data out of bounds|Ambiguous archive|File format is not recognized|Split zip file|Unsafe filename|Invalid pass|encrypted entry|Encryption method not supported|unexpected end|invalid (block|distance|stored|code)|incorrect header check|Zip64/i;

const OURS = /^(The file is (empty|damaged)|The file declares XML entities|This workbook is encrypted|This is an old binary|This is not an \.xlsx|The package has no workbook)/;

/** The message for a failed open: the bytes' problem, else what the error says, else null (show the error itself). */
export function openProblem(bytes: Uint8Array, error?: unknown): string | null {
  const first = bytesProblem(bytes);
  if (first) return first;
  const m = error instanceof Error ? error.message : error === undefined ? "" : String(error);
  if (!m) return null;
  if (OURS.test(m)) return m; // already said (the session's own message, shown again by the page)
  const dup = /duplicate zip entry (.+)|ZIP item names must be unique: (.+)/.exec(m);
  if (dup) return `The file is damaged: it has two parts named ${dup[1] ?? dup[2]}, so which one is the real one is not known.`;
  if (ZIP_ERRORS.test(m)) return `The file is damaged: its ZIP structure is broken (${m}). It may be cut off or corrupted; get a fresh copy.`;
  if (/undefined entity|DOCTYPE|\bDTD\b/i.test(m))
    return `The file declares XML entities (a DOCTYPE), which can expand into huge text (an "XML bomb"); it is not read, for safety (${m}).`;
  if (/^no part |no workbook/i.test(m)) return `The package has no workbook part (${m}); it is not a spreadsheet, or it is damaged.`;
  if (/^\d+:\d+: /.test(m) || /UTF-16 XML parts|malformed|not well-formed|unclosed|unexpected close tag|text data outside of root node/i.test(m))
    return `The file is damaged: a part is not well-formed XML (${m}).`;
  return null;
}
