/**
 * The contract every editor (PPTX, XLSX, DOCX) uses to save.
 *
 * Model: an editor never re-serializes a part. It locates an element in the
 * part's original text, replaces that character range, and asks the package to
 * save. Every part it did not edit is copied with its compressed bytes as-is.
 * The rules a save must meet are docs/lossless.md.
 */

/** One ZIP entry, in the order of the original central directory. */
export interface PartEntry {
  /** Entry name without a leading slash, e.g. "ppt/slides/slide1.xml". */
  readonly name: string;
  readonly directory: boolean;
  /** 0 = stored, 8 = deflate. */
  readonly compressionMethod: number;
  readonly compressedSize: number;
  readonly uncompressedSize: number;
  readonly crc32: number;
}

/**
 * One element located in a part's text. Offsets are UTF-16 code-unit indices
 * into the string `XmlIndex.text` (the same string `readText` returns), so
 * `text.slice(start, end)` is the element's exact source.
 */
export interface XmlElementSpan {
  /** Position in document order, also the index into `XmlIndex.elements`. */
  readonly index: number;
  /** Qualified name as written, e.g. "p:sp", "a:t". */
  readonly name: string;
  /** Attribute values as decoded by the XML parser, keyed by qualified name. */
  readonly attributes: Readonly<Record<string, string>>;
  /** Index of the "<" of the start tag. */
  readonly start: number;
  /** Index just past the ">" of the end tag (or of the self-closing tag). */
  readonly end: number;
  /** Index just past the start tag; equals `end` when self-closing. */
  readonly contentStart: number;
  /** Index of the "</" of the end tag; equals `end` when self-closing. */
  readonly contentEnd: number;
  readonly selfClosing: boolean;
  /** Index of the parent element, -1 for the root. */
  readonly parent: number;
  readonly depth: number;
}

export interface XmlIndex {
  readonly text: string;
  /** Every element in document order. */
  readonly elements: readonly XmlElementSpan[];
  children(element: XmlElementSpan): XmlElementSpan[];
}

/** Replace `text.slice(start, end)` with `insert`. Offsets as in XmlElementSpan. */
export interface TextEdit {
  readonly start: number;
  readonly end: number;
  readonly insert: string;
}

export interface OpcPackage {
  readonly entries: readonly PartEntry[];
  /** Current bytes of a part (after any edits), inflated. */
  readPart(name: string): Promise<Uint8Array>;
  /**
   * Current text of an XML part. Throws unless the part is UTF-8 (a BOM is
   * kept as U+FEFF, so encoding the text gives the original bytes back).
   */
  readText(name: string): Promise<string>;
  /** Index of the current text of an XML part. Throws if it is not well-formed. */
  indexXml(name: string): Promise<XmlIndex>;
  /**
   * Apply non-overlapping edits to the CURRENT text of a part (offsets from
   * the latest `readText`/`indexXml`). Throws if the result is not well-formed
   * XML, leaving the part unchanged. Indexes taken before are stale after this.
   * An edit that brings the text back to the original un-edits the part.
   */
  editPart(name: string, edits: readonly TextEdit[]): Promise<void>;
  /** Names of parts changed by `editPart`, in entry order. */
  readonly editedParts: readonly string[];
  /**
   * Write the package. Entries keep their order. An unedited entry keeps its
   * compressed bytes, CRC and sizes. An edited entry is recompressed with its
   * original method.
   */
  save(): Promise<Uint8Array>;
}
