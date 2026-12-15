/**
 * The deck being edited: opc-patch's package (range edits on existing parts,
 * raw copies of the rest) plus the parts an edit adds (a slide, a picture) or
 * removes (a deleted slide). Added parts live here until save, which writes
 * them after opc-patch's own save (addRemoveEntries).
 *
 * `put` / `get` deal in whole-part values so a history entry can hold the
 * before and after of every part one action touched: text for XML, bytes for
 * media, null for "not in the package".
 */
import { addRemoveEntries, indexXml, type OpcPackage, type XmlIndex } from "@ooxml-editor/opc-patch";

export type PartValue = string | Uint8Array | null;

export class Deck {
  private readonly added = new Map<string, string | Uint8Array>();
  private readonly removed = new Set<string>();
  private readonly existing: Set<string>;

  constructor(readonly pkg: OpcPackage) {
    this.existing = new Set(pkg.entries.filter((e) => !e.directory).map((e) => e.name));
  }

  has(name: string): boolean {
    return this.added.has(name) || (this.existing.has(name) && !this.removed.has(name));
  }

  /** Every part name in the deck now (original order, then added ones). */
  names(): string[] {
    return [...[...this.existing].filter((n) => !this.removed.has(n)), ...this.added.keys()];
  }

  /** A name no part has, ignoring case (OPC part names are case-insensitive). */
  freeName(make: (n: number) => string, from = 1): string {
    const taken = new Set([...this.existing, ...this.added.keys()].map((n) => n.toLowerCase()));
    for (let n = from; ; n++) if (!taken.has(make(n).toLowerCase())) return make(n);
  }

  async readText(name: string): Promise<string> {
    const a = this.added.get(name);
    if (typeof a === "string") return a;
    if (a) return new TextDecoder().decode(a);
    if (this.removed.has(name)) throw new Error(`no part ${name}`);
    return this.pkg.readText(name);
  }

  async readPart(name: string): Promise<Uint8Array> {
    const a = this.added.get(name);
    if (a !== undefined) return typeof a === "string" ? new TextEncoder().encode(a) : a;
    if (this.removed.has(name)) throw new Error(`no part ${name}`);
    return this.pkg.readPart(name);
  }

  async indexXml(name: string): Promise<XmlIndex> {
    return indexXml(await this.readText(name));
  }

  /** Edits on the current text of a part (opc-patch semantics; added parts take them too). */
  async editPart(name: string, edits: readonly { start: number; end: number; insert: string }[]): Promise<void> {
    const a = this.added.get(name);
    if (a === undefined) return this.pkg.editPart(name, edits);
    let text = typeof a === "string" ? a : new TextDecoder().decode(a);
    for (const e of [...edits].sort((x, y) => y.start - x.start)) text = text.slice(0, e.start) + e.insert + text.slice(e.end);
    indexXml(text);
    this.added.set(name, text);
  }

  /** The part's whole value now (null: not in the deck). */
  /** An added part's value now, read without waiting (undefined: not an added part). */
  addedValue(name: string): string | Uint8Array | undefined {
    return this.added.get(name);
  }

  async get(name: string): Promise<PartValue> {
    if (!this.has(name)) return null;
    const a = this.added.get(name);
    if (a !== undefined) return a;
    return /\.(xml|rels)$/i.test(name) ? this.pkg.readText(name) : this.pkg.readPart(name);
  }

  /** Set a part's whole value: text or bytes, or null to remove it. */
  async put(name: string, value: PartValue): Promise<void> {
    if (!this.existing.has(name)) {
      if (value === null) this.added.delete(name);
      else this.added.set(name, value);
      return;
    }
    if (value === null) {
      this.removed.add(name);
      return;
    }
    this.removed.delete(name);
    if (typeof value !== "string") throw new Error(`binary write to an existing part ${name}`);
    const cur = await this.pkg.readText(name);
    if (cur === value) return;
    let p = 0;
    while (p < cur.length && p < value.length && cur[p] === value[p]) p++;
    let s = 0;
    while (s < cur.length - p && s < value.length - p && cur[cur.length - 1 - s] === value[value.length - 1 - s]) s++;
    await this.pkg.editPart(name, [{ start: p, end: cur.length - s, insert: value.slice(p, value.length - s) }]);
  }

  /** Existing parts whose text changed (not removed ones). */
  get editedParts(): string[] {
    return this.pkg.editedParts.filter((n) => !this.removed.has(n));
  }
  get addedParts(): string[] {
    return [...this.added.keys()];
  }
  get removedParts(): string[] {
    return [...this.removed];
  }

  async save(): Promise<Uint8Array> {
    const bytes = await this.pkg.save();
    return addRemoveEntries(bytes, [...this.added].map(([name, data]) => ({ name, data })), [...this.removed]);
  }
}
