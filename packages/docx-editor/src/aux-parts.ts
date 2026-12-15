/**
 * Parts other than the stories and numbering that the f3 features change or add:
 * word/comments.xml, word/commentsExtended.xml, word/_rels/document.xml.rels,
 * [Content_Types].xml, new media. Each one keeps its original text, current text
 * and the L11 keys of what changed, so undo, the declaration and the save read
 * one record. A part with no original is new: it is declared with --add.
 */
import type { OpcPackage } from "@ooxml-editor/opc-patch";
import { addEntries } from "./package-io.js";

interface Aux {
  /** Root element name, as declared (`w:comments`, `Relationships`, `Types`). */
  root: string;
  /** Original text; null for a part this session adds. */
  orig: string | null;
  cur: string;
  /** Text last written through opc-patch (existing parts only). */
  pkg: string | null;
  keys: string[];
  /** A new binary part (media): its bytes, and no text. */
  bin?: Uint8Array;
}

export type AuxSnapshot = Map<string, { cur: string; keys: string[]; bin?: Uint8Array; root: string; added: boolean }>;

const utf8 = new TextEncoder();

export class AuxParts {
  private readonly parts = new Map<string, Aux>();
  /** Bumped on every change, so an edit can tell whether it changed an aux part. */
  version = 0;
  constructor(private readonly pkg: OpcPackage) {}

  has(name: string): boolean {
    return this.pkg.entries.some((e) => e.name === name) || this.parts.has(name);
  }

  /** Current text of a part (null when the package has no such part). */
  async text(name: string): Promise<string | null> {
    const a = this.parts.get(name);
    if (a) return a.cur;
    return this.pkg.entries.some((e) => e.name === name) ? this.pkg.readText(name) : null;
  }

  /** Set a part's text, recording `keys` (an existing part needs its root's name). */
  async set(name: string, root: string, text: string, keys: string[] = []): Promise<void> {
    let a = this.parts.get(name);
    if (!a) {
      const exists = this.pkg.entries.some((e) => e.name === name);
      const orig = exists ? await this.pkg.readText(name) : null;
      a = { root, orig, cur: orig ?? "", pkg: orig, keys: [] };
      this.parts.set(name, a);
    }
    a.cur = text;
    this.version++;
    for (const k of keys) if (!a.keys.includes(k)) a.keys.push(k);
  }

  /** Add a binary part (an image). */
  addBinary(name: string, data: Uint8Array): void {
    this.parts.set(name, { root: "", orig: null, cur: "", pkg: null, keys: [], bin: data });
    this.version++;
  }

  snapshot(): AuxSnapshot {
    return new Map([...this.parts].map(([n, a]) => [n, { cur: a.cur, keys: [...a.keys], bin: a.bin, root: a.root, added: a.orig === null }]));
  }

  restore(s: AuxSnapshot): void {
    this.version++;
    for (const [n, a] of [...this.parts]) {
      const v = s.get(n);
      if (v) (a.cur = v.cur), (a.keys = [...v.keys]), (a.bin = v.bin);
      else if (a.orig === null) this.parts.delete(n);
      else (a.cur = a.orig), (a.keys = []);
    }
    // A part this session added that an undo took out comes back with a redo (p-docx sweep:
    // a list's new numbering part after undo, redo). Existing parts never leave the map.
    for (const [n, v] of s) if (v.added && !this.parts.has(n)) this.parts.set(n, { root: v.root, orig: null, cur: v.cur, pkg: null, keys: [...v.keys], bin: v.bin });
  }

  /** `part#root{keys}` of every changed existing part. */
  declared(): string[] {
    return [...this.parts].filter(([, a]) => a.orig !== null && a.cur !== a.orig).map(([n, a]) => `${n}#${a.root}${a.keys.length ? `{${a.keys.join(",")}}` : ""}`);
  }

  /** Names of the parts this session adds. */
  added(): string[] {
    return [...this.parts].filter(([, a]) => a.orig === null).map(([n]) => n);
  }

  changed(): string[] {
    return [...this.parts].filter(([, a]) => a.orig === null || a.cur !== a.orig).map(([n]) => n);
  }

  /** Write the changed existing parts through opc-patch (only the range that differs). */
  async write(): Promise<void> {
    for (const [n, a] of this.parts) {
      if (a.orig === null || a.pkg === a.cur) continue;
      const cur = a.pkg!;
      let p = 0;
      while (p < cur.length && p < a.cur.length && cur[p] === a.cur[p]) p++;
      let s = 0;
      while (s < cur.length - p && s < a.cur.length - p && cur[cur.length - 1 - s] === a.cur[a.cur.length - 1 - s]) s++;
      await this.pkg.editPart(n, [{ start: p, end: cur.length - s, insert: a.cur.slice(p, a.cur.length - s) }]);
      a.pkg = a.cur;
    }
  }

  /** The saved package bytes with the added parts appended. */
  async withAdded(bytes: Uint8Array): Promise<Uint8Array> {
    const add = [...this.parts].filter(([, a]) => a.orig === null).map(([name, a]) => ({ name, data: a.bin ?? utf8.encode(a.cur) }));
    return addEntries(bytes, add);
  }
}
