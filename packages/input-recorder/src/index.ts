/**
 * The input recorder (review 16, finding 1): what the user asked for, recorded outside the editors, before an editor
 * runs it. It never reads an editor's state and no editor writes to it. Three sources:
 *
 * - `wrap(obj)`: the commands the app shell (its ribbon, its keyboard shortcuts, a test driver) sends to an editor, with
 *   their arguments, recorded before the call (a Proxy: the editor class is not changed);
 * - `attachDom(…)` (dom.ts): the keys, text input, IME commits, pastes and pointer clicks the page receives, with the
 *   selection the user made on screen, mapped to document positions by the recorder's own code;
 * - `wrapSession(session)`: the same for the XLSX session, whose results carry the call that made them.
 *
 * The log goes with the editor's declaration as one pseudo edit, `[input]#input-log{<event>,…}` (each event URI-encoded
 * JSON), which the round-trip harness's expected-result oracle reads (roundtrip-harness oracle.ts, L14).
 */
export const INPUT_PART = "[input]";
export const INPUT_ELEMENT = "input-log";

export interface InputEvent {
  /** c: a command call; k: a key down; i: a beforeinput; ime: an IME commit; n: a notice on screen; paste: pasted text. */
  t: string;
  /** Milliseconds since the recorder started. */
  ts: number;
  [field: string]: unknown;
}

const now = () => (typeof performance !== "undefined" ? performance.now() : Date.now());

/** Hex SHA-256 of bytes (Web Crypto, in the browser and in Node). */
export async function sha256(b: Uint8Array): Promise<string> {
  const d = await globalThis.crypto.subtle.digest("SHA-256", b as unknown as ArrayBuffer);
  return [...new Uint8Array(d)].map((x) => x.toString(16).padStart(2, "0")).join("");
}

export class InputRecorder {
  readonly events: InputEvent[] = [];
  private readonly t0 = now();
  /** Where a command call happens (the slide, the shape, the selection on screen), set by attachDom. */
  context: (() => Record<string, unknown>) | null = null;

  push(e: Omit<InputEvent, "ts">): InputEvent {
    const ev = { ...e, ts: Math.round(now() - this.t0) } as InputEvent;
    this.events.push(ev);
    return ev;
  }

  /** The pseudo edit for the declaration, or null when nothing was recorded. */
  edit(events: readonly InputEvent[] = this.events): string | null {
    return events.length ? `${INPUT_PART}#${INPUT_ELEMENT}{${events.map((e) => encodeURIComponent(JSON.stringify(e))).join(",")}}` : null;
  }

  /** Arguments as JSON: bytes become their SHA-256 (filled in when the digest is done) and their length. */
  private args(a: unknown[]): unknown[] {
    return a.map((x) => {
      if (x instanceof Uint8Array || x instanceof ArrayBuffer) {
        const b = x instanceof Uint8Array ? x : new Uint8Array(x);
        const out: { bytes: number; sha?: string } = { bytes: b.length };
        void sha256(b).then((h) => (out.sha = h));
        return out;
      }
      if (typeof x === "function") return "(function)";
      try {
        return JSON.parse(JSON.stringify(x ?? null));
      } catch {
        return String(x);
      }
    });
  }

  /**
   * A Proxy over an editor: every method call not in `reads` is recorded with its arguments before it runs.
   * `extra` adds methods of the proxy's own (the shell's declaredEdits that adds the log).
   */
  wrap<T extends object>(obj: T, reads: ReadonlySet<string>, extra: Record<string, unknown> = {}): T {
    return new Proxy(obj, {
      get: (target, key) => {
        if (typeof key === "string" && key in extra) return extra[key];
        const v = Reflect.get(target, key, target);
        if (typeof v !== "function" || typeof key !== "string") return v;
        if (reads.has(key) || key.startsWith("_")) return v.bind(target);
        return (...a: unknown[]) => {
          this.push({ t: "c", m: key, a: this.args(a), ...(this.context?.() ?? {}) });
          return v.apply(target, a);
        };
      },
    });
  }

  /**
   * XLSX: a session whose edit results carry the call that made them, in `editSet`, as the declaration's pseudo edit
   * (each result is checked as one step, so each carries its own call).
   */
  wrapSession<T extends object>(session: T, reads: ReadonlySet<string>): T {
    return new Proxy(session, {
      get: (target, key) => {
        const v = Reflect.get(target, key, target);
        if (typeof v !== "function" || typeof key !== "string" || reads.has(key)) return typeof v === "function" ? v.bind(target) : v;
        return (...a: unknown[]) => {
          const ev = this.push({ t: "c", m: key, a: this.args(a) });
          const r = v.apply(target, a);
          const tag = (x: unknown) => {
            const res = x as { editSet?: { part: string; element: string; changed?: string[] }[] } | null;
            if (res && Array.isArray(res.editSet)) {
              const changed = [encodeURIComponent(JSON.stringify(ev))];
              return { ...res, editSet: [...res.editSet, { part: INPUT_PART, element: INPUT_ELEMENT, changed }] };
            }
            return x;
          };
          return r instanceof Promise ? r.then(tag) : tag(r);
        };
      },
    });
  }
}

/** XLSX session methods that only read (no step to record). */
export const XLSX_READS = new Set(["contentFor", "fontFlags", "cellFormat", "sheetNames", "findAll", "frozen", "filterRangeOf", "filterValues", "validationAt", "notes", "dispose"]);
/** PPTX editor methods that only read or show. */
export const PPTX_READS = new Set(["declaredEdits", "declaredPartEdits", "declaredParts", "partText", "formatState", "altText", "layouts", "subscribe", "clipData", "save", "show", "destroy", "onSlideChange"]);
/** DOCX editor methods that only read or show. */
export const DOCX_READS = new Set(["addedParts", "caretGeometry", "comments", "declaredEdits", "declaredPartEdits", "editable", "emptyParagraphs", "footnotes", "idle", "linkAtCaret", "measure", "pageElement", "pageWidth", "paraText", "paragraphStyles", "partText", "pictureAtCaret", "revisions", "save", "show", "subscribe", "destroy", "focus", "setShowChanges"]);

export { attachDom, docxLines, docxPlace, type DocxLayoutPara, type DomOptions } from "./dom.js";
