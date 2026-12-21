export interface OfficeOptions {
  /** Optional same-origin static directory. Omit to load the bundled runtime automatically. */
  assets?: string | URL;
  file?: string | URL | File | Blob | ArrayBuffer | Uint8Array;
  /** Supply the extension for a Blob or a URL without a file name. */
  name?: string;
  mode?: "view" | "edit";
  /** Replaces the default download. The host handles persistence and errors. */
  onSave?: (bytes: Uint8Array, name: string) => void | Promise<void>;
  /** Called for rejected saves and attempts to save during an in-flight write. */
  onError?: (error: unknown) => void;
}
export declare function mountOffice(container: HTMLElement, options?: OfficeOptions): {
  frame: HTMLIFrameElement;
  readonly saving: boolean;
  destroy(): void;
};
