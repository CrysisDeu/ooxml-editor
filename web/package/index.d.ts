export interface OfficeOptions {
  /** Same-origin directory with the contents of assets/. Defaults to /office/. */
  assets?: string | URL;
  file?: string | URL | File | Blob;
  /** Supply the extension for a Blob or a URL without a file name. */
  name?: string;
  mode?: "view" | "edit";
  /** Replaces the default download. The host handles persistence and errors. */
  onSave?: (bytes: Uint8Array, name: string) => void;
}
export declare function mountOffice(container: HTMLElement, options?: OfficeOptions): {
  frame: HTMLIFrameElement;
  destroy(): void;
};
