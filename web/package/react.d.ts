import type { CSSProperties, ReactElement } from "react";
import type { OfficeOptions } from "./index.js";

export interface OfficeEditorProps extends OfficeOptions {
  className?: string;
  style?: CSSProperties;
}
/** Editable by default. Keep file stable until switching documents. */
export declare function OfficeEditor(props: OfficeEditorProps): ReactElement;
export declare function OfficeViewer(props: Omit<OfficeEditorProps, "mode" | "onSave">): ReactElement;
