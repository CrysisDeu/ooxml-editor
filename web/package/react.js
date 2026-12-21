"use client";
import { createElement, useEffect, useRef } from "react";
import { mountOffice } from "./index.js";

/** Callback identity changes must not remount an in-progress edit. */
export function OfficeEditor({
  file, name, assets, mode = "edit", onSave, onError, className, style,
}) {
  const container = useRef(null);
  const callbacks = useRef({ onSave, onError });
  useEffect(() => { callbacks.current = { onSave, onError }; });
  const handlesSave = typeof onSave === "function";
  useEffect(() => {
    const report = error => {
      if (callbacks.current.onError) callbacks.current.onError(error);
      else console.error("Office editor", error);
    };
    let editor;
    try {
      editor = mountOffice(container.current, {
        file, name, mode, assets,
        onSave: handlesSave ? (bytes, filename) => callbacks.current.onSave?.(bytes, filename) : undefined,
        onError: report,
      });
    } catch (error) {
      report(error);
    }
    return () => editor?.destroy();
  }, [file, name, mode, assets, handlesSave]);
  return createElement("div", { ref: container, className, style: { height: "75vh", ...style } });
}

export function OfficeViewer(props) {
  return createElement(OfficeEditor, { ...props, mode: "view", onSave: undefined });
}
