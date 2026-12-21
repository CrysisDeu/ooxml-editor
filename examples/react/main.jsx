import React, { StrictMode, useState } from "react";
import { createRoot } from "react-dom/client";
import { OfficeEditor, OfficeViewer } from "@crysisdeu/ooxml-editor/react";

function App() {
  const [file, setFile] = useState(null);
  const [saved, setSaved] = useState(null);
  const [error, setError] = useState("");
  const [preview, setPreview] = useState(false);
  const onError = e => setError(e.message);
  return <>
    <header>
      <strong>Office files in React</strong>
      <input aria-label="Choose document" type="file" accept=".docx,.xlsx,.pptx" onChange={e => {
        setFile(e.target.files[0]);
        setSaved(null);
        setError("");
      }} />
      <label><input style={{width:"auto"}} type="checkbox" checked={preview}
        disabled={!!file} onChange={e => setPreview(e.target.checked)} /> View only</label>
      {saved && <button onClick={() => { setFile(saved); setSaved(null); }}>Reopen saved copy</button>}
      <output>{error || (saved ? "Saved in this tab" : file?.name)}</output>
    </header>
    <main>
      {!file ? <p>Choose a Word, Excel or PowerPoint file. Nothing is uploaded.</p>
        : preview ? <OfficeViewer file={file} onError={onError} />
        : <OfficeEditor file={file} onError={onError}
            onSave={bytes => setSaved(new File([bytes], file.name))} />}
    </main>
  </>;
}
createRoot(document.getElementById("root")).render(<StrictMode><App /></StrictMode>);
