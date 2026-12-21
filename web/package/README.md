# OOXML Editor for Web and Electron

Open a DOCX, XLSX or PPTX file with React or JavaScript. The default import includes the runtime. There is no manual asset copy.

[Try the live editor](https://crysisdeu.github.io/ooxml-editor/) · [Open sample documents](https://crysisdeu.github.io/ooxml-editor/#formats) · [GitHub](https://github.com/CrysisDeu/ooxml-editor)

```sh
npm install @crysisdeu/ooxml-editor@preview
```

```jsx
import { OfficeEditor, OfficeViewer } from "@crysisdeu/ooxml-editor/react";

<OfficeViewer file={file} />
<OfficeEditor file={file} onSave={bytes => drive.write(id, bytes)} />
```

React 18+ is optional. In plain JavaScript, give the container a height and use the browser entry.

```js
import { mountOffice } from "@crysisdeu/ooxml-editor";

const viewer = mountOffice(document.querySelector("#preview"), {
  file: "/files/report.docx",
  mode: "view",
});
// Call viewer.destroy() when you remove the preview.
```

For explicit static hosting only, serve the included assets/ directory from your app and set assets to its same-origin URL.
Use mode "edit" for editing. Pass onSave(bytes, name) to handle the Save / Download action
instead of the default browser download. For Excel it returns the current workbook on Download.
Handle errors and confirmation of durable storage in your app.

Pass a browser File for a local document or send a Uint8Array or ArrayBuffer with a filename
for cloud storage and Electron. Bind writes to a stable file ID and check the server version.
Return a promise from onSave, surface failures with onError and check the saving flag before closing.
See the [drive example](https://github.com/CrysisDeu/ooxml-editor#edit-a-cloud-drive-file-and-save-it-back)
and [Electron shell](https://github.com/CrysisDeu/ooxml-editor/blob/main/web/electron.cjs).

Pass a Blob with name "report.docx" for an
agent response. URLs require fetch access from the viewer origin. Fetch sensitive signed
URLs in your app and pass a Blob to keep credentials out of the iframe address.
Use only trusted documents on your application origin. For untrusted documents isolate the
viewer on a dedicated origin and use a plain iframe without the same-origin callback.

[Source and format limits](https://github.com/CrysisDeu/ooxml-editor)


Rendering is provided by [Yuki Yokotani’s office-open-xml-viewer](https://github.com/yukiyokotani/office-open-xml-viewer) via @silurus/ooxml (MIT). See THIRD-PARTY-NOTICES.md and licenses/ for details.
