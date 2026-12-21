# Office viewer and editor for the browser

Install the .tgz with npm, then copy the entire assets directory into your static public folder.
Serve the files over HTTP(S) with JavaScript MIME types for .js and .mjs, and application/wasm for .wasm.
The app runs locally in an iframe on your origin. No Office installation, Python, or conversion service is required.

```sh
mkdir -p public/office
cp -R node_modules/@crysisdeu/ooxml-editor/assets/. public/office/
```

```js
import { mountOffice } from "@crysisdeu/ooxml-editor";

const viewer = mountOffice(document.querySelector("#preview"), {
  file: "/files/report.docx",
  mode: "view",
});
// Call viewer.destroy() when you remove the preview.
```

Set a height on the container, for example 75vh. Set assets to your own base path if needed.
Use mode "edit" for editing. Pass onSave(bytes, name) to handle the Save / Download action
instead of the default browser download. For Excel it returns the current workbook on Download.
Handle errors and confirmation of durable storage in your app.

Pass a browser File for a local document. Pass a Blob with name "report.docx" for an
agent response. URLs require fetch access from the viewer origin. Fetch sensitive signed
URLs in your app and pass a Blob to keep credentials out of the iframe address.
Use only trusted documents on your application origin. For untrusted documents isolate the
viewer on a dedicated origin and use a plain iframe without the same-origin callback.

[Source and format limits](https://github.com/CrysisDeu/ooxml-editor)
