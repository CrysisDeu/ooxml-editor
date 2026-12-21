# Deploy the browser build

Run `npm ci && npm run build:web` with Node 24. The output is static.
Copy `apps/demo/dist/` for just the viewer and editor, or use `dist/pages/` for
the playground, samples and the installable `ooxml-editor.tgz` package.

For the CI check, set `OOXML_CHROMIUM` to a Chrome or Chromium executable and run
`npm run test:web`. The test mounts the output at a subpath with no custom routes.
It opens each sample in view and edit modes, checks the responsive homepage
and loads a local file. The normal `npm test` suite remains separate.

## GitHub Pages

Use **Settings → Pages → Source → GitHub Actions**. The Pages workflow tests
pull requests and deploys successful builds on main. Run it manually after
changing Pages settings if the commit already landed. Users can download the
package directly from the site. To change the Pages path, update the canonical
and social URLs, README links and the install command.

The GitHub CLI helper `bash scripts/configure-pages.sh` is for the repository owner.
It creates a Pages site in workflow mode if absent, preserves existing topics,
sets the description, waits for a successful deployment, then sets the homepage.
It stops if an existing site uses a different publishing source. It never pushes code.

## Release an immutable snapshot

After the tests pass on main, use the Actions artifact from that exact revision
or build in a clean checkout. Inspect the contents with `tar -tzf dist/pages/ooxml-editor.tgz`.
For a GitHub preview release from a clean main checkout:

```sh
gh release create v0.1.0-preview.1 dist/pages/ooxml-editor.tgz \
  --repo CrysisDeu/ooxml-editor --target "$(git rev-parse HEAD)" --prerelease \
  --title 'Office viewer and editor for web apps · 0.1.0 preview' \
  --notes 'Self-hosted browser assets and a typed mountOffice helper for DOCX, XLSX and PPTX. See the README for setup and compatibility limits.'
```

This distributes a GitHub asset and does not publish to the npm registry.
Bump the version in web/package/package.json before the next release.
