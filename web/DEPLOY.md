# Deploy the browser build

Run `npm ci && npm run build:web` with Node 24. The output is static.
Copy `apps/demo/dist/` for just the viewer and editor, or use `dist/pages/` for
the playground, samples and the installable `ooxml-editor.tgz` package.

For the CI check, set `OOXML_CHROMIUM` to a Chrome or Chromium executable and run
`npm run test:web`. The test mounts the output at a subpath with no custom routes.
It opens each sample in view and edit modes, checks the responsive homepage
and loads a local file. It also saves a presentation to the demo drive and verifies that the extra slide survives reopening. CI repeats that save test in Electron with bundled files. The normal `npm test` suite remains separate.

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

## Versioned installs

The second preview is published only on a push to main whose commit message
contains `[release v0.1.0-preview.2]`. The release job checks the package version
and uses the same tarball that passed the build. It never overwrites an existing release.
For future releases, update the version, workflow marker and install URLs together.
The Pages download tracks main. Neither workflow publishes to the npm registry.
