# Deploy the browser build

Run `npm ci && npm run build:web` with Node 24. The output is static.
Copy `apps/demo/dist/` for just the viewer and editor, or use `dist/pages/` for
the playground, samples and the installable `ooxml-editor.tgz` package.

For the CI check, set `OOXML_CHROMIUM` to a Chrome or Chromium executable and run
`npm run test:web`. The test mounts the output at a subpath with no custom routes.
It opens each sample in view and edit modes, checks the responsive homepage
and loads a local file. It also saves a presentation to the demo drive and verifies that the extra slide survives reopening. CI repeats that save test in Electron with bundled files. PRs and Pages builds run unit and story tests. Tag pushes and manual release rehearsals also run the full `npm test` suite, including randomized edit sequences, in parallel.

## GitHub Pages

Use **Settings → Pages → Source → GitHub Actions**. Pull requests run the shared build and a publish dry run. The Pages workflow deploys successful builds on main. Run it manually after
changing Pages settings if the commit already landed. Users can download the
package directly from the site. To change the Pages path, update the canonical
and social URLs, and README links.

The GitHub CLI helper `bash scripts/configure-pages.sh` is for the repository owner.
It creates a Pages site in workflow mode if absent, preserves existing topics,
sets the description, waits for a successful deployment, then sets the homepage.
It stops if an existing site uses a different publishing source. It never pushes code.

## Publish the browser SDK

Use [npm trusted publishing](https://docs.npmjs.com/trusted-publishers/) for
`@crysisdeu/ooxml-editor`. In the package settings, add GitHub Actions with
owner `CrysisDeu`, repository `ooxml-editor`, workflow filename `release.yml`
and an empty environment. Allow direct `npm publish`. No npm token or separate
dist-tag permission is needed. Set this up shortly before the first release.
npm currently expires a new binding without a successful publish within two days.

To rehearse, run **Actions → Test and release → Run workflow** with a version
tag. Manual runs and pull requests cannot publish. Main builds update Pages.
Only a pushed release tag on a commit reachable from main publishes the SDK.
Restrict creation, updates and deletion of `v*` tags to release maintainers in
GitHub repository rulesets.

After the changes are on main, choose an unused version. For example,

```sh
git fetch origin main
git tag v0.1.0-preview.3 origin/main
git push origin refs/tags/v0.1.0-preview.3
```

- `vX.Y.Z-preview.N` publishes to npm `preview` and creates a GitHub prerelease.
- `vX.Y.Z` publishes to npm `latest` and creates a stable GitHub Release.

The tag sets the version in the generated package. No source version edit is
needed. The build runs unit, Vite, Chrome and Electron tests. After npm accepts
the tested archive, CI waits for public availability, verifies the SHA-512
integrity and imports both SDK entry points in a clean project. It then attaches
the same archive to the GitHub Release with generated notes.

If npm scanning takes longer than the verification window, check the package
on npm and rerun failed jobs after it becomes available. An existing version
with different bytes fails the release. Use a new tag for changed content.
