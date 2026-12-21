#!/usr/bin/env bash
# Run as the owner after merging the Pages workflow.
set -euo pipefail
repo=CrysisDeu/ooxml-editor
site=https://crysisdeu.github.io/ooxml-editor/
description='Office viewer and editor for web and Electron apps. Open Word (DOCX), Excel (XLSX) and PowerPoint (PPTX) from your storage, edit locally and save back through your own API. No document server required.'
topics=(ooxml office-viewer office-editor document-viewer document-editor docx docx-viewer docx-editor xlsx xlsx-viewer xlsx-editor pptx pptx-viewer pptx-editor typescript webassembly electron cloud-storage file-manager ai-agents)
[[ "$(gh api "repos/$repo" --jq .permissions.admin)" == true ]] || { echo 'Repository admin access required.' >&2; exit 1; }
gh api "repos/$repo/contents/.github/workflows/pages.yml?ref=main" --silent
if [[ "$(gh api "repos/$repo" --jq .has_pages)" == false ]]; then
  gh api --method POST "repos/$repo/pages" -f build_type=workflow --silent
elif [[ "$(gh api "repos/$repo/pages" --jq .build_type)" != workflow ]]; then
  echo 'Existing Pages site uses another publishing source. Check Settings → Pages.' >&2
  exit 1
fi
args=()
for topic in "${topics[@]}"; do args+=(--add-topic "$topic"); done
gh repo edit "$repo" --description "$description" "${args[@]}"
sha=$(gh api "repos/$repo/commits/main" --jq .sha)
gh workflow run pages.yml -R "$repo" --ref main
for i in {1..30}; do
  id=$(gh run list -R "$repo" --workflow pages.yml --event workflow_dispatch --commit "$sha" --limit 1 --json databaseId --jq '.[0].databaseId // empty')
  if [[ -n "$id" ]]; then break; fi
  sleep 3
done
[[ -n "$id" ]] || { echo 'Check the Pages workflow in GitHub Actions.' >&2; exit 1; }
gh run watch "$id" -R "$repo" --exit-status
curl --fail --silent --show-error --retry 3 --output /dev/null "$site"
gh repo edit "$repo" --homepage "$site"
echo "$site"
