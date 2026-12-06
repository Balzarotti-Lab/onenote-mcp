#!/usr/bin/env bash
# Cloud side: test + cross-build the win-x64 exe, publish it as the rolling prerelease `qa-latest`,
# then (optionally) wait for the desktop PC to post its live-QA report into the release notes.
# Needs: dotnet 8 SDK, zip, gh (authenticated). Run from the repo root on a COMMITTED, PUSHED tree.
#   scripts/publish-build.sh [--wait]
set -euo pipefail
cd "$(dirname "$0")/.."
export EnableWindowsTargeting=true DOTNET_CLI_TELEMETRY_OPTOUT=1
REPO=${REPO:-Balzarotti-Lab/onenote-mcp}; TAG=qa-latest
[ -z "$(git status --porcelain -- src)" ] || { echo "uncommitted changes under src/: commit first (hash must match code)"; exit 1; }
SHA=$(git rev-parse --short=7 HEAD); FULL=$(git rev-parse HEAD)
git branch -r --contains "$FULL" | grep -q . || { echo "HEAD $SHA is not pushed; push first"; exit 1; }

dotnet test OneNoteMcp.sln --filter "FullyQualifiedName~ImageProcessing|FullyQualifiedName~HierarchyParser|FullyQualifiedName~ServerScaffold|FullyQualifiedName~ServerInstructions|FullyQualifiedName~ServerInitialize|FullyQualifiedName~ImageHandle|FullyQualifiedName~RenderTools|FullyQualifiedName~CompactPageParser"
rm -rf src/OneNoteMcp/obj/Release src/OneNoteMcp/bin/Release out
dotnet publish src/OneNoteMcp/OneNoteMcp.csproj -c Release -r win-x64 --self-contained true -o out/onenote-mcp
ZIP="out/OneNoteMcp-$SHA-win-x64.zip"
(cd out/onenote-mcp && zip -qr "../../$ZIP" .)

gh release delete "$TAG" --repo "$REPO" --cleanup-tag --yes 2>/dev/null || true
gh release create "$TAG" "$ZIP" --repo "$REPO" --prerelease --target "$FULL" \
  --title "QA build $SHA" --notes "sha: $SHA
status: built, awaiting desktop QA"
echo "published $TAG ($SHA)"

if [ "${1:-}" = "--wait" ]; then
  for _ in $(seq 1 90); do   # up to 15 min
    body=$(gh api "repos/$REPO/releases/tags/$TAG" --jq .body)
    if grep -q '^status: tested' <<<"$body"; then echo "$body"; exit 0; fi
    sleep 10
  done
  echo "timed out waiting for desktop QA report"; exit 2
fi
