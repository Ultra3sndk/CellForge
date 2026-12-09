#!/usr/bin/env bash
#
# Pousse le code source + latest.json + tag v<VERSION> sur GitHub (remote `github`)
# et publie le DMG signé/notarisé dans GitHub Releases (si `gh` est disponible).
#
set -euo pipefail

ROOT="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
DESKTOP="$ROOT/apps/desktop"
VERSION="$(node -e "console.log(JSON.parse(require('node:fs').readFileSync('$DESKTOP/package.json','utf8')).version)")"
DMG="$DESKTOP/release/CellForge-${VERSION}-universal.dmg"
TAG="v${VERSION}"
REMOTE="${GITHUB_REMOTE:-github}"
GITHUB_SLUG="${GITHUB_SLUG:-Ultra3sndk/CellForge}"

if [ ! -f "$DMG" ]; then
  echo "DMG absent : lance d'abord ./scripts/distribute.sh"
  exit 1
fi
if ! git -C "$ROOT" remote get-url "$REMOTE" >/dev/null 2>&1; then
  echo "Remote '$REMOTE' absent. Ajoute-le : git remote add $REMOTE git@github.com:${GITHUB_SLUG}.git"
  exit 1
fi

echo "▸ Push branche master + tag ${TAG} vers ${REMOTE} (${GITHUB_SLUG})"
git -C "$ROOT" tag -f "$TAG"
git -C "$ROOT" push "$REMOTE" master --tags

export PATH="$HOME/.local/bin:$PATH"

if command -v gh >/dev/null 2>&1; then
  echo "▸ Upload Release GitHub ${TAG} ($(basename "$DMG"))"
  if gh release view "$TAG" --repo "$GITHUB_SLUG" >/dev/null 2>&1; then
    gh release upload "$TAG" "$DMG" "$DESKTOP/release/SHA256SUMS.txt" \
      --repo "$GITHUB_SLUG" \
      --clobber
  else
    gh release create "$TAG" "$DMG" "$DESKTOP/release/SHA256SUMS.txt" \
      --repo "$GITHUB_SLUG" \
      --title "CellForge ${VERSION}" \
      --notes "CellForge ${VERSION} — signé Developer ID et notarisé Apple (macOS Universal)." \
      --verify-tag \
      --latest
  fi
  echo "✓ Publié sur https://github.com/${GITHUB_SLUG}/releases/tag/${TAG}"
else
  echo
  echo "✓ Code, tag ${TAG} et latest.json poussés sur GitHub."
  echo "▸ Ouvre https://github.com/${GITHUB_SLUG}/releases/new?tag=${TAG}"
  echo "  et glisse-dépose : $DMG"
fi
