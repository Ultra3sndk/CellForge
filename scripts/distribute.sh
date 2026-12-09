#!/usr/bin/env bash
#
# Compile → empaquette (Developer ID + Hardened Runtime) → notarise Apple → agrafe → DMG notarisé + latest.json.
# Calqué sur scripts/distribute.sh de SwissNews.
#
# Usage :
#   ./scripts/distribute.sh                   # build 1 par défaut (ou BUILD=N)
#   BUILD=2 ./scripts/distribute.sh
#
set -euo pipefail

ROOT="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
DESKTOP="$ROOT/apps/desktop"
RELEASE_DIR="$DESKTOP/release"
APP="$RELEASE_DIR/mac-universal/CellForge.app"
BUILD_NUM="${BUILD:-1}"
NOTARY_PROFILE="${NOTARY_PROFILE:-SwissNewsNotary}"
GITHUB_SLUG="${GITHUB_SLUG:-Ultra3sndk/CellForge}"

VERSION="$(node -e "console.log(JSON.parse(require('node:fs').readFileSync('$DESKTOP/package.json','utf8')).version)")"
DMG="$RELEASE_DIR/CellForge-${VERSION}-universal.dmg"
ZIP="$RELEASE_DIR/CellForge-${VERSION}-notary.zip"

# ── Identifiants de notarisation ────────────────────────────────────────────
if [ -f "$ROOT/build/notary.env" ]; then
  # shellcheck disable=SC1091
  . "$ROOT/build/notary.env"
elif [ -f "/Volumes/X/work/Apple Dev/SwissNews/build/notary.env" ]; then
  # shellcheck disable=SC1091
  . "/Volumes/X/work/Apple Dev/SwissNews/build/notary.env"
fi

NOTARY_ARGS=()
if [ -n "${NOTARY_KEY:-}" ]; then
  KEY_PATH="${NOTARY_KEY/#\~/$HOME}"
  if [ ! -f "$KEY_PATH" ]; then
    echo "Clé API App Store Connect introuvable : $KEY_PATH"
    exit 1
  fi
  NOTARY_ARGS=(--key "$KEY_PATH" --key-id "${NOTARY_KEY_ID:?NOTARY_KEY_ID manquant}" --issuer "${NOTARY_ISSUER:?NOTARY_ISSUER manquant}")
elif xcrun notarytool history --keychain-profile "$NOTARY_PROFILE" >/dev/null 2>&1; then
  NOTARY_ARGS=(--keychain-profile "$NOTARY_PROFILE")
else
  echo "Aucun identifiant de notarisation trouvé (build/notary.env ou profil $NOTARY_PROFILE)."
  exit 1
fi

# ── Certificat Developer ID (empreinte SHA-1 pour éviter les soucis d'accents codesign) ──
SIGN_HASH="${CELLFORGE_SIGN_HASH:-}"
if [ -z "$SIGN_HASH" ]; then
  SIGN_HASH="$(security find-identity -v -p codesigning 2>/dev/null \
    | sed -n 's/^ *[0-9]*) \([0-9A-F]\{40\}\) .*Developer ID Application.*/\1/p' | head -1)"
fi
if [ -z "$SIGN_HASH" ]; then
  echo "Certificat 'Developer ID Application' introuvable dans le trousseau."
  exit 1
fi
IDENTITY_LABEL="$(security find-identity -v -p codesigning 2>/dev/null \
  | awk -v h="$SIGN_HASH" '$0 ~ h { sub(/^[^"]*"/, ""); sub(/".*$/, ""); print; exit }')"

echo "▸ CellForge v${VERSION} (build ${BUILD_NUM})"
echo "▸ Identité : ${IDENTITY_LABEL} (${SIGN_HASH})"

echo "▸ 1/5  Build Electron universal (macOS arm64 + x64)"
CELLFORGE_BUILD_NUMBER="$BUILD_NUM" pnpm --dir "$ROOT" package:mac

echo "▸ 2/5  Signature Developer ID + Hardened Runtime via @electron/osx-sign"
APP_PATH="$APP" SIGN_HASH="$SIGN_HASH" ENTITLEMENTS="$DESKTOP/build/entitlements.mac.plist" DESKTOP_PKG="$DESKTOP/package.json" node -e "
const { createRequire } = require('node:module');
const r1 = createRequire(process.env.DESKTOP_PKG);
const r2 = createRequire(r1.resolve('electron-builder/package.json'));
const r3 = createRequire(r2.resolve('app-builder-lib/package.json'));
const { signAsync } = r3('@electron/osx-sign');
signAsync({
  app: process.env.APP_PATH,
  identity: process.env.SIGN_HASH,
  platform: 'darwin',
  type: 'distribution',
  preAutoEntitlements: false,
  optionsForFile: () => ({
    entitlements: process.env.ENTITLEMENTS,
    hardenedRuntime: true,
  }),
}).catch((err) => { console.error(err); process.exit(1); });
"
codesign --verify --deep --strict --verbose=2 "$APP"

echo "▸ 3/5  Notarisation Apple de CellForge.app (attente du ticket…)"
rm -f "$ZIP"
ditto -c -k --keepParent "$APP" "$ZIP"
xcrun notarytool submit "$ZIP" "${NOTARY_ARGS[@]}" --wait
rm -f "$ZIP"
xcrun stapler staple "$APP"
xcrun stapler validate "$APP"

echo "▸ 4/5  Fabrication et notarisation du DMG final avec lien Applications"
STAGE="$(mktemp -d /tmp/cellforge-dmg.XXXXXX)"
trap 'rm -rf "$STAGE"' EXIT
ditto "$APP" "$STAGE/CellForge.app"
ln -s /Applications "$STAGE/Applications"
rm -f "$DMG"
hdiutil create -volname "CellForge ${VERSION}" -srcfolder "$STAGE" -ov -format UDZO "$DMG"
codesign --force --sign "$SIGN_HASH" --timestamp "$DMG"
xcrun notarytool submit "$DMG" "${NOTARY_ARGS[@]}" --wait
xcrun stapler staple "$DMG"
xcrun stapler validate "$DMG"

echo "▸ 5/5  Contrôle Gatekeeper (spctl) + empreinte SHA-256 + latest.json"
spctl -a -vvv -t exec "$APP"
spctl -a -vvv -t open --context context:primary-signature "$DMG"

SHA256="$(shasum -a 256 "$DMG" | awk '{print $1}')"
printf '%s  %s\n' "$SHA256" "$(basename "$DMG")" > "$RELEASE_DIR/SHA256SUMS.txt"

cat > "$ROOT/latest.json" <<JSON
{
  "version": "${VERSION}",
  "build": ${BUILD_NUM},
  "url": "https://github.com/${GITHUB_SLUG}/releases/download/v${VERSION}/$(basename "$DMG")",
  "sha256": "${SHA256}"
}
JSON

echo
echo "✓ CellForge v${VERSION} (build ${BUILD_NUM}) signé, notarisé et vérifié !"
echo "  App         : $APP"
echo "  DMG         : $DMG"
echo "  SHA-256     : $SHA256"
echo "  latest.json : $ROOT/latest.json"
