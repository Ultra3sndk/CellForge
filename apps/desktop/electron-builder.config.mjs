/**
 * electron-builder configuration.
 *
 * Only `dist/` and the manifest are packaged. The renderer is a self-contained
 * bundle and the main process needs nothing but Electron itself, so the
 * application has no runtime dependency: every package it is built from is a
 * build input, which is why they are declared under `devDependencies` and why
 * nothing from `node_modules` is shipped.
 *
 * Source maps are built and kept out of the package: they are what a crash report
 * is read with, and they carry the original sources, which do not belong in what
 * a user installs. `scripts/package.mjs` audits the archive after building and
 * fails when either slips back in.
 *
 * The icon is `build/icon.png` (1024×1024, with transparency) and the `.icns`
 * built from it; electron-builder derives the Windows `.ico`.
 *
 * Signing and notarisation are a deliberate no: no Apple identity, no Authenticode
 * certificate, and no secrets are invented here. The prepared fields below stay
 * disabled so the threat model (private distribution, Gatekeeper/SmartScreen
 * warnings) remains explicit — see `docs/DISTRIBUTION.md`.
 *
 * Auto-update is likewise prepared and disabled: there is no publish feed and no
 * `electron-updater` dependency until signed builds exist.
 */

/** Set to a non-empty string (and provide real credentials outside the repo) to enable signing. */
const codeSignIdentity = process.env.CELLFORGE_CSC_NAME ?? null;

/** Set when a signed update feed exists; left null so electron-builder never publishes. */
const updatePublishUrl = process.env.CELLFORGE_UPDATE_URL ?? null;

/** Monotonic macOS CFBundleVersion build number stamped during distribution. */
const buildNumber = process.env.CELLFORGE_BUILD_NUMBER ?? '1';

export default {
  appId: 'com.cellforge.app',
  productName: 'CellForge',
  buildVersion: buildNumber,
  copyright: `Copyright © ${new Date().getFullYear()} CellForge`,
  directories: {
    output: 'release',
    buildResources: 'build',
  },
  // `node_modules` is excluded rather than merely not declared: electron-builder
  // ships it by default, whatever `dependencies` says, and an application built
  // from bundles needs none of it.
  files: ['dist/**/*', '!dist/**/*.map', '!node_modules/**/*', 'package.json'],
  asar: true,
  // Unsigned by decision. Flip only with a real certificate via CELLFORGE_CSC_NAME.
  forceCodeSigning: false,
  // No update feed until distribution is signed and a URL is provided.
  publish: updatePublishUrl === null ? null : [{ provider: 'generic', url: updatePublishUrl }],
  win: {
    icon: 'build/icon.png',
    // Authenticode: leave unset / unsigned unless CSC_* env vars are provided outside the repo.
    target: [
      { target: 'nsis', arch: ['x64'] },
      { target: 'portable', arch: ['x64'] },
    ],
    artifactName: '${productName}-${version}-${arch}.${ext}',
  },
  nsis: {
    oneClick: false,
    perMachine: false,
    allowToChangeInstallationDirectory: true,
    createDesktopShortcut: true,
    shortcutName: 'CellForge',
    artifactName: '${productName}-${version}-${arch}-Setup.${ext}',
  },
  portable: {
    artifactName: '${productName}-${version}-${arch}-Portable.${ext}',
  },
  mac: {
    icon: 'build/icon.icns',
    // CellForge ships zero native addons, so x64 and arm64 `app.asar` archives
    // are byte-for-byte identical. Disabling `mergeASARs` avoids `@electron/universal`
    // repacking the archive through `@electron/asar` (which can emit an empty asar).
    mergeASARs: false,
    // `null` forces an unsigned app; a future Apple identity goes through CELLFORGE_CSC_NAME.
    identity: codeSignIdentity,
    hardenedRuntime: codeSignIdentity !== null,
    entitlements: codeSignIdentity !== null ? 'build/entitlements.mac.plist' : undefined,
    entitlementsInherit: codeSignIdentity !== null ? 'build/entitlements.mac.plist' : undefined,
    gatekeeperAssess: false,
    // Notarisation stays off until an Apple identity and app-specific password exist outside git.
    notarize: false,
    target: [{ target: 'dmg', arch: ['universal'] }],
    category: 'public.app-category.productivity',
    artifactName: '${productName}-${version}-${arch}.${ext}',
  },
  dmg: {
    title: 'CellForge',
  },
  linux: {
    icon: 'build/icon.png',
    target: [
      { target: 'AppImage', arch: ['x64'] },
      { target: 'deb', arch: ['x64'] },
    ],
    category: 'Office',
    maintainer: 'CellForge',
    artifactName: '${productName}-${version}-${arch}.${ext}',
  },
};
