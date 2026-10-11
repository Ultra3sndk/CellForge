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
 * Icons and signing identities are intentionally absent. Windows and macOS
 * require a certificate to avoid a SmartScreen or Gatekeeper warning, and that
 * decision belongs to the product owner; without them the installers still build
 * and run, they are simply unsigned.
 */

export default {
  appId: 'com.cellforge.app',
  productName: 'CellForge',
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
  win: {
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
  },
  mac: {
    target: [{ target: 'dmg', arch: ['universal'] }],
    category: 'public.app-category.productivity',
    artifactName: '${productName}-${version}-${arch}.${ext}',
  },
  dmg: {
    title: 'CellForge',
  },
  linux: {
    target: [
      { target: 'AppImage', arch: ['x64'] },
      { target: 'deb', arch: ['x64'] },
    ],
    category: 'Office',
    maintainer: 'CellForge',
    artifactName: '${productName}-${version}-${arch}.${ext}',
  },
};
