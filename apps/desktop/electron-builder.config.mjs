/**
 * electron-builder configuration.
 *
 * Only `dist/` and the manifest are packaged: the renderer is a self-contained
 * bundle, and the main process needs nothing but Electron itself, so no
 * dependency tree has to be shipped with the application.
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
  files: ['dist/**/*', 'package.json'],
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
