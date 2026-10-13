/**
 * Auto-update channel — prepared, disabled.
 *
 * Private distribution ships unsigned builds, so there is nothing cryptographically
 * trustworthy for an updater to verify. This module documents the activation
 * path without pulling in `electron-updater` or inventing a publish URL.
 *
 * To enable later (outside this repository's secrets):
 * 1. Sign and notarize the installers (see `docs/DISTRIBUTION.md`).
 * 2. Host a generic electron-builder feed and set `CELLFORGE_UPDATE_URL`.
 * 3. Add the `electron-updater` dependency and replace {@link installAutoUpdate}
 *    with a real `autoUpdater` wiring.
 * 4. Launch with `CELLFORGE_AUTO_UPDATE=1`.
 */

/**
 * Installs the update checker when explicitly opted in; otherwise does nothing.
 */
export function installAutoUpdate(): void {
  if (process.env.CELLFORGE_AUTO_UPDATE !== '1') return;
  console.warn(
    'CellForge auto-update is prepared but disabled: unsigned private builds have no verified update feed. See docs/DISTRIBUTION.md.',
  );
}
