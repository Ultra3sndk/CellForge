/**
 * Globals the renderer relies on.
 *
 * `window.cellforge` is installed by the preload bridge; `import.meta.env` is
 * provided by the bundler, and `__CELLFORGE_VERSION__` by the bundler's `define`,
 * from the manifest the installer is built with — so that the version the
 * interface states is the version of the package it came in, rather than a second
 * place to remember to change.
 */

import type { CellForgeBridge } from '../shared/ipc.cjs';

declare global {
  interface Window {
    /** Operations exposed by the preload bridge; absent outside Electron. */
    readonly cellforge?: CellForgeBridge;
  }

  /** Application version, replaced by the bundler at build time. */
  const __CELLFORGE_VERSION__: string;
}

export {};
