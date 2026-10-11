/**
 * Globals the renderer relies on.
 *
 * `window.cellforge` is installed by the preload bridge; `import.meta.env` is
 * provided by the bundler.
 */

import type { CellForgeBridge } from '../shared/ipc.cjs';

declare global {
  interface Window {
    /** Operations exposed by the preload bridge; absent outside Electron. */
    readonly cellforge?: CellForgeBridge;
  }
}

export {};
