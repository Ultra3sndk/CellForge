/**
 * Bundles the sandboxed preload bridge into a single CommonJS file.
 *
 * A sandboxed Electron preload may only `require('electron')`, so it cannot
 * load a sibling `../shared/ipc.cjs` emitted by `tsc`. Both `build.mjs` and
 * `dev.mjs` invoke this helper after compiling the main process so development
 * and production produce the exact same preload artifact.
 */

import { fileURLToPath } from 'node:url';

import { build as esbuild } from 'esbuild';

/**
 * Bundles `src/preload/preload.cts` to `dist/preload/preload.cjs`.
 */
export async function bundlePreload() {
  await esbuild({
    entryPoints: [fileURLToPath(new URL('../src/preload/preload.cts', import.meta.url))],
    outfile: fileURLToPath(new URL('../dist/preload/preload.cjs', import.meta.url)),
    bundle: true,
    platform: 'node',
    format: 'cjs',
    target: 'node22',
    external: ['electron'],
    sourcemap: true,
    logLevel: 'info',
  });
}
