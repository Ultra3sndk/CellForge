/**
 * Production build.
 *
 * Three steps, in order:
 *
 * 1. `dist/` is cleared, so a stale artifact can never ship.
 * 2. TypeScript compiles the main process and the shared module to `dist/`.
 * 3. esbuild bundles the preload bridge into one self-contained file.
 *
 * The preload needs bundling rather than plain compilation: a sandboxed preload
 * may only require `electron`, so it cannot load a sibling file at run time.
 *
 * Tools are started through the Node binary with their own entry script rather
 * than through a shell, so no argument ever passes through command-line quoting.
 */

import { spawnSync } from 'node:child_process';
import { rmSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { build as esbuild } from 'esbuild';

const appDirectory = fileURLToPath(new URL('..', import.meta.url));

/**
 * Runs one build step and fails the build when it fails.
 *
 * @param relativeEntry Entry script of the tool, relative to the application.
 * @param args Arguments to pass, all literals from this file.
 */
function runTool(relativeEntry, args) {
  const result = spawnSync(process.execPath, [fileURLToPath(new URL(`../${relativeEntry}`, import.meta.url)), ...args], {
    cwd: appDirectory,
    stdio: 'inherit',
    shell: false,
  });
  if (result.status !== 0) {
    console.error(`cellforge: ${relativeEntry} failed with exit code ${String(result.status)}`);
    process.exit(result.status ?? 1);
  }
}

rmSync(fileURLToPath(new URL('../dist', import.meta.url)), { recursive: true, force: true });

runTool('node_modules/typescript/bin/tsc', ['-p', 'tsconfig.main.json']);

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

runTool('node_modules/vite/bin/vite.js', ['build']);
