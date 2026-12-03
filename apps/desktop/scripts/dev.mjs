/**
 * Development launcher.
 *
 * Compiles the shell, starts the Vite development server, and launches Electron
 * pointed at that server. Closing the window closes the server, so a development
 * session leaves nothing running behind it.
 */

import { spawn, spawnSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';

import electronPath from 'electron';
import { createServer } from 'vite';

import { bundlePreload } from './bundle-preload.mjs';

const appDirectory = fileURLToPath(new URL('..', import.meta.url));

const compiled = spawnSync('pnpm', ['exec', 'tsc', '-p', 'tsconfig.main.json'], {
  cwd: appDirectory,
  stdio: 'inherit',
  shell: true,
});
if (compiled.status !== 0) process.exit(compiled.status ?? 1);

// `tsc` emits an unbundled `dist/preload/preload.cjs` that requires sibling
// modules; Electron's sandboxed preload refuses that, so bundle it right after.
await bundlePreload();

const server = await createServer({ configFile: `${appDirectory}/vite.config.ts` });
await server.listen();

const url = server.resolvedUrls?.local[0];
if (url === undefined) {
  await server.close();
  throw new Error('The development server did not report a local address');
}
console.log(`cellforge: renderer served at ${url}`);

const child = spawn(electronPath, [appDirectory, ...process.argv.slice(2)], {
  stdio: 'inherit',
  env: { ...process.env, CELLFORGE_RENDERER_URL: url },
});

/** Stops the development server once Electron is gone. */
async function shutdown() {
  await server.close();
  process.exit(0);
}

child.on('exit', () => void shutdown());
process.on('SIGINT', () => {
  child.kill();
  void shutdown();
});
