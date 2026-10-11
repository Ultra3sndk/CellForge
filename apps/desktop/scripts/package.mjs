/**
 * Packaging.
 *
 * Builds the application and hands it to electron-builder for one platform at a
 * time. Each platform must be packaged on its own operating system: signing and
 * notarization are host-specific, and a cross-built macOS image cannot be signed.
 */

import { spawn, spawnSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';

const appDirectory = fileURLToPath(new URL('..', import.meta.url));
const platform = process.argv[2];

/** electron-builder target flags, keyed by the platform argument. */
const TARGETS = {
  win: ['--win', '--x64'],
  mac: ['--mac', '--universal'],
  linux: ['--linux', '--x64'],
};

if (platform === undefined || !(platform in TARGETS)) {
  console.error(`Usage: node scripts/package.mjs <${Object.keys(TARGETS).join('|')}>`);
  process.exit(2);
}

const built = spawnSync('pnpm', ['run', 'build'], { cwd: appDirectory, stdio: 'inherit', shell: true });
if (built.status !== 0) process.exit(built.status ?? 1);

const child = spawn(
  'pnpm',
  ['exec', 'electron-builder', '--config', 'electron-builder.config.mjs', ...TARGETS[platform]],
  { cwd: appDirectory, stdio: 'inherit', shell: true },
);
child.on('exit', (code) => process.exit(code ?? 1));
