/**
 * Startup smoke test.
 *
 * Builds the application, then launches the packaged entry point in Electron
 * with `--smoke-test`, which exits once the user interface reports itself ready.
 * Continuous integration runs this on every platform: it is the check that the
 * shell, the preload bridge, and the grid actually load outside the development
 * server.
 *
 * Windows Electron binaries write nothing to a parent console, so the launch
 * stages are collected in a log file and printed once the process is gone.
 */

import { spawn } from 'node:child_process';
import { mkdirSync, readFileSync, rmSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import electronPath from 'electron';

const appDirectory = fileURLToPath(new URL('..', import.meta.url));
const profileDirectory = fileURLToPath(new URL('../.cache/smoke-profile', import.meta.url));
const logPath = fileURLToPath(new URL('../.cache/smoke.log', import.meta.url));

/** Prints whatever the application managed to record before exiting. */
function printLog() {
  try {
    const content = readFileSync(logPath, 'utf8').trimEnd();
    if (content !== '') console.log(`--- application log ---\n${content}`);
  } catch {
    console.error('cellforge: the application recorded no startup stage at all');
  }
}

const built = spawn(process.execPath, [fileURLToPath(new URL('./build.mjs', import.meta.url))], {
  cwd: appDirectory,
  stdio: 'inherit',
});
const buildStatus = await new Promise((resolve) => built.on('exit', resolve));
if (buildStatus !== 0) process.exit(buildStatus ?? 1);

mkdirSync(profileDirectory, { recursive: true });
rmSync(logPath, { force: true });

const child = spawn(electronPath, [appDirectory, '--smoke-test'], {
  stdio: 'inherit',
  env: {
    ...process.env,
    CELLFORGE_USER_DATA: profileDirectory,
    CELLFORGE_SMOKE_LOG: logPath,
  },
});

child.on('exit', (code) => {
  printLog();
  if (code === 0) console.log('cellforge: smoke test passed');
  else console.error(`cellforge: smoke test failed with exit code ${String(code)}`);
  process.exit(code ?? 1);
});
