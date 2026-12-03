/**
 * Startup smoke test.
 *
 * Builds the application, then launches the packaged entry point in Electron
 * with `--smoke-test`, which exits once the user interface reports itself ready.
 * Continuous integration runs this on every platform: it is the check that the
 * shell, the preload bridge, and the grid actually load outside the development
 * server.
 *
 * With `CELLFORGE_SMOKE_APP` naming a packaged executable, the same check runs
 * against the artifact instead of the sources, and nothing is rebuilt — see
 * `application.mjs`.
 *
 * Windows Electron binaries write nothing to a parent console, so the launch
 * stages are collected in a log file and printed once the process is gone.
 */

import { spawn } from 'node:child_process';
import { mkdirSync, readFileSync, rmSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { applicationArguments, applicationExecutable, buildApplication } from './application.mjs';

const profileDirectory = fileURLToPath(new URL('../.cache/smoke-profile', import.meta.url));
const logPath = fileURLToPath(new URL('../.cache/smoke.log', import.meta.url));

/** Parent-side safety timeout in case Electron hangs before arming its own timer. */
const TIMEOUT_MS = 90_000;

/** Prints whatever the application managed to record before exiting. */
function printLog() {
  try {
    const content = readFileSync(logPath, 'utf8').trimEnd();
    if (content !== '') console.log(`--- application log ---\n${content}`);
  } catch {
    console.error('cellforge: the application recorded no startup stage at all');
  }
}

await buildApplication();

rmSync(profileDirectory, { recursive: true, force: true });
mkdirSync(profileDirectory, { recursive: true });
rmSync(logPath, { force: true });

const child = spawn(applicationExecutable(), applicationArguments(['--smoke-test']), {
  stdio: 'inherit',
  env: {
    ...process.env,
    CELLFORGE_USER_DATA: profileDirectory,
    CELLFORGE_SMOKE_LOG: logPath,
  },
});

let timedOut = false;
const watchdog = setTimeout(() => {
  timedOut = true;
  console.error(`cellforge: smoke test timed out after ${String(TIMEOUT_MS / 1000)} s`);
  child.kill('SIGKILL');
}, TIMEOUT_MS);

child.on('error', (error) => {
  clearTimeout(watchdog);
  console.error(`cellforge: failed to launch smoke test: ${error.message}`);
  process.exit(1);
});

child.on('exit', (code) => {
  clearTimeout(watchdog);
  printLog();
  if (!timedOut && code === 0) console.log('cellforge: smoke test passed');
  else if (!timedOut) console.error(`cellforge: smoke test failed with exit code ${String(code)}`);
  process.exit(!timedOut && code === 0 ? 0 : 1);
});
