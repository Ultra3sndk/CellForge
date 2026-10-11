/**
 * Which application the smoke checks launch.
 *
 * Every smoke check runs the same way: build the sources, start Electron on the
 * application directory, read the markers the interface writes to a log, and end
 * the launch. That is the right shape for a check of the sources and the wrong
 * shape for a check of what is shipped — the artifact is a different binary, and
 * a harness that rebuilds before every run cannot say anything about it.
 *
 * So the launch goes through here. `CELLFORGE_SMOKE_APP` names a packaged
 * executable; when it is set, the build is skipped and that binary is launched
 * instead. When it is set and does not exist, the check **fails** rather than
 * falling back to the sources: a packaged run that silently tested the sources
 * would be the most expensive kind of green, because it would be cited as proof
 * that the artifact works.
 */

import { spawn } from 'node:child_process';
import { readFileSync, statSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import electronPath from 'electron';

/** The application's directory, from this module's location. */
export const appDirectory = fileURLToPath(new URL('..', import.meta.url));

/** Packaged executable named by the environment, when a check runs against one. */
export const packagedExecutable = process.env.CELLFORGE_SMOKE_APP;

/** Whether the checks are aimed at a package rather than at the sources. */
export const againstPackage = packagedExecutable !== undefined && packagedExecutable !== '';

/**
 * Builds the sources, unless a packaged executable is being checked.
 */
export async function buildApplication() {
  if (againstPackage) {
    if (!isFile(packagedExecutable)) {
      console.error(`cellforge: the packaged application named by CELLFORGE_SMOKE_APP is not a file: ${packagedExecutable}`);
      process.exit(1);
    }
    console.log(`cellforge: checking the packaged application ${packagedExecutable}`);
    return;
  }

  const built = spawn(process.execPath, [fileURLToPath(new URL('./build.mjs', import.meta.url))], {
    cwd: appDirectory,
    stdio: 'inherit',
  });
  const status = await new Promise((resolve) => built.on('exit', resolve));
  if (status !== 0) process.exit(status ?? 1);
}

/**
 * The executable a check must launch.
 *
 * @returns The packaged binary when one was named, Electron otherwise.
 */
export function applicationExecutable() {
  return againstPackage ? packagedExecutable : electronPath;
}

/**
 * The arguments a check must pass to that executable.
 *
 * Electron is given the application directory — the packaged binary carries its
 * own — and everything else is the check's own flags.
 *
 * @param args Flags for this check.
 * @returns The full argument list.
 */
export function applicationArguments(args) {
  return againstPackage ? args : [appDirectory, ...args];
}

/**
 * Reads a launch's log, tolerating its absence.
 *
 * @param logPath Log file to read.
 * @returns The log content, or an empty string.
 */
export function readLog(logPath) {
  try {
    return readFileSync(logPath, 'utf8');
  } catch {
    return '';
  }
}

/**
 * Reports whether a path is an existing regular file.
 *
 * @param where Path to test.
 * @returns True when it exists and is a file.
 */
function isFile(where) {
  try {
    return statSync(where).isFile();
  } catch {
    return false;
  }
}
