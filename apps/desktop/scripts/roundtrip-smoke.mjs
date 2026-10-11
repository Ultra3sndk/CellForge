/**
 * Round-trip smoke test.
 *
 * The unit tests cover the writer and the reader; this covers the path between
 * them, in the application as it really runs: the interface builds a document,
 * the preload bridge hands it to the main process, the main process writes it to
 * disk, reads it back, and the interface checks what came back. Nothing else in
 * this repository exercises the window, the bridge, the disk, and the writer
 * together — and that is the journey every user takes.
 *
 * The run is done twice. The second one asks for a file inside a path that
 * cannot be a directory, and the interface has to report the failure: a check
 * that cannot fail certifies nothing.
 *
 * The application is started without `--smoke-test`, because that flag exits as
 * soon as the interface reports itself ready, before the round trip has finished.
 * With `CELLFORGE_SMOKE_APP`, both runs use the packaged artifact.
 */

import { spawn } from 'node:child_process';
import { existsSync, mkdirSync, rmSync, statSync, writeFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { applicationArguments, applicationExecutable, buildApplication, readLog } from './application.mjs';

const workDirectory = fileURLToPath(new URL('../.cache/roundtrip/', import.meta.url));
const profileDirectory = fileURLToPath(new URL('../.cache/roundtrip-profile', import.meta.url));
const logPath = fileURLToPath(new URL('../.cache/roundtrip.log', import.meta.url));

/** How long each run is given to report the outcome. */
const TIMEOUT_MS = 60_000;

/** How often the log is read while waiting. */
const POLL_MS = 250;

const SUCCESS = 'CELLFORGE_SMOKE_ROUNDTRIP_OK';
const FAILURES = ['CELLFORGE_SMOKE_ROUNDTRIP_LOST', 'CELLFORGE_SMOKE_ROUNDTRIP_FAILED'];

await buildApplication();

rmSync(profileDirectory, { recursive: true, force: true });
rmSync(workDirectory, { recursive: true, force: true });
mkdirSync(profileDirectory, { recursive: true });
mkdirSync(workDirectory, { recursive: true });

/**
 * Runs the application once and waits for one of the markers.
 *
 * @param workbookPath Path the interface is asked to write and read back.
 * @returns The marker that appeared, its log, and whether the file exists.
 */
async function runOnce(workbookPath) {
  rmSync(logPath, { force: true });
  const child = spawn(applicationExecutable(), applicationArguments([`--smoke-roundtrip=${workbookPath}`]), {
    stdio: 'inherit',
    env: {
      ...process.env,
      CELLFORGE_USER_DATA: profileDirectory,
      CELLFORGE_SMOKE_LOG: logPath,
    },
  });

  const markers = [SUCCESS, ...FAILURES];
  const deadline = Date.now() + TIMEOUT_MS;
  let outcome;
  while (outcome === undefined && Date.now() < deadline) {
    const log = readLog(logPath);
    outcome = markers.find((marker) => log.includes(marker));
    if (outcome === undefined) {
      if (child.exitCode !== null) outcome = markers.find((marker) => readLog(logPath).includes(marker));
      else await new Promise((resolve) => setTimeout(resolve, POLL_MS));
    }
  }

  // A written and read-back document is clean, so the application would quit on
  // its own; SIGKILL only makes sure the script does not wait for a window that
  // nobody is going to close. The negative run never writes anything, and may
  // well have a dialog open.
  child.kill('SIGKILL');
  // Signalled is not gone: a launch that still holds this script's pipes makes
  // the caller wait for a process nobody is looking at any more.
  if (child.exitCode === null) await new Promise((resolve) => child.on('exit', resolve));

  return { outcome, log: readLog(logPath).trim(), wrote: existsSync(workbookPath) };
}

/**
 * Reports one expectation and remembers whether anything failed.
 *
 * @param label Property being checked.
 * @param expected Value it should have.
 * @param actual Value observed.
 */
const failures = [];
function check(label, expected, actual) {
  if (actual !== expected) failures.push(`${label}: expected ${expected}, got ${actual}`);
}

const good = `${workDirectory}aller-retour.xlsx`;
const accepted = await runOnce(good);
if (accepted.log !== '') console.log(`--- application log (round trip) ---\n${accepted.log}`);
check('outcome of a valid round trip', SUCCESS, accepted.outcome);
// The markers come from the interface, so the file is checked on disk as well: a
// report of success that left nothing behind would be worse than no test.
check('file written', true, accepted.wrote && statSync(good).size > 0);
if (accepted.wrote) {
  console.log(`cellforge: ${statSync(good).size} bytes written, read back, and checked`);
}

// A path that cannot be a directory, on any platform: the file exists, so
// creating a directory of that name must fail.
const blocker = `${workDirectory}not-a-directory`;
writeFileSync(blocker, 'x');
const refused = await runOnce(`${blocker}/aller-retour.xlsx`);
if (refused.log !== '') console.log(`--- application log (refused round trip) ---\n${refused.log}`);
check('outcome of an impossible round trip', 'CELLFORGE_SMOKE_ROUNDTRIP_FAILED', refused.outcome);

if (failures.length > 0) {
  console.error(`cellforge: round-trip smoke test failed\n  - ${failures.join('\n  - ')}`);
  process.exit(1);
}

console.log('cellforge: round-trip smoke test passed');
// Explicit: the killed child leaves stdio handles behind.
process.exit(0);
