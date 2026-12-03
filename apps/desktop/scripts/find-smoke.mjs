/**
 * Search smoke test.
 *
 * The search itself is a pure function with its own tests, and those tests can
 * be completely right while the feature does nothing: a match the grid never
 * selects is a message, not a result. So this checks the half that needs a real
 * grid — the search is driven through the same handle the shell uses, and after
 * every step the *active cell* has to be the match.
 *
 * The sequence is fixed, because the interesting part is the order: forward,
 * forward, then the wrap back to the first match, then on again. A search that
 * forgets where it was fails on the second step; one that never wraps fails on
 * the third. With `CELLFORGE_SMOKE_APP`, it runs against the packaged artifact.
 */

import { spawn } from 'node:child_process';
import { rmSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { applicationArguments, applicationExecutable, buildApplication, readLog } from './application.mjs';

const logPath = fileURLToPath(new URL('../.cache/find.log', import.meta.url));
const profileDirectory = fileURLToPath(new URL('../.cache/find-profile', import.meta.url));

/** How long the launch is given to report what it found. */
const TIMEOUT_MS = 30_000;

/** How often the log is read while waiting. */
const POLL_MS = 250;

/** What the interface must report, in this order, for the run to pass. */
const EXPECTED = 'C3, D3, C3*, D3';

await buildApplication();

rmSync(profileDirectory, { recursive: true, force: true });
rmSync(logPath, { force: true });

const child = spawn(applicationExecutable(), applicationArguments(['--smoke-find']), {
  stdio: 'inherit',
  env: {
    ...process.env,
    CELLFORGE_USER_DATA: profileDirectory,
    CELLFORGE_SMOKE_LOG: logPath,
  },
});

const OK = 'CELLFORGE_SMOKE_FIND_OK: ';
const FAILED = 'CELLFORGE_SMOKE_FIND_FAILED: ';
const deadline = Date.now() + TIMEOUT_MS;
let outcome;
while (outcome === undefined && Date.now() < deadline) {
  const log = readLog(logPath);
  outcome = [OK, FAILED].find((marker) => log.includes(marker));
  if (outcome === undefined) {
    if (child.exitCode !== null) outcome = [OK, FAILED].find((marker) => readLog(logPath).includes(marker));
    else await new Promise((resolve) => setTimeout(resolve, POLL_MS));
  }
}

child.kill('SIGKILL');
// Signalled is not gone: a launch that still holds this script's pipes makes the
// caller wait for a process nobody is looking at any more.
if (child.exitCode === null) await new Promise((resolve) => child.on('exit', resolve));

const log = readLog(logPath).trim();
if (log !== '') console.log(`--- application log ---\n${log}`);

if (outcome === undefined) {
  console.error(
    'cellforge: the interface never reported the outcome of a search\n' +
      `expected a line: ${OK}${EXPECTED}`,
  );
  process.exit(1);
}

const line = log.split('\n').find((entry) => entry.includes(outcome)) ?? '';
const reported = line.slice(line.indexOf(outcome) + outcome.length).trim();
if (outcome === FAILED) {
  console.error(`cellforge: search smoke test failed: ${reported}`);
  process.exit(1);
}
if (reported !== EXPECTED) {
  console.error(
    `cellforge: the search did not visit the matches in order\n` +
      `  expected: ${EXPECTED}\n` +
      `  found:    ${reported}`,
  );
  process.exit(1);
}

// A selection is not an edit. Searching must leave the document as it found it,
// or every search asks the user to save a document nobody changed.
if (log.includes('CELLFORGE_SMOKE_FIND_DIRTY')) {
  console.error('cellforge: searching marked the document as modified');
  process.exit(1);
}

console.log(`cellforge: search smoke test passed (${EXPECTED})`);
process.exit(0);
