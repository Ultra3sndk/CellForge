/**
 * Model smoke test.
 *
 * The conversion between the model and the grid has its own tests, and they run
 * on the adapter alone — with no Univer, which is what makes them fast and what
 * makes them blind to what the grid itself does with what it is handed. A style
 * the grid cannot express is kept from the model's own record, but that rule only
 * works if the grid reports back the style it was given, which is a claim about
 * Univer rather than about this repository.
 *
 * So this check builds a document holding one of everything, mounts it in a real
 * grid, reads it back, and compares the two field by field — the same comparison
 * the adapter tests make, with the grid actually running. A difference names the
 * field and shows both sides, because "something moved" is not a diagnosis.
 *
 * With `CELLFORGE_SMOKE_APP`, it runs against the packaged artifact.
 */

import { spawn } from 'node:child_process';
import { rmSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { applicationArguments, applicationExecutable, buildApplication, readLog } from './application.mjs';

const logPath = fileURLToPath(new URL('../.cache/model.log', import.meta.url));
const profileDirectory = fileURLToPath(new URL('../.cache/model-profile', import.meta.url));

/** How long the launch is given to report what it found. */
const TIMEOUT_MS = 30_000;

/** How often the log is read while waiting. */
const POLL_MS = 250;

const OK = 'CELLFORGE_SMOKE_MODEL_OK: ';
const FAILURES = ['CELLFORGE_SMOKE_MODEL_LOST: ', 'CELLFORGE_SMOKE_MODEL_FAILED: '];

await buildApplication();

rmSync(profileDirectory, { recursive: true, force: true });
rmSync(logPath, { force: true });

const child = spawn(applicationExecutable(), applicationArguments(['--smoke-model']), {
  stdio: 'inherit',
  env: {
    ...process.env,
    CELLFORGE_USER_DATA: profileDirectory,
    CELLFORGE_SMOKE_LOG: logPath,
  },
});

const deadline = Date.now() + TIMEOUT_MS;
let outcome;
while (outcome === undefined && Date.now() < deadline) {
  const log = readLog(logPath);
  outcome = [OK, ...FAILURES].find((marker) => log.includes(marker));
  if (outcome === undefined) {
    if (child.exitCode !== null) outcome = [OK, ...FAILURES].find((marker) => readLog(logPath).includes(marker));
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
  console.error('cellforge: the interface never reported what the grid gave back');
  process.exit(1);
}
if (outcome !== OK) {
  const line = log.split('\n').find((entry) => entry.includes(outcome)) ?? '';
  console.error(`cellforge: the grid did not give the document back whole\n  ${line.slice(line.indexOf(outcome))}`);
  process.exit(1);
}

const line = log.split('\n').find((entry) => entry.includes(OK)) ?? '';
console.log(`cellforge: model smoke test passed (${line.slice(line.indexOf(OK) + OK.length).trim()})`);
process.exit(0);
