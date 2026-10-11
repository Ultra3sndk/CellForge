/**
 * Corpus smoke test: the grid, on the files a user actually has.
 *
 * Two layers are already measured and neither sees this one. `tools/corpus`
 * takes each workbook of `fixtures/private/`, saves it three times, and compares
 * the documents — that is the file layer. `smoke:model` puts a document written
 * for the occasion through the real grid — that is the grid, on a document that
 * was designed to be expressible. What neither says is what Univer, which draws
 * less than the model can hold, does to a workbook Excel wrote: a theme colour,
 * twenty-six styles, four sheets, a conditional format.
 *
 * So each file is opened in the application the way a user opens one, mounted in
 * the grid, read back, and compared field by field with the document that was
 * loaded. A difference names the file, the field, and both sides.
 *
 * It needs the private corpus, which Git ignores; with no corpus it says so and
 * succeeds, the way the corpus suite skips rather than fails.
 */

import { spawn } from 'node:child_process';
import { readdirSync, readFileSync, rmSync, statSync } from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

import { applicationArguments, applicationExecutable, buildApplication } from './application.mjs';

const appDirectory = fileURLToPath(new URL('..', import.meta.url));
const corpusDirectory = fileURLToPath(new URL('../../../fixtures/private/', import.meta.url));
const profileDirectory = fileURLToPath(new URL('../.cache/corpus-profile', import.meta.url));
const logPath = fileURLToPath(new URL('../.cache/corpus.log', import.meta.url));

/** How long one file is given to load, mount, and be read back. */
const TIMEOUT_MS = 60_000;

/** How often the log is read while waiting. */
const POLL_MS = 250;

const OK = 'CELLFORGE_SMOKE_OPEN_OK: ';
const FAILURES = ['CELLFORGE_SMOKE_OPEN_LOST: ', 'CELLFORGE_SMOKE_OPEN_FAILED: '];

/**
 * Lists the corpus workbooks.
 *
 * @returns Absolute paths, sorted, recursing as the corpus suite does.
 */
function corpusFiles() {
  try {
    return readdirSync(corpusDirectory, { recursive: true, encoding: 'utf8' })
      .filter((name) => name.toLowerCase().endsWith('.xlsx'))
      .sort()
      .map((name) => path.join(corpusDirectory, name));
  } catch {
    return [];
  }
}

const files = corpusFiles();
if (files.length === 0) {
  console.log('cellforge: no private corpus to check — fixtures/private/ is empty');
  process.exit(0);
}

await buildApplication();
rmSync(profileDirectory, { recursive: true, force: true });

/**
 * Reads the application log, tolerating its absence.
 *
 * @returns The log content, or an empty string.
 */
function readLog() {
  try {
    return readFileSync(logPath, 'utf8');
  } catch {
    return '';
  }
}

/**
 * Opens one file in the application and waits for what the grid gave back.
 *
 * @param file Workbook to open.
 * @returns The marker that appeared, and its log.
 */
async function checkOne(file) {
  rmSync(logPath, { force: true });
  const child = spawn(applicationExecutable(), applicationArguments([`--smoke-open=${file}`]), {
    stdio: 'inherit',
    env: {
      ...process.env,
      CELLFORGE_USER_DATA: profileDirectory,
      CELLFORGE_SMOKE_LOG: logPath,
    },
  });

  const markers = [OK, ...FAILURES];
  const deadline = Date.now() + TIMEOUT_MS;
  let outcome;
  while (outcome === undefined && Date.now() < deadline) {
    const log = readLog();
    outcome = markers.find((marker) => log.includes(marker));
    if (outcome === undefined) {
      if (child.exitCode !== null) outcome = markers.find((marker) => readLog().includes(marker));
      else await new Promise((resolve) => setTimeout(resolve, POLL_MS));
    }
  }

  const log = readLog().trim();
  child.kill('SIGKILL');
  // Signalled is not gone: a launch that still holds this script's pipes makes
  // the caller wait for a process nobody is looking at any more.
  if (child.exitCode === null) await new Promise((resolve) => child.on('exit', resolve));

  return { outcome, log };
}

const failures = [];
const started = Date.now();
for (const file of files) {
  const name = path.relative(corpusDirectory, file);
  const { outcome, log } = await checkOne(file);

  if (outcome === OK) {
    const line = log.split('\n').find((entry) => entry.includes(OK)) ?? '';
    console.log(`cellforge: ${name} — ${line.slice(line.indexOf(OK) + OK.length).trim()}`);
    continue;
  }

  const reported = outcome === undefined
    ? 'the interface never said what the grid gave back'
    : (log.split('\n').find((entry) => entry.includes(outcome)) ?? '').slice(
        (log.split('\n').find((entry) => entry.includes(outcome)) ?? '').indexOf(outcome),
      );
  console.error(`cellforge: ${name}: ${reported.trim()}`);
  failures.push(name);
}

const seconds = ((Date.now() - started) / 1000).toFixed(1);
if (failures.length > 0) {
  console.error(`cellforge: ${String(failures.length)} of ${String(files.length)} file(s) did not survive the grid`);
  process.exit(1);
}

console.log(
  `cellforge: corpus smoke test passed (${String(files.length)} file(s), ${seconds} s)`
  + ` — the grid gives each one back field by field`,
);
process.exit(0);
