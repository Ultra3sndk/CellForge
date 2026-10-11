/**
 * Crash recovery smoke test.
 *
 * Autosave and recovery are two halves of one promise — the work survives a
 * crash — and halves checked apart prove nothing about the promise. A journal
 * written where nothing looks for it, or written from a document the interface
 * never reported as modified, passes either half on its own. So the crash is
 * played out here in full, across processes and from nothing:
 *
 *   1. a first launch edits its document and then leaves it alone; the ordinary
 *      autosave timer — the real one, sped up to half a second so the run does
 *      not take a minute — has to write the journal by itself, and the journal
 *      has to appear on disk with the manifest that makes it findable;
 *   2. a second launch, on the same profile, has to find that journal, read the
 *      bytes back as a document, and report the same amount of work.
 *
 * Nothing is seeded by hand and nothing is short-circuited: the bytes the second
 * launch reads are the bytes the timer wrote. A script that wrote the journal
 * itself would be testing the journal module, which is already unit-tested, and
 * a check that wrote the copy instead of letting the timer write it would leave
 * untested the one decision that loses work in silence — whether a copy is
 * written at all.
 *
 * Neither launch is given `--smoke-test`, because that flag exits as soon as the
 * interface reports itself ready, before either half has finished. The launches
 * are killed instead, which is also thematically right: a crash is a kill. With
 * `CELLFORGE_SMOKE_APP`, both launches use the packaged artifact.
 */

import { spawn } from 'node:child_process';
import { existsSync, mkdirSync, readFileSync, rmSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { applicationArguments, applicationExecutable, buildApplication } from './application.mjs';

const cacheDirectory = fileURLToPath(new URL('../.cache', import.meta.url));
const profileDirectory = `${cacheDirectory}/recovery-profile`;
const recoveryDirectory = `${profileDirectory}/recovery`;
const journalPath = `${recoveryDirectory}/recovery.json`;

/** How long each launch is given to report what it was asked to do. */
const TIMEOUT_MS = 30_000;

/** How often the log is read while waiting. */
const POLL_MS = 250;

/** The line that tells the first launch is modified and its timer is armed. */
const ARMED = 'CELLFORGE_SMOKE_AUTOSAVE_ARMED: ';

/** The line the first launch writes when it cannot arm its timer at all. */
const ARM_FAILED = 'CELLFORGE_SMOKE_AUTOSAVE_FAILED: ';

/** How long the timer is given to write the copy it was armed for. */
const ARM_TIMEOUT_MS = 10_000;

/** The line the second launch must produce, with the first launch's numbers. */
const RESTORED = 'CELLFORGE_RECOVERY_RESTORED: ';

/** What the two launches report and what the run concludes. */
const failures = [];

/**
 * Launches still running.
 *
 * A killed launch is not yet a dead one, and a child that inherits this script's
 * pipes keeps them open: an application left behind after a failure makes the
 * *caller* hang, which is how a harness turns one red test into a stuck build.
 * Every launch goes in here, and nothing leaves the script without them gone.
 */
const running = new Set();

/**
 * Fails the run with a message, unless it is being collected for the summary.
 *
 * @param message What went wrong.
 */
function fail(message) {
  failures.push(message);
  console.error(`cellforge: ${message}`);
}

await buildApplication();

rmSync(profileDirectory, { recursive: true, force: true });
mkdirSync(recoveryDirectory, { recursive: true });

/**
 * Starts the application against the shared profile.
 *
 * @param name Label for the log file, so the two launches stay apart.
 * @param args Extra command-line arguments for this launch.
 * @returns The child process, its log reader and a waiter for a line in it.
 */
function launch(name, args) {
  const logPath = `${cacheDirectory}/recovery-${name}.log`;
  rmSync(logPath, { force: true });
  const child = spawn(applicationExecutable(), applicationArguments(args), {
    stdio: 'inherit',
    env: {
      ...process.env,
      CELLFORGE_USER_DATA: profileDirectory,
      CELLFORGE_SMOKE_LOG: logPath,
    },
  });

  /**
   * Reads the launch's log, tolerating its absence.
   *
   * @returns The log content, or an empty string.
   */
  const read = () => {
    try {
      return readFileSync(logPath, 'utf8');
    } catch {
      return '';
    }
  };

  /**
   * Waits for a line to appear in the log.
   *
   * @param needle Text the log must hold.
   * @returns Whether it appeared before the deadline.
   */
  const waitFor = async (needle) => {
    const deadline = Date.now() + TIMEOUT_MS;
    while (Date.now() < deadline) {
      if (read().includes(needle)) return true;
      // A launch that died will never log again, so stop waiting on it.
      if (child.exitCode !== null) return read().includes(needle);
      await new Promise((resolve) => setTimeout(resolve, POLL_MS));
    }
    return false;
  };

  running.add(child);
  return { child, read, waitFor, logPath };
}

/**
 * Prints a launch's log, which is the only evidence when it fails.
 *
 * @param label Which launch the log belongs to.
 * @param log Content to print.
 */
function showLog(label, log) {
  const trimmed = log.trim();
  if (trimmed !== '') console.log(`--- ${label} log ---\n${trimmed}`);
}

/**
 * Kills whatever is still running.
 */
async function stopAll() {
  await Promise.all([...running].map((child) => stop(child)));
}

/**
 * Kills a launch and waits for it to be gone, so the next one starts clean.
 *
 * @param child Process to kill.
 */
async function stop(child) {
  running.delete(child);
  if (child.exitCode !== null) return;
  // SIGKILL rather than SIGTERM: a document with unsaved work refuses to close
  // until the user answers the confirmation dialog, which nobody can answer
  // here. A crash does not ask either.
  child.kill('SIGKILL');
  await new Promise((resolve) => child.on('exit', resolve));
}

// --- First launch: edit the document and let the timer copy it. --------------

const writer = launch('write', ['--smoke-autosave']);
const armed = await writer.waitFor(ARMED);
const writeLog = writer.read();
const writeFailure = writeLog.split('\n').find((entry) => entry.includes(ARM_FAILED));

if (writeFailure !== undefined) {
  fail(writeFailure.slice(writeFailure.indexOf(ARM_FAILED)).trim());
  showLog('write', writeLog);
  await stop(writer.child);
} else if (!armed) {
  fail('the interface never reported arming the autosave timer');
  showLog('write', writeLog);
  await stop(writer.child);
} else {
  const line = writeLog.split('\n').find((entry) => entry.includes(ARMED)) ?? '';
  const size = line.slice(line.indexOf(ARMED) + ARMED.length).trim();
  console.log(`cellforge: the document was modified, the timer is armed (${size})`);

  // Waiting for the file rather than for a log line: what the user's work
  // depends on is the journal on disk, not the interface's opinion of it. The
  // timer ticks every 500 ms in this launch, so a copy that has not appeared by
  // now is a copy the ordinary loop never wrote.
  const deadline = Date.now() + ARM_TIMEOUT_MS;
  while (!existsSync(journalPath) && Date.now() < deadline) {
    await new Promise((resolve) => setTimeout(resolve, POLL_MS));
  }

  showLog('write', writer.read());
  await stop(writer.child);

  if (!existsSync(journalPath)) {
    fail(`the timer never wrote a recovery copy to ${journalPath}`);
  } else {
    // The journal is the application's, not this script's: a copy reported but
    // not stored, or stored without the manifest that makes it findable, is lost
    // work that a log line would still call a success.
    let manifest;
    try {
      manifest = JSON.parse(readFileSync(journalPath, 'utf8'));
    } catch (error) {
      fail(`the journal manifest is not readable: ${error.message}`);
    }
    if (manifest !== undefined) {
      if (typeof manifest.file !== 'string' || !existsSync(`${recoveryDirectory}/${manifest.file}`)) {
        fail(`the journal names a copy that is not on disk: ${String(manifest.file)}`);
      }
      if (typeof manifest.name !== 'string' || manifest.name === '') {
        fail('the journal records no document name');
      }
      if (!Number.isFinite(Date.parse(manifest.savedAt))) {
        fail(`the journal records no usable date: ${String(manifest.savedAt)}`);
      }
    }

    // --- Second launch: the journal has to come back as the same work. -------

    const reader = launch('read', []);
    const restored = await reader.waitFor(`${RESTORED}${size}`);
    const readLog = reader.read();
    await stop(reader.child);
    showLog('read', readLog);

    if (!readLog.includes('CELLFORGE_RECOVERY_FOUND')) {
      fail('the second launch never reported finding the journal');
    } else if (!restored) {
      const reported = readLog.split('\n').find((entry) => entry.includes(RESTORED)) ?? 'nothing';
      fail(
        `the recovered document is not the one that was written\n` +
          `  written:  ${size}\n` +
          `  restored: ${reported.slice(reported.indexOf(RESTORED) + RESTORED.length).trim()}`,
      );
    } else {
      console.log('cellforge: the second launch restored the same document from the journal');
    }
  }
}

await stopAll();

if (failures.length > 0) {
  console.error(`cellforge: recovery smoke test failed (${failures.length} problem(s))`);
  process.exit(1);
}

console.log('cellforge: recovery smoke test passed');
// Explicit: the killed children leave stdio handles behind, and an implicit exit
// would wait for them.
process.exit(0);
