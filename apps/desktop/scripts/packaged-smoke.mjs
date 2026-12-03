/**
 * Packaged application smoke test.
 *
 * `docs/DISTRIBUTION.md` said the packaged application starts, searches, and
 * writes a workbook it reads back. That was true — it had been done by hand once
 * — and nothing checked it again: every other smoke check rebuilds the sources
 * first, so none of them can say anything about the binary that is shipped. A
 * claim about an artifact needs a check that runs the artifact.
 *
 * So this runs the five checks against the packaged executable. It does not
 * reimplement them: each one reads `CELLFORGE_SMOKE_APP` and launches that binary
 * instead of Electron, so the assertions stay the ones that were already proven
 * able to fail.
 *
 * Two things would make such a run meaningless, and both are refused rather than
 * reported:
 *
 * - no packaged application at all, in which case there is nothing to check;
 * - a package older than the sources, in which case a green run would certify
 *   code that is not the code in the repository. The archive's timestamp is
 *   compared with the newest source file, and a stale artifact fails with the
 *   command that rebuilds it.
 */

import { spawn } from 'node:child_process';
import { readdirSync, statSync } from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const appDirectory = fileURLToPath(new URL('..', import.meta.url));
const releaseDirectory = path.join(appDirectory, 'release');

/**
 * Lists the packaged executables this platform could have produced.
 *
 * The order is the one a build actually writes: a universal macOS image first,
 * then the per-architecture ones, then the unpacked directories electron-builder
 * leaves behind everywhere else.
 *
 * @returns Candidate paths, most likely first.
 */
function candidates() {
  if (process.platform === 'darwin') {
    return ['mac-universal', 'mac-arm64', 'mac-x64', 'mac'].map((directory) =>
      path.join(releaseDirectory, directory, 'CellForge.app', 'Contents', 'MacOS', 'CellForge'),
    );
  }
  if (process.platform === 'win32') return [path.join(releaseDirectory, 'win-unpacked', 'CellForge.exe')];
  return [path.join(releaseDirectory, 'linux-unpacked', 'cellforge')];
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

/**
 * Finds the archive the executable was launched from.
 *
 * An executable on its own says nothing about which build it belongs to; the
 * `app.asar` next to it is what carries the code, so its timestamp is the one
 * that says how old the package is.
 *
 * @param executable Packaged executable that was found.
 * @returns The archive's path, or the executable's when there is none.
 */
function archiveFor(executable) {
  const archiveCandidates = [
    path.join(path.dirname(executable), '..', 'Resources', 'app.asar'),
    path.join(path.dirname(executable), 'resources', 'app.asar'),
  ];
  const archive = archiveCandidates.find(isFile);
  return archive !== undefined ? path.resolve(archive) : executable;
}

/**
 * Finds the newest modification time under a directory.
 *
 * @param directory Directory to walk.
 * @returns The newest time in milliseconds, or 0 when there is nothing to read.
 */
function newestUnder(directory) {
  let newest = 0;
  let entries;
  try {
    entries = readdirSync(directory, { withFileTypes: true });
  } catch {
    return newest;
  }
  for (const entry of entries) {
    const where = path.join(directory, entry.name);
    if (entry.isDirectory()) newest = Math.max(newest, newestUnder(where));
    else if (/\.(ts|tsx|cts|mjs|css|html|json)$/.test(entry.name)) newest = Math.max(newest, statSync(where).mtimeMs);
  }
  return newest;
}

const executable = candidates().find(isFile);
if (executable === undefined) {
  console.error(
    'cellforge: no packaged application to check\n' +
      `  looked for one of:\n${candidates().map((candidate) => `    ${candidate}`).join('\n')}\n` +
      '  build it first: pnpm package:mac (or package:win / package:linux on their own platform)',
  );
  process.exit(1);
}

const archive = archiveFor(executable);
const archiveTime = statSync(archive).mtimeMs;
const sources = [
  path.join(appDirectory, 'src'),
  path.join(appDirectory, '..', '..', 'packages', 'model', 'src'),
  path.join(appDirectory, '..', '..', 'packages', 'xlsx-io', 'src'),
  path.join(appDirectory, '..', '..', 'packages', 'grid-ui', 'src'),
  path.join(appDirectory, '..', '..', 'packages', 'engine', 'src'),
];
const newestSource = Math.max(...sources.map(newestUnder));
if (newestSource > archiveTime) {
  console.error(
    'cellforge: the packaged application is older than the sources it would certify\n' +
      `  archive: ${path.relative(appDirectory, archive)} — ${new Date(archiveTime).toISOString()}\n` +
      `  sources: newest file — ${new Date(newestSource).toISOString()}\n` +
      '  rebuild it first: pnpm package:mac (or package:win / package:linux on their own platform)',
  );
  process.exit(1);
}

/** The checks, run in the order that puts the cheapest failure first. */
const CHECKS = ['smoke.mjs', 'find-smoke.mjs', 'roundtrip-smoke.mjs', 'model-smoke.mjs', 'recovery-smoke.mjs'];

console.log(`cellforge: checking the packaged application ${path.relative(appDirectory, executable)}`);

for (const check of CHECKS) {
  console.log(`cellforge: --- ${check} against the packaged application ---`);
  const child = spawn(process.execPath, [path.join(appDirectory, 'scripts', check)], {
    stdio: 'inherit',
    env: { ...process.env, CELLFORGE_SMOKE_APP: executable },
  });
  const code = await new Promise((resolve) => child.on('exit', resolve));
  if (code !== 0) {
    console.error(`cellforge: ${check} failed against the packaged application`);
    process.exit(code ?? 1);
  }
}

console.log(`cellforge: packaged smoke test passed (${CHECKS.length} checks, ${path.relative(appDirectory, executable)})`);
process.exit(0);
