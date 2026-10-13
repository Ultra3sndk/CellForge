/**
 * Locates a LibreOffice / OpenOffice `soffice` binary on this machine.
 *
 * Returns `undefined` when none is installed: the differential harness then
 * skips rather than failing, which is the same contract as the Excel exchange
 * tests when Excel is absent.
 */

import { existsSync } from 'node:fs';
import { spawnSync } from 'node:child_process';
import { homedir } from 'node:os';
import path from 'node:path';

/**
 * Well-known install locations, checked before PATH.
 *
 * macOS Homebrew and user installs often land under `~/Applications` rather than
 * `/Applications`; both are listed.
 */
function candidatePaths(): string[] {
  const home = homedir();
  return [
    path.join(home, 'Applications/LibreOffice.app/Contents/MacOS/soffice'),
    '/Applications/LibreOffice.app/Contents/MacOS/soffice',
    '/usr/bin/soffice',
    '/usr/bin/libreoffice',
    '/usr/lib/libreoffice/program/soffice',
    'C:\\Program Files\\LibreOffice\\program\\soffice.exe',
    'C:\\Program Files (x86)\\LibreOffice\\program\\soffice.exe',
  ];
}

/**
 * Resolves the soffice executable, or `undefined` when LibreOffice is absent.
 *
 * Honours `CELLFORGE_SOFFICE` when set to an existing path.
 *
 * @returns Absolute path to `soffice`, when found.
 */
export function findSoffice(): string | undefined {
  const fromEnv = process.env.CELLFORGE_SOFFICE;
  if (fromEnv !== undefined && fromEnv !== '' && existsSync(fromEnv)) return path.resolve(fromEnv);

  for (const candidate of candidatePaths()) {
    if (existsSync(candidate)) return candidate;
  }

  const which = spawnSync(process.platform === 'win32' ? 'where' : 'which', ['soffice'], {
    encoding: 'utf8',
  });
  if (which.status === 0) {
    const first = which.stdout.split(/\r?\n/).map((line) => line.trim()).find((line) => line !== '');
    if (first !== undefined && existsSync(first)) return first;
  }

  const whichLo = spawnSync(process.platform === 'win32' ? 'where' : 'which', ['libreoffice'], {
    encoding: 'utf8',
  });
  if (whichLo.status === 0) {
    const first = whichLo.stdout.split(/\r?\n/).map((line) => line.trim()).find((line) => line !== '');
    if (first !== undefined && existsSync(first)) return first;
  }

  return undefined;
}
