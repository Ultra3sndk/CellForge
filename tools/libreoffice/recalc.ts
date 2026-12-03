/**
 * Re-saves a workbook through LibreOffice headless so formulas are recalculated.
 *
 * LibreOffice has no COM equivalent on macOS. The portable path is:
 * write a `.xlsx`, ask `soffice --headless --convert-to xlsx` to re-emit it, then
 * read the result. That is the differential control this project can run locally
 * without Excel Automation.
 */

import { mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { spawnSync } from 'node:child_process';
import { pathToFileURL } from 'node:url';

import { findSoffice } from './find-soffice.js';

/** Result of a headless recalculation pass. */
export interface LibreOfficeRecalcResult {
  /** Bytes of the workbook LibreOffice wrote. */
  bytes: Uint8Array;
  /** Absolute path of the soffice binary that ran. */
  soffice: string;
}

/**
 * Writes `bytes` to a temp file, converts it through LibreOffice, and returns
 * the converted package.
 *
 * @param bytes Source workbook package.
 * @returns The re-saved package and the binary used.
 * @throws When LibreOffice is missing or the conversion fails.
 */
export function recalcWithLibreOffice(bytes: Uint8Array): LibreOfficeRecalcResult {
  const soffice = findSoffice();
  if (soffice === undefined) {
    throw new Error(
      'LibreOffice (soffice) is not installed. Install it or set CELLFORGE_SOFFICE. See tools/libreoffice/README.md.',
    );
  }

  const root = mkdtempSync(path.join(tmpdir(), 'cellforge-lo-'));
  try {
    const input = path.join(root, 'input.xlsx');
    const outDir = path.join(root, 'out');
    const profile = path.join(root, 'profile');
    mkdirSync(outDir);
    mkdirSync(profile);
    writeFileSync(input, bytes);

    // A dedicated user profile per conversion: sharing the default profile across
    // sequential headless runs makes LibreOffice reuse locks / caches and produce
    // non-deterministic cell values on the corpus. Absolute `file://` URI required.
    const userInstallation = pathToFileURL(profile).href;

    const run = spawnSync(
      soffice,
      [
        '--headless',
        '--invisible',
        '--nologo',
        '--nodefault',
        '--nofirststartwizard',
        '--nolockcheck',
        '--norestore',
        `-env:UserInstallation=${userInstallation}`,
        '--convert-to',
        'xlsx',
        '--outdir',
        outDir,
        input,
      ],
      { encoding: 'utf8', timeout: 180_000 },
    );

    if (run.status !== 0) {
      throw new Error(
        `LibreOffice conversion failed (status ${String(run.status)}): ${run.stderr || run.stdout || 'no output'}`,
      );
    }

    const output = path.join(outDir, 'input.xlsx');
    return { bytes: new Uint8Array(readFileSync(output)), soffice };
  } finally {
    rmSync(root, { recursive: true, force: true });
  }
}
