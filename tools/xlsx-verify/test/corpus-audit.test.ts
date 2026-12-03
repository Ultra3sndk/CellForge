/**
 * Cross-check with an independent auditor, on the real corpus.
 *
 * The other verifiers here read a workbook written for the occasion. This one
 * takes the files a user actually has, writes each through the application, and
 * hands the result to a script that shares no code with the writer: `zipfile`,
 * `ElementTree`, and `openpyxl`. It asks whether the package around the document
 * is well formed — every part declared, every declaration naming a part that is
 * there, every relationship resolving, and openpyxl able to load it.
 *
 * It exists because the model-level corpus harness cannot see any of that: it
 * compares two documents, and the package is not a document. The first run found
 * four defects in what this writer produced from real workbooks — a declaration
 * orphelined by the dropped calculation chain, an **undeclared prefix** in
 * `xl/workbook.xml` (Excel's `xr2:uid`, which made the file invalid XML), the same
 * defect inside a worksheet's preserved form controls, and a duplicate `xmlns:r`
 * on a workbook written in the strict OOXML namespace.
 *
 * The corpus is private and Git ignores it, so the test skips when it is absent,
 * and so does the private interpreter:
 *
 * ```bash
 * pnpm setup:verify   # creates .cache/venv and installs openpyxl
 * ```
 */

import { spawnSync } from 'node:child_process';
import { existsSync, mkdirSync, readdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';

import { readWorkbook, writeWorkbook } from '@cellforge/xlsx-io';
import { describe, expect, it } from 'vitest';

/** Interpreter of the private environment the verifier runs in. */
const pythonPath = fileURLToPath(new URL('../../../.cache/venv/bin/python', import.meta.url));

/** Audit script. */
const auditPath = fileURLToPath(new URL('../verify_corpus.py', import.meta.url));

/** Private corpus, absent in a fresh checkout. */
const corpusDirectory = fileURLToPath(new URL('../../../fixtures/private/', import.meta.url));

/** Where what the application writes is put for the audit to read. */
const writtenDirectory = fileURLToPath(new URL('../../../.cache/verify/corpus/', import.meta.url));

const available = existsSync(pythonPath)
  && spawnSync(pythonPath, ['-c', 'import openpyxl'], { encoding: 'utf8' }).status === 0;

/**
 * Lists the corpus workbooks.
 *
 * @returns Relative names, sorted.
 */
function corpusFiles(): string[] {
  try {
    return readdirSync(corpusDirectory, { recursive: true, encoding: 'utf8' })
      .filter((name) => name.toLowerCase().endsWith('.xlsx'))
      .sort();
  } catch {
    return [];
  }
}

const corpus = corpusFiles();

describe.skipIf(!available)('the corpus, audited from the outside', () => {
  it.skipIf(corpus.length === 0)('writes every real workbook into a well-formed package', async () => {
    rmSync(writtenDirectory, { recursive: true, force: true });
    mkdirSync(writtenDirectory, { recursive: true });

    for (const name of corpus) {
      const bytes = new Uint8Array(readFileSync(join(corpusDirectory, name)));
      const { model } = await readWorkbook(bytes, { id: `audit-${name}` });
      // Preserve relative subdirectories so nested files with identical basenames never collide.
      const target = join(writtenDirectory, name);
      mkdirSync(dirname(target), { recursive: true });
      writeFileSync(target, await writeWorkbook(model));
    }

    const result = spawnSync(pythonPath, [auditPath, writtenDirectory, corpusDirectory, '--self-test'], {
      encoding: 'utf8',
    });
    const output = `${result.stdout ?? ''}${result.stderr ?? ''}`.trim();

    if (result.status !== 0) throw new Error(`corpus audit failed:\n${output}`);
    expect(output).toMatch(/^OK: \d+ corpus workbook\(s\) audited/);
    // `--self-test` is part of this run: the script builds a package declaring a
    // part it does not hold and fails unless the audit refuses it. A green line
    // here therefore means the audit can fail, not merely that it ran.
  });
});
