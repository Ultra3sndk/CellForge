/**
 * The crash recovery journal.
 *
 * Autosave is only worth having if the copy it leaves behind can actually be
 * read back, is never mistaken for another document, and does not accumulate
 * files. These tests use a temporary directory, which the module takes as a
 * parameter precisely so that it can be exercised without Electron.
 */

import { mkdtemp, readFile, readdir, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import path from 'node:path';

import { afterEach, beforeEach, describe, expect, it } from 'vitest';

import { clearRecovery, confinedRecoveryPath, isRecoveryFileName, readRecovery, writeRecovery } from '../src/main/recovery.js';

/** Directory the tests work in. */
let directory: string;

beforeEach(async () => {
  directory = await mkdtemp(path.join(tmpdir(), 'cellforge-recovery-'));
});

afterEach(async () => {
  await rm(directory, { recursive: true, force: true });
});

/**
 * Encodes text as the bytes a journal would hold.
 *
 * @param text Text to encode.
 * @returns Its bytes.
 */
function bytes(text: string): Uint8Array {
  return new TextEncoder().encode(text);
}

/**
 * Lists the journal files a directory holds.
 *
 * @returns The `.xlsx` entries, sorted.
 */
async function journals(): Promise<string[]> {
  const entries = await readdir(directory);
  return entries.filter((name) => name.endsWith('.xlsx')).sort();
}

describe('recovery journal', () => {
  it('reads back what it wrote, byte for byte, as a plain Uint8Array', async () => {
    await writeRecovery(directory, { name: 'Budget.xlsx', bytes: bytes('contenu') });

    const recovered = await readRecovery(directory);

    expect(recovered?.entry.name).toBe('Budget.xlsx');
    expect(recovered?.bytes).toBeInstanceOf(Uint8Array);
    expect(Buffer.isBuffer(recovered?.bytes)).toBe(false);
    expect(new TextDecoder().decode(recovered!.bytes)).toBe('contenu');
  });

  it('remembers the path the document had, and the moment it was kept', async () => {
    await writeRecovery(directory, {
      name: 'Budget.xlsx',
      documentPath: '/tmp/Budget.xlsx',
      bytes: bytes('a'),
      savedAt: '2026-01-02T03:04:05.000Z',
    });

    const recovered = await readRecovery(directory);

    expect(recovered?.entry.documentPath).toBe('/tmp/Budget.xlsx');
    expect(recovered?.entry.savedAt).toBe('2026-01-02T03:04:05.000Z');
  });

  it('reports nothing rather than an error when there is no journal', async () => {
    expect(await readRecovery(directory)).toBeUndefined();
  });

  it('reports nothing rather than an error for a corrupt manifest', async () => {
    await writeFile(path.join(directory, 'recovery.json'), '{ not json');

    expect(await readRecovery(directory)).toBeUndefined();
  });

  it('reports nothing for a manifest that is not one', async () => {
    await writeFile(path.join(directory, 'recovery.json'), JSON.stringify({ name: 'sans fichier' }));

    expect(await readRecovery(directory)).toBeUndefined();
  });

  it('reports nothing when the journal the manifest names has gone', async () => {
    await writeRecovery(directory, { name: 'Budget.xlsx', bytes: bytes('a') });
    const [journal] = await journals();
    await rm(path.join(directory, journal!), { force: true });

    expect(await readRecovery(directory)).toBeUndefined();
  });

  it('keeps one journal only, however many times it writes', async () => {
    await writeRecovery(directory, { name: 'Budget.xlsx', bytes: bytes('premier') });
    await writeRecovery(directory, { name: 'Budget.xlsx', bytes: bytes('deuxième') });
    await writeRecovery(directory, { name: 'Budget.xlsx', bytes: bytes('troisième') });

    expect(await journals()).toHaveLength(1);
    const recovered = await readRecovery(directory);
    expect(new TextDecoder().decode(recovered!.bytes)).toBe('troisième');
  });

  it('forgets both the manifest and the journal', async () => {
    await writeRecovery(directory, { name: 'Budget.xlsx', bytes: bytes('a') });

    await clearRecovery(directory);

    expect(await readRecovery(directory)).toBeUndefined();
    expect(await journals()).toHaveLength(0);
    expect(await readdir(directory)).toHaveLength(0);
  });

  it('tolerates being cleared twice', async () => {
    await writeRecovery(directory, { name: 'Budget.xlsx', bytes: bytes('a') });
    await clearRecovery(directory);

    await expect(clearRecovery(directory)).resolves.toBeUndefined();
  });

  it('creates the directory it is given', async () => {
    const nested = path.join(directory, 'recovery');

    await writeRecovery(nested, { name: 'Budget.xlsx', bytes: bytes('a') });

    expect((await readRecovery(nested))?.entry.name).toBe('Budget.xlsx');
  });

  it('writes the manifest after the bytes, so a reader never finds a dangling name', async () => {
    // The order is what makes the journal crash-safe: reading the manifest and
    // the journal it names has to be enough, with no third state in between.
    await writeRecovery(directory, { name: 'Budget.xlsx', bytes: bytes('a') });
    const manifest = JSON.parse(await readFile(path.join(directory, 'recovery.json'), 'utf8')) as { file: string };

    expect(await journals()).toEqual([manifest.file]);
  });

  it('refuses a manifest file name that escapes the recovery directory', async () => {
    const outside = path.join(directory, '..', 'secret.bin');
    await writeFile(outside, 'ne-pas-lire');
    await writeFile(
      path.join(directory, 'recovery.json'),
      JSON.stringify({
        file: `../${path.basename(outside)}`,
        name: 'Budget.xlsx',
        savedAt: '2026-01-02T03:04:05.000Z',
      }),
    );

    expect(await readRecovery(directory)).toBeUndefined();
    expect(await readFile(outside, 'utf8')).toBe('ne-pas-lire');
  });

  it('does not delete a file outside the recovery directory when clearing a crafted manifest', async () => {
    const outside = path.join(directory, '..', 'garder.bin');
    await writeFile(outside, 'garder');
    await writeFile(
      path.join(directory, 'recovery.json'),
      JSON.stringify({
        file: `../${path.basename(outside)}`,
        name: 'Budget.xlsx',
        savedAt: '2026-01-02T03:04:05.000Z',
      }),
    );

    await clearRecovery(directory);

    expect(await readFile(outside, 'utf8')).toBe('garder');
    expect(await readRecovery(directory)).toBeUndefined();
  });

  it('collects orphan recovery-*.xlsx files left by prior crashes on the next write', async () => {
    await writeFile(path.join(directory, 'recovery-orphan1.xlsx'), 'old-1');
    await writeFile(path.join(directory, 'recovery-orphan2.xlsx'), 'old-2');
    // Unrelated files in the directory are left untouched.
    await writeFile(path.join(directory, 'keep-me.txt'), 'keep');

    await writeRecovery(directory, { name: 'Budget.xlsx', bytes: bytes('fresh') });

    const active = await journals();
    expect(active).toHaveLength(1);
    expect(active[0]).not.toBe('recovery-orphan1.xlsx');
    expect(active[0]).not.toBe('recovery-orphan2.xlsx');
    expect(await readFile(path.join(directory, 'keep-me.txt'), 'utf8')).toBe('keep');
    const recovered = await readRecovery(directory);
    expect(new TextDecoder().decode(recovered!.bytes)).toBe('fresh');
  });

  it('serializes concurrent writeRecovery and clearRecovery without resurrecting the journal', async () => {
    // Simulates an in-flight autosave racing with a user save + discardRecovery:
    // clearRecovery must run after writeRecovery finishes and leave nothing behind.
    const payload = new Uint8Array(256 * 1024).fill(0x41);
    await Promise.all([
      writeRecovery(directory, { name: 'Budget.xlsx', bytes: payload }),
      clearRecovery(directory),
    ]);

    expect(await readRecovery(directory)).toBeUndefined();
    expect(await journals()).toEqual([]);
    expect(await readdir(directory)).toEqual([]);
  });

  it('serializes concurrent writeRecovery calls and leaves exactly one journal', async () => {
    await Promise.all([
      writeRecovery(directory, { name: 'Budget.xlsx', bytes: bytes('one') }),
      writeRecovery(directory, { name: 'Budget.xlsx', bytes: bytes('two') }),
      writeRecovery(directory, { name: 'Budget.xlsx', bytes: bytes('three') }),
    ]);

    expect(await journals()).toHaveLength(1);
    const recovered = await readRecovery(directory);
    expect(new TextDecoder().decode(recovered!.bytes)).toBe('three');
  });

  it('returns undefined when the journal exceeds the byte limit', async () => {
    await writeRecovery(directory, { name: 'Budget.xlsx', bytes: new Uint8Array(128).fill(0x42) });

    expect(await readRecovery(directory, 64)).toBeUndefined();
    expect((await readRecovery(directory, 128))?.bytes.byteLength).toBe(128);
  });
});

describe('confinedRecoveryPath', () => {
  it('accepts a plain basename and rejects traversal segments, separators, NUL, and the root itself', () => {
    expect(isRecoveryFileName('recovery-abc.xlsx')).toBe(true);
    expect(isRecoveryFileName('../secret.xlsx')).toBe(false);
    expect(isRecoveryFileName('sous/dossier.xlsx')).toBe(false);
    expect(isRecoveryFileName('sous\\dossier.xlsx')).toBe(false);
    expect(isRecoveryFileName('.')).toBe(false);
    expect(isRecoveryFileName('..')).toBe(false);
    expect(isRecoveryFileName('recovery\0.xlsx')).toBe(false);
    expect(isRecoveryFileName('')).toBe(false);

    const root = path.resolve('/tmp/cellforge-recovery');
    expect(confinedRecoveryPath(root, 'recovery-abc.xlsx')).toBe(path.join(root, 'recovery-abc.xlsx'));
    expect(confinedRecoveryPath(root, '../secret.xlsx')).toBeUndefined();
    expect(confinedRecoveryPath(root, '.')).toBeUndefined();
    expect(confinedRecoveryPath(root, '..')).toBeUndefined();
    expect(confinedRecoveryPath(root, '')).toBeUndefined();
  });
});
