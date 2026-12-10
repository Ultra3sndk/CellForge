/**
 * The file primitives the main process writes user data with.
 *
 * A workbook is often the only copy of what it holds, so the write path is the
 * one place in this application where a mistake destroys work rather than
 * displaying it wrongly. It is also the one place where "it usually works" is not
 * good enough: the interesting cases are a full disk, a crash between two writes,
 * and two writes of the same file at once.
 *
 * The module touches nothing but the file system, so all of it is exercised here
 * without Electron — which is why it takes paths rather than asking for them.
 */

import { mkdir, mkdtemp, readdir, readFile, rm, stat, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import path from 'node:path';

import { afterEach, beforeEach, describe, expect, it } from 'vitest';

import { isReadableFile, readFileBytes, readTextFile, writeFileAtomic, writeTextFile } from '../src/main/files.js';

/** Directory the tests work in. */
let directory: string;

beforeEach(async () => {
  directory = await mkdtemp(path.join(tmpdir(), 'cellforge-files-'));
});

afterEach(async () => {
  await rm(directory, { recursive: true, force: true });
});

/**
 * Lists the temporary files a directory holds.
 *
 * A write that leaves one behind is a write that will eventually fill a disk with
 * copies of the user's documents.
 *
 * @param where Directory to look in.
 * @returns Names of the entries a temporary write created.
 */
async function temporaryFiles(where: string): Promise<string[]> {
  const entries = await readdir(where);
  return entries.filter((entry) => entry.endsWith('.tmp'));
}

/**
 * Reads a file as text, for assertions.
 *
 * @param target File to read.
 * @returns Its content.
 */
async function textOf(target: string): Promise<string> {
  return (await readFile(target)).toString('utf8');
}

describe('writeFileAtomic', () => {
  it('writes a file that did not exist', async () => {
    const target = path.join(directory, 'nouveau.xlsx');
    await writeFileAtomic(target, new TextEncoder().encode('contenu'));

    expect(await textOf(target)).toBe('contenu');
    expect(await temporaryFiles(directory)).toEqual([]);
  });

  it('creates the directory it is asked to write into', async () => {
    // The recovery journal and the preferences file both live in directories a
    // first launch has not created yet.
    const target = path.join(directory, 'profil', 'recovery', 'copie.xlsx');
    await writeFileAtomic(target, new TextEncoder().encode('contenu'));

    expect(await textOf(target)).toBe('contenu');
  });

  it('replaces a file entirely rather than over it', async () => {
    // A shorter write over a longer file is the classic way to leave the tail of
    // the old document inside the new one.
    const target = path.join(directory, 'document.xlsx');
    await writeFileAtomic(target, new TextEncoder().encode('un contenu beaucoup plus long'));
    await writeFileAtomic(target, new TextEncoder().encode('court'));

    expect(await textOf(target)).toBe('court');
    expect(await temporaryFiles(directory)).toEqual([]);
  });

  it('writes a large file whole', async () => {
    const target = path.join(directory, 'gros.xlsx');
    const content = new Uint8Array(2 * 1024 * 1024);
    for (let index = 0; index < content.length; index += 1) content[index] = index % 251;

    await writeFileAtomic(target, content);
    const back = await readFileBytes(target);

    expect(back.byteLength).toBe(content.byteLength);
    expect(Buffer.from(back).equals(Buffer.from(content))).toBe(true);
  });

  it('leaves the file it replaces untouched when the write cannot happen', async () => {
    // A disk that fills up, a directory made read-only, a permission withdrawn:
    // the document has to be the one that was there before.
    const target = path.join(directory, 'document.xlsx');
    await writeFileAtomic(target, new TextEncoder().encode('version enregistrée'));
    await rm(target);
    const locked = path.join(directory, 'verrouille');
    await mkdir(locked);
    const lockedFile = path.join(locked, 'document.xlsx');
    await writeFileAtomic(lockedFile, new TextEncoder().encode('version enregistrée'));

    const { chmod } = await import('node:fs/promises');
    // Windows NTFS ignores POSIX directory read-only mode bits (`chmod(dir, 0o500)`),
    // whereas marking the target file read-only (`0o444`) makes `rename` reject with EPERM
    // and exercises the exact same temp-file cleanup and preservation path.
    const lockTarget = process.platform === 'win32' ? lockedFile : locked;
    await chmod(lockTarget, process.platform === 'win32' ? 0o444 : 0o500);
    try {
      await expect(
        writeFileAtomic(lockedFile, new TextEncoder().encode('nouvelle version')),
      ).rejects.toThrow();
      expect(await textOf(lockedFile)).toBe('version enregistrée');
      expect(await temporaryFiles(locked)).toEqual([]);
    } finally {
      await chmod(lockTarget, process.platform === 'win32' ? 0o600 : 0o700);
    }
  });

  it('never leaves a half-written file behind when two writes race', async () => {
    // A window being resized saves its geometry on every event, so two writes to
    // the same target in the same millisecond are ordinary. Each temporary name
    // is unique, so one write cannot move a file the other is still filling: the
    // target ends up as one of the two documents, never as a mixture.
    const target = path.join(directory, 'document.xlsx');
    const first = new Uint8Array(512 * 1024).fill(0x41);
    const second = new Uint8Array(512 * 1024).fill(0x42);

    await Promise.all([writeFileAtomic(target, first), writeFileAtomic(target, second)]);

    const back = await readFileBytes(target);
    expect(back.byteLength).toBe(first.byteLength);
    const isFirst = back.every((byte) => byte === 0x41);
    const isSecond = back.every((byte) => byte === 0x42);
    expect(isFirst || isSecond).toBe(true);
    expect(await temporaryFiles(directory)).toEqual([]);
  });

  it('removes the temporary file when handle.writeFile fails after opening it', async () => {
    // Passing a non-buffer makes `open(temporary, 'w')` succeed and `handle.writeFile`
    // throw, exercising the same cleanup path as a mid-write ENOSPC failure.
    const target = path.join(directory, 'echoue.xlsx');
    await writeFileAtomic(target, new TextEncoder().encode('intact'));

    await expect(writeFileAtomic(target, null as unknown as Uint8Array)).rejects.toThrow();

    expect(await textOf(target)).toBe('intact');
    expect(await temporaryFiles(directory)).toEqual([]);
  });
});

describe('readFileBytes', () => {
  it('returns the bytes of the file and nothing around them', async () => {
    // Node hands small reads back as a view into a shared pool; a reader that
    // returns the whole buffer hands back neighbouring allocations with it. The
    // sizes are walked rather than guessed at, because which reads are pooled
    // depends on what the allocator did before them.
    for (const size of [0, 1, 3, 5, 17, 100, 1000, 4096]) {
      const target = path.join(directory, `petit-${size}.bin`);
      const content = new Uint8Array(size);
      for (let index = 0; index < size; index += 1) content[index] = (index * 7) % 256;
      await writeFile(target, content);

      const back = await readFileBytes(target);
      expect(back.byteLength, `size ${size}`).toBe(size);
      expect(Buffer.from(back).equals(Buffer.from(content)), `size ${size}`).toBe(true);
    }
  });

  it('fails on a file that is not there rather than returning nothing', async () => {
    await expect(readFileBytes(path.join(directory, 'absent.xlsx'))).rejects.toThrow();
  });

  it('enforces an optional maxBytes ceiling', async () => {
    const target = path.join(directory, 'borne.bin');
    await writeFile(target, new Uint8Array(64).fill(0x41));

    expect((await readFileBytes(target, 64)).byteLength).toBe(64);
    await expect(readFileBytes(target, 63)).rejects.toThrow(/exceeds/i);
  });
});

describe('isReadableFile', () => {
  it('recognizes a file', async () => {
    const target = path.join(directory, 'document.xlsx');
    await writeFile(target, 'x');
    expect(await isReadableFile(target)).toBe(true);
  });

  it('refuses a directory and a path that is not there', async () => {
    // The recent files list asks this question of paths that may since have
    // become directories or disappeared; offering a directory to open would fail
    // later, in a place where the reason is harder to explain.
    expect(await isReadableFile(directory)).toBe(false);
    expect(await isReadableFile(path.join(directory, 'absent.xlsx'))).toBe(false);
  });
});

describe('text files', () => {
  it('writes the byte-order mark Excel needs to read accents back', async () => {
    const target = path.join(directory, 'export.csv');
    await writeTextFile(target, 'nom;ville\néàü;Zürich');

    const raw = await readFile(target);
    expect([raw[0], raw[1], raw[2]]).toEqual([0xef, 0xbb, 0xbf]);
    expect(raw.toString('utf8').slice(1)).toBe('nom;ville\néàü;Zürich');
  });

  it('reads back what it wrote, without the mark', async () => {
    const target = path.join(directory, 'export.csv');
    await writeTextFile(target, 'éàü');
    expect(await readTextFile(target)).toBe('éàü');
  });

  it('leaves no mark in the text it returns from a file that carries one', async () => {
    // The decoder removes the mark, and this is the test that says so: asking it
    // not to (`ignoreBOM`) is one keyword away, and an earlier version of the
    // module stripped the mark by hand afterwards, which never did anything.
    const target = path.join(directory, 'avec-marque.csv');
    await writeFile(target, new TextEncoder().encode('\uFEFFa;b'));

    expect(await readTextFile(target)).toBe('a;b');
  });

  it('reads a file Excel saved in the Western European code page', async () => {
    // Excel writes the local code page when it cannot write UTF-8, and `0xe9` is
    // `é` there but not a valid UTF-8 byte: a strict reader has to fall back
    // rather than fail or turn the accents into mojibake.
    const target = path.join(directory, 'ansi.csv');
    await writeFile(target, Buffer.from([0x6e, 0x6f, 0x6d, 0xe9, 0x3b, 0x5a, 0xfc]));

    expect(await readTextFile(target)).toBe('nomé;Zü');
  });

  it('reads an empty file as empty text', async () => {
    const target = path.join(directory, 'vide.csv');
    await writeFile(target, '');
    expect(await readTextFile(target)).toBe('');
  });

  it('decodes UTF-16LE and UTF-16BE files with their BOM stripped', async () => {
    const sample = 'nom;ville\néàü;Zürich';
    const utf16le = Buffer.concat([Buffer.from([0xff, 0xfe]), Buffer.from(sample, 'utf16le')]);
    const lePath = path.join(directory, 'unicode-le.csv');
    await writeFile(lePath, utf16le);
    expect(await readTextFile(lePath)).toBe(sample);

    // Swap each 16-bit code unit to build the big-endian representation.
    const bodyBe = Buffer.from(sample, 'utf16le');
    for (let i = 0; i < bodyBe.length; i += 2) {
      const low = bodyBe[i]!;
      bodyBe[i] = bodyBe[i + 1]!;
      bodyBe[i + 1] = low;
    }
    const utf16be = Buffer.concat([Buffer.from([0xfe, 0xff]), bodyBe]);
    const bePath = path.join(directory, 'unicode-be.csv');
    await writeFile(bePath, utf16be);
    expect(await readTextFile(bePath)).toBe(sample);
  });

  it('enforces an optional maxBytes ceiling when reading text', async () => {
    const target = path.join(directory, 'grand.csv');
    await writeFile(target, 'a;b\n'.repeat(20), 'utf8');

    expect(await readTextFile(target, 80)).toHaveLength(80);
    await expect(readTextFile(target, 79)).rejects.toThrow(/exceeds/i);
  });
});

describe('what the tests above rely on', () => {
  it('sees the directory it writes into, so a silent failure cannot pass', async () => {
    // A harness that cannot see the file system is a harness that certifies
    // nothing: this asserts that the directory the other tests use really exists.
    expect((await stat(directory)).isDirectory()).toBe(true);
  });
});
