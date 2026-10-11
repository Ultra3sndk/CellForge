/**
 * File primitives for the main process.
 *
 * Saving a workbook must never leave a half-written file behind: a spreadsheet
 * is often the only copy of the data, and a crash or a full disk in the middle
 * of a write would destroy it. Every write therefore goes to a temporary file in
 * the same directory, is flushed to disk, and only then replaces the target.
 */

import { mkdir, open, readFile, rename, rm, stat } from 'node:fs/promises';
import path from 'node:path';

/**
 * Counter making temporary names unique within a process.
 *
 * Two writes to the same target can start in the same millisecond — a window
 * being resized saves its geometry on every event — and a shared name would make
 * one of them rename a file the other already moved.
 */
let temporaryCounter = 0;

/**
 * Writes bytes so that the target is either the old file or the complete new one.
 *
 * @param target Absolute path to replace.
 * @param bytes Content to write.
 * @throws Error when the directory cannot be created or the replace fails; in
 *   that case the temporary file is removed and the previous target is intact.
 */
export async function writeFileAtomic(target: string, bytes: Uint8Array): Promise<void> {
  const directory = path.dirname(target);
  await mkdir(directory, { recursive: true });
  temporaryCounter += 1;
  const temporary = path.join(
    directory,
    `.${path.basename(target)}.${process.pid.toString(36)}${temporaryCounter.toString(36)}${Date.now().toString(36)}.tmp`,
  );

  const handle = await open(temporary, 'w');
  try {
    await handle.writeFile(bytes);
    // Without this, a power loss can leave a renamed but empty file.
    await handle.sync();
  } finally {
    await handle.close();
  }

  try {
    await rename(temporary, target);
  } catch (error) {
    await rm(temporary, { force: true });
    throw error;
  }
}

/**
 * Reads a file as bytes.
 *
 * @param target Absolute path to read.
 * @returns The file content.
 */
export async function readFileBytes(target: string): Promise<Uint8Array> {
  const buffer = await readFile(target);
  return new Uint8Array(buffer.buffer, buffer.byteOffset, buffer.byteLength);
}

/**
 * Tests whether a path exists and is a regular file.
 *
 * @param target Path to test.
 * @returns `true` when the path can be read as a file.
 */
export async function isReadableFile(target: string): Promise<boolean> {
  try {
    const info = await stat(target);
    return info.isFile();
  } catch {
    return false;
  }
}

/** Byte-order mark a UTF-8 text file starts with. */
const BYTE_ORDER_MARK = '\uFEFF';

/**
 * Reads a text file, working out its encoding.
 *
 * Excel writes CSV as UTF-8 with a mark when it can and as the local ANSI code
 * page when it cannot, so a strict UTF-8 decode is tried first and the Western
 * European code page is the fallback. Guessing wrong would turn accents into
 * mojibake, which is why the strict attempt comes first.
 *
 * The mark itself is removed by the decoder, which is the point of asking for a
 * decoder rather than reading the bytes by hand: an earlier version stripped it
 * afterwards, which never did anything, and a test now pins the behaviour that
 * line was pretending to provide.
 *
 * @param target Absolute path to read.
 * @returns The file content, without its byte-order mark.
 * @throws Error when the file cannot be read.
 */
export async function readTextFile(target: string): Promise<string> {
  const bytes = await readFileBytes(target);
  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(bytes);
  } catch {
    return new TextDecoder('windows-1252').decode(bytes);
  }
}

/**
 * Writes a text file Excel will read back correctly.
 *
 * The mark is what tells Excel the bytes are UTF-8; without it, a file with
 * accents opens as mojibake on a French system.
 *
 * @param target Absolute path to replace.
 * @param text Content to write.
 */
export async function writeTextFile(target: string, text: string): Promise<void> {
  await writeFileAtomic(target, new TextEncoder().encode(BYTE_ORDER_MARK + text));
}
