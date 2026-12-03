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

/** Maximum rename retries when Windows antivirus or indexing holds a transient lock. */
const RENAME_RETRIES = 4;

/** Base delay in milliseconds between rename retries. */
const RENAME_RETRY_BASE_MS = 25;

/**
 * Reports whether an error from `rename` is a transient lock error common on Windows.
 *
 * @param error Caught error.
 * @returns `true` for `EBUSY` or `EPERM`.
 */
function isTransientRenameError(error: unknown): boolean {
  if (typeof error !== 'object' || error === null || !('code' in error)) return false;
  const code = (error as { code?: unknown }).code;
  return code === 'EBUSY' || code === 'EPERM';
}

/**
 * Renames `source` over `target`, retrying briefly on transient Windows locks.
 *
 * @param source Temporary file path.
 * @param target Destination path.
 */
async function renameWithRetry(source: string, target: string): Promise<void> {
  for (let attempt = 0; ; attempt += 1) {
    try {
      await rename(source, target);
      return;
    } catch (error) {
      if (attempt >= RENAME_RETRIES || !isTransientRenameError(error)) throw error;
      await new Promise((resolve) => setTimeout(resolve, RENAME_RETRY_BASE_MS * (attempt + 1)));
    }
  }
}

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
  } catch (error) {
    await handle.close().catch(() => undefined);
    await rm(temporary, { force: true }).catch(() => undefined);
    throw error;
  }

  try {
    await handle.close();
    await renameWithRetry(temporary, target);
  } catch (error) {
    await rm(temporary, { force: true }).catch(() => undefined);
    throw error;
  }
}

/**
 * Reads a file as bytes, optionally enforcing a byte ceiling before loading it into memory.
 *
 * @param target Absolute path to read.
 * @param maxBytes Optional maximum file size in bytes.
 * @returns The file content as a plain `Uint8Array`.
 */
export async function readFileBytes(target: string, maxBytes?: number): Promise<Uint8Array> {
  if (maxBytes !== undefined) {
    const info = await stat(target);
    if (info.size > maxBytes) {
      throw new Error(`File rejected: ${String(info.size)} bytes exceeds the ${String(maxBytes)} byte limit`);
    }
  }
  const buffer = await readFile(target);
  if (maxBytes !== undefined && buffer.byteLength > maxBytes) {
    throw new Error(`File rejected: ${String(buffer.byteLength)} bytes exceeds the ${String(maxBytes)} byte limit`);
  }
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
 * Decodes text bytes, honouring UTF-16 BOMs first, then strict UTF-8, then Windows-1252.
 *
 * @param bytes Raw bytes of the file.
 * @returns Decoded text without its leading byte-order mark.
 */
function decodeTextBytes(bytes: Uint8Array): string {
  if (bytes.byteLength >= 2) {
    if (bytes[0] === 0xff && bytes[1] === 0xfe) {
      return new TextDecoder('utf-16le').decode(bytes);
    }
    if (bytes[0] === 0xfe && bytes[1] === 0xff) {
      return new TextDecoder('utf-16be').decode(bytes);
    }
  }
  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(bytes);
  } catch {
    return new TextDecoder('windows-1252').decode(bytes);
  }
}

/**
 * Reads a text file, working out its encoding.
 *
 * Excel writes CSV/TSV as UTF-16LE ("Unicode Text"), UTF-8 with a mark when it
 * can, or as the local ANSI code page when it cannot, so UTF-16 BOMs are checked
 * first, then a strict UTF-8 decode, then Windows-1252 as the fallback.
 *
 * @param target Absolute path to read.
 * @param maxBytes Optional maximum file size in bytes.
 * @returns The file content, without its byte-order mark.
 * @throws Error when the file cannot be read or exceeds `maxBytes`.
 */
export async function readTextFile(target: string, maxBytes?: number): Promise<string> {
  const bytes = await readFileBytes(target, maxBytes);
  return decodeTextBytes(bytes);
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
