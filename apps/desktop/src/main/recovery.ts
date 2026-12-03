/**
 * Crash recovery journal.
 *
 * The renderer owns the document — the model lives there, and so does the
 * writer — so the main process cannot autosave on its own: the renderer hands it
 * bytes, and this module keeps the newest copy where a fresh launch can find it.
 * The journal lives in the application's own data directory rather than beside
 * the document, which may sit on a read-only share or a removable disk.
 *
 * A journal is written in two steps, the bytes first and the manifest that names
 * them second. The reverse order would let a crash leave a manifest describing a
 * file that was never written, which is a recovery that lies; this order can
 * only leave an unreferenced file behind, and the next write collects it.
 *
 * Operations targeting the same directory are serialized so an in-flight
 * autosave cannot race with a clear or leave orphan journals behind.
 *
 * Nothing here imports Electron: the directory is a parameter, which is what
 * makes the whole module testable with a temporary folder.
 */

import { mkdir, readdir, readFile, rm } from 'node:fs/promises';
import path from 'node:path';

import { readFileBytes, writeFileAtomic } from './files.js';
import { MAX_IPC_BYTES } from './ipc-limits.js';

/** What a journal says about the document it holds. */
export interface RecoveryEntry {
  /** File name of the journal inside the recovery directory. */
  file: string;
  /** Path the document was last saved to, when it had one. */
  documentPath?: string;
  /** Base name shown to the user. */
  name: string;
  /** When the copy was taken, ISO 8601. */
  savedAt: string;
}

/** A journal and the content it holds. */
export interface RecoveredDocument {
  entry: RecoveryEntry;
  bytes: Uint8Array;
}

/** Name of the manifest inside the recovery directory. */
const MANIFEST = 'recovery.json';

/** Pattern matching journal files created by {@link writeRecovery}. */
const JOURNAL_FILE_PATTERN = /^recovery-.*\.xlsx$/;

/** Per-directory promise tails serializing journal mutations and reads. */
const directoryQueues = new Map<string, Promise<void>>();

/**
 * Runs an operation sequentially with respect to other operations on the same
 * recovery directory.
 *
 * @param directory Recovery directory.
 * @param operation Async work to execute exclusively for `directory`.
 * @returns The operation's result.
 */
async function serialized<T>(directory: string, operation: () => Promise<T>): Promise<T> {
  const key = path.resolve(directory);
  const previous = directoryQueues.get(key) ?? Promise.resolve();
  let release!: () => void;
  const current = new Promise<void>((resolve) => {
    release = resolve;
  });
  const tail = previous.then(() => current);
  directoryQueues.set(key, tail);

  await previous;
  try {
    return await operation();
  } finally {
    release();
    if (directoryQueues.get(key) === tail) directoryQueues.delete(key);
  }
}

/**
 * Resolves the manifest path.
 *
 * @param directory Recovery directory.
 * @returns Absolute path of the manifest.
 */
function manifestPath(directory: string): string {
  return path.join(directory, MANIFEST);
}

/**
 * Reports whether a manifest file name is a plain basename with no traversal.
 *
 * @param file Candidate `entry.file` value.
 * @returns `true` when the value is a single path segment.
 */
export function isRecoveryFileName(file: string): boolean {
  if (file === '' || file === '.' || file === '..') return false;
  if (file.includes('\0') || file.includes('/') || file.includes('\\')) return false;
  return path.basename(file) === file;
}

/**
 * Resolves a journal file inside the recovery directory, or refuses it.
 *
 * A crafted manifest must not read or delete a file outside the recovery folder,
 * nor point to the recovery directory itself.
 *
 * @param directory Recovery directory.
 * @param file Manifest file name.
 * @returns Absolute path inside `directory`, or `undefined` when the name escapes it.
 */
export function confinedRecoveryPath(directory: string, file: string): string | undefined {
  if (!isRecoveryFileName(file)) return undefined;
  const root = path.resolve(directory);
  const resolved = path.resolve(root, path.basename(file));
  const prefix = root.endsWith(path.sep) ? root : root + path.sep;
  if (!resolved.startsWith(prefix)) return undefined;
  return resolved;
}

/**
 * Validates a parsed manifest.
 *
 * A file written by an older version, or edited by hand, must not be trusted:
 * a recovery built on a malformed entry would either fail or, worse, point at
 * the wrong document.
 *
 * @param value Parsed value.
 * @returns The entry, or `undefined` when it is not one.
 */
function asEntry(value: unknown): RecoveryEntry | undefined {
  if (typeof value !== 'object' || value === null) return undefined;
  const candidate = value as Record<string, unknown>;
  if (typeof candidate.file !== 'string' || !isRecoveryFileName(candidate.file)) return undefined;
  if (typeof candidate.name !== 'string') return undefined;
  if (typeof candidate.savedAt !== 'string') return undefined;
  if (candidate.documentPath !== undefined && typeof candidate.documentPath !== 'string') return undefined;
  return {
    file: candidate.file,
    name: candidate.name,
    savedAt: candidate.savedAt,
    ...(candidate.documentPath === undefined ? {} : { documentPath: candidate.documentPath }),
  };
}

/**
 * Reads and validates the manifest.
 *
 * @param directory Recovery directory.
 * @returns The entry, or `undefined` when there is none or it is unreadable.
 */
async function readManifest(directory: string): Promise<RecoveryEntry | undefined> {
  try {
    const bytes = await readFile(manifestPath(directory));
    return asEntry(JSON.parse(new TextDecoder().decode(bytes)));
  } catch {
    return undefined;
  }
}

/**
 * Removes a file, tolerating its absence.
 *
 * @param target Absolute path to remove.
 */
async function remove(target: string): Promise<void> {
  try {
    await rm(target, { force: true });
  } catch {
    // A journal that cannot be removed is litter, not a failure: the next write
    // replaces the manifest, and only the manifest decides what is recovered.
  }
}

/**
 * Collects every unreferenced `recovery-*.xlsx` file left behind in `directory`.
 *
 * @param directory Recovery directory.
 * @param keepFile Active journal file name to keep, or `undefined` to remove all.
 */
async function collectOrphanJournals(directory: string, keepFile: string | undefined): Promise<void> {
  let entries: string[];
  try {
    entries = await readdir(directory);
  } catch {
    return;
  }
  for (const name of entries) {
    if (name === keepFile || !JOURNAL_FILE_PATTERN.test(name)) continue;
    const orphan = confinedRecoveryPath(directory, name);
    if (orphan !== undefined) await remove(orphan);
  }
}

/**
 * Writes a recovery copy of a document.
 *
 * @param directory Recovery directory.
 * @param document Content to keep, and what the user should see about it.
 */
export async function writeRecovery(
  directory: string,
  document: { documentPath?: string; name: string; bytes: Uint8Array; savedAt?: string },
): Promise<void> {
  return serialized(directory, async () => {
    await mkdir(directory, { recursive: true });
    const previous = await readManifest(directory);

    // A name of its own per copy: the manifest is replaced after the bytes exist,
    // never before, so a crash leaves the previous recovery intact.
    const file = `recovery-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 8)}.xlsx`;
    await writeFileAtomic(path.join(directory, file), document.bytes);

    const entry: RecoveryEntry = {
      file,
      name: document.name,
      savedAt: document.savedAt ?? new Date().toISOString(),
      ...(document.documentPath === undefined ? {} : { documentPath: document.documentPath }),
    };
    await writeFileAtomic(manifestPath(directory), new TextEncoder().encode(JSON.stringify(entry, null, 2)));

    if (previous !== undefined && previous.file !== file) {
      const previousPath = confinedRecoveryPath(directory, previous.file);
      if (previousPath !== undefined) await remove(previousPath);
    }
    await collectOrphanJournals(directory, file);
  });
}

/**
 * Reads the recovery copy, when there is one.
 *
 * A manifest whose journal file has gone (or exceeds `maxBytes`) is reported as
 * no recovery rather than as an error, and is left in place: deleting it would
 * turn a transient read failure into the loss of the very thing this module
 * exists to keep.
 *
 * @param directory Recovery directory.
 * @param maxBytes Optional byte ceiling (defaults to {@link MAX_IPC_BYTES}).
 * @returns The recovered document, or `undefined` when there is none.
 */
export async function readRecovery(
  directory: string,
  maxBytes: number = MAX_IPC_BYTES,
): Promise<RecoveredDocument | undefined> {
  return serialized(directory, async () => {
    const entry = await readManifest(directory);
    if (entry === undefined) return undefined;
    const target = confinedRecoveryPath(directory, entry.file);
    if (target === undefined) return undefined;
    try {
      const bytes = await readFileBytes(target, maxBytes);
      return { entry, bytes };
    } catch {
      return undefined;
    }
  });
}

/**
 * Forgets the recovery copy and any orphan journal files in `directory`.
 *
 * Called once the document is safely on disk, and when the user discards it.
 *
 * @param directory Recovery directory.
 */
export async function clearRecovery(directory: string): Promise<void> {
  return serialized(directory, async () => {
    const entry = await readManifest(directory);
    await remove(manifestPath(directory));
    if (entry !== undefined) {
      const target = confinedRecoveryPath(directory, entry.file);
      if (target !== undefined) await remove(target);
    }
    await collectOrphanJournals(directory, undefined);
  });
}
