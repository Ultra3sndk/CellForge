/**
 * Helpers shared by the `xlsx-io` tests.
 *
 * The test runner only collects `*.test.ts`, so this module is not a test file
 * itself; it exists so that reading a part out of a written archive is written
 * once rather than in every suite that needs it.
 */

import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

/**
 * Reads one part out of a written archive.
 *
 * @param bytes Archive content.
 * @param name Entry name.
 * @returns The entry decoded as text.
 * @throws Error when the archive does not hold that entry.
 */
export function partOf(bytes: Uint8Array, name: string): string {
  const archive = unzipSync(bytes, { filter: (file) => file.name === name });
  const part = archive[name];
  if (part === undefined) throw new Error(`Missing part: ${name}`);
  return strFromU8(part);
}

/**
 * Rewrites one part of a written archive.
 *
 * This is how a test states "here is what Excel would have handed us": the
 * writer cannot produce a feature the model has no representation for, so the
 * fixture is built by putting that feature into a file this project wrote.
 *
 * @param bytes Archive to edit.
 * @param name Entry name.
 * @param mutate Transformation applied to the part.
 * @returns The edited archive.
 * @throws Error when the archive does not hold that entry.
 */
export function withPart(bytes: Uint8Array, name: string, mutate: (part: string) => string): Uint8Array {
  const archive = unzipSync(bytes);
  const part = archive[name];
  if (part === undefined) throw new Error(`Missing part: ${name}`);
  archive[name] = strToU8(mutate(strFromU8(part)));
  return zipSync(archive);
}

/**
 * Adds or replaces entries in a written archive.
 *
 * A fixture that holds a chart or an image cannot be produced by the writer —
 * that is the whole point of preserving them — so the entry is put in place
 * directly.
 *
 * @param bytes Archive to edit.
 * @param entries Entries to add or replace.
 * @returns The edited archive.
 */
export function withEntries(bytes: Uint8Array, entries: Readonly<Record<string, Uint8Array>>): Uint8Array {
  const archive: Record<string, Uint8Array> = { ...unzipSync(bytes) };
  for (const [name, content] of Object.entries(entries)) archive[name] = content;
  return zipSync(archive);
}
