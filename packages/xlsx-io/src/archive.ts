/**
 * Bounded ZIP decompression for workbook packages.
 *
 * A hostile `.xlsx` is a ZIP archive. Without ceilings on the compressed size,
 * the declared uncompressed total, the entry count, and the expansion ratio,
 * opening one document can exhaust memory. Every reader in this package goes
 * through {@link safeUnzip} so those ceilings stay in one place.
 */

import { unzipSync, type UnzipFileFilter, type Unzipped } from 'fflate';

/** Largest compressed package accepted, in bytes (80 MiB). */
export const MAX_COMPRESSED_BYTES = 80 * 1024 * 1024;

/** Largest total of declared uncompressed entry sizes, in bytes (200 MiB). */
export const MAX_UNCOMPRESSED_BYTES = 200 * 1024 * 1024;

/** Largest single entry once expanded, in bytes (100 MiB). */
export const MAX_ENTRY_BYTES = 100 * 1024 * 1024;

/** Most ZIP entries a workbook package may declare. */
export const MAX_ZIP_ENTRIES = 10_000;

/**
 * Highest accepted expansion ratio for a single compressed entry.
 *
 * Real workbook parts (especially pivot-cache XML) compress extremely well —
 * well above 100× — so this tripwire sits just under the ~1024× plateau that
 * deflate reaches on long zero runs. Absolute ceilings on compressed,
 * uncompressed, and per-entry sizes do the real memory bounding. Stored
 * entries (`compression === 0`) are checked by size alone.
 */
export const MAX_COMPRESSION_RATIO = 900;

/** Below this expanded size, the ratio tripwire is skipped (headers dominate). */
export const MIN_RATIO_CHECK_BYTES = 1024 * 1024;

/** Error thrown when a package exceeds a decompression ceiling. */
export class ArchiveLimitError extends Error {
  override readonly name = 'ArchiveLimitError';

  /**
   * @param message Human-readable reason.
   */
  constructor(message: string) {
    super(message);
  }
}

/**
 * Options accepted by {@link safeUnzip}.
 */
export interface SafeUnzipOptions {
  /** Optional filter forwarded to fflate after the ceilings are checked. */
  filter?: UnzipFileFilter;
}

/**
 * Decompresses a workbook ZIP, refusing packages that look like zip bombs.
 *
 * Ceilings are enforced from the central-directory metadata *before* an entry
 * is inflated, so a hostile archive is rejected without allocating its payload.
 *
 * @param bytes Compressed package.
 * @param options Optional entry filter.
 * @returns Decompressed entries that passed the filter.
 * @throws {ArchiveLimitError} When a ceiling is exceeded.
 */
export function safeUnzip(bytes: Uint8Array, options: SafeUnzipOptions = {}): Unzipped {
  if (bytes.byteLength > MAX_COMPRESSED_BYTES) {
    throw new ArchiveLimitError(
      `Workbook archive is ${String(bytes.byteLength)} bytes; the limit is ${String(MAX_COMPRESSED_BYTES)}`,
    );
  }

  let entries = 0;
  let uncompressedTotal = 0;
  const outerFilter = options.filter;

  return unzipSync(bytes, {
    filter: (file) => {
      entries += 1;
      if (entries > MAX_ZIP_ENTRIES) {
        throw new ArchiveLimitError(
          `Workbook archive declares more than ${String(MAX_ZIP_ENTRIES)} entries`,
        );
      }
      if (file.originalSize > MAX_ENTRY_BYTES) {
        throw new ArchiveLimitError(
          `Workbook entry "${file.name}" expands to ${String(file.originalSize)} bytes; the limit is ${String(MAX_ENTRY_BYTES)}`,
        );
      }
      uncompressedTotal += file.originalSize;
      if (uncompressedTotal > MAX_UNCOMPRESSED_BYTES) {
        throw new ArchiveLimitError(
          `Workbook archive expands to more than ${String(MAX_UNCOMPRESSED_BYTES)} bytes`,
        );
      }
      if (
        file.compression !== 0 &&
        file.size > 0 &&
        file.originalSize >= MIN_RATIO_CHECK_BYTES &&
        file.originalSize / file.size > MAX_COMPRESSION_RATIO
      ) {
        throw new ArchiveLimitError(
          `Workbook entry "${file.name}" expands by more than ${String(MAX_COMPRESSION_RATIO)}×`,
        );
      }
      return outerFilter === undefined ? true : outerFilter(file);
    },
  });
}
