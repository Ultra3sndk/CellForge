/**
 * Bounded ZIP decompression.
 *
 * A hostile workbook is a ZIP with hostile numbers in its central directory.
 * These tests build packages that cross each ceiling and check that they are
 * refused before the inflated payload is kept.
 */

import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import {
  ArchiveLimitError,
  MAX_COMPRESSED_BYTES,
  MAX_ZIP_ENTRIES,
  MIN_RATIO_CHECK_BYTES,
  safeUnzip,
} from '../src/archive.js';

describe('safeUnzip', () => {
  it('decompresses an ordinary workbook-shaped archive', () => {
    const bytes = zipSync({
      'xl/workbook.xml': strToU8('<workbook/>'),
      'xl/worksheets/sheet1.xml': strToU8('<worksheet/>'),
    });

    const archive = safeUnzip(bytes);
    expect(Object.keys(archive).sort()).toEqual(['xl/workbook.xml', 'xl/worksheets/sheet1.xml']);
  });

  it('refuses a package larger than the compressed ceiling', () => {
    const bytes = new Uint8Array(MAX_COMPRESSED_BYTES + 1);
    expect(() => safeUnzip(bytes)).toThrow(ArchiveLimitError);
    expect(() => safeUnzip(bytes)).toThrow(/limit/i);
  });

  it('refuses an entry that expands beyond the compression-ratio ceiling', () => {
    // Long zero runs deflate at ~1024× with fflate, above MAX_COMPRESSION_RATIO.
    const zeros = new Uint8Array(Math.max(MIN_RATIO_CHECK_BYTES, 16 * 1024 * 1024)).fill(0);
    const bytes = zipSync({ 'xl/workbook.xml': zeros }, { level: 9 });

    expect(() => safeUnzip(bytes)).toThrow(ArchiveLimitError);
    expect(() => safeUnzip(bytes)).toThrow(/expands/i);
  });

  it('refuses a package that declares too many entries', () => {
    const entries: Record<string, Uint8Array> = {};
    for (let index = 0; index < MAX_ZIP_ENTRIES + 1; index += 1) {
      entries[`part-${String(index)}.xml`] = strToU8('x');
    }
    const bytes = zipSync(entries);

    expect(() => safeUnzip(bytes)).toThrow(ArchiveLimitError);
    expect(() => safeUnzip(bytes)).toThrow(/entries/i);
  });

  it('still honours an outer filter after the ceilings pass', () => {
    const bytes = zipSync({
      'xl/workbook.xml': strToU8('<workbook/>'),
      'xl/worksheets/sheet1.xml': strToU8('<worksheet/>'),
    });

    const archive = safeUnzip(bytes, { filter: (file) => file.name === 'xl/workbook.xml' });
    expect(Object.keys(archive)).toEqual(['xl/workbook.xml']);
  });
});
