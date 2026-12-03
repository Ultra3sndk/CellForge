/**
 * IPC payload size ceilings.
 *
 * Save and autosave hand arbitrary byte arrays to the main process; these tests
 * pin the rejection of oversized payloads without touching the disk.
 */

import { describe, expect, it } from 'vitest';

import { isWithinIpcLimit, MAX_IPC_BYTES, requireIpcBytes, requireIpcText } from '../src/main/ipc-limits.js';

describe('IPC size limits', () => {
  it('accepts an empty payload and one at the ceiling', () => {
    expect(isWithinIpcLimit(new Uint8Array(0))).toBe(true);
    expect(isWithinIpcLimit(new Uint8Array(MAX_IPC_BYTES))).toBe(true);
    expect(requireIpcBytes(new Uint8Array(16))).toHaveLength(16);
  });

  it('rejects a payload above the ceiling and a non-byte value', () => {
    expect(isWithinIpcLimit(new Uint8Array(MAX_IPC_BYTES + 1))).toBe(false);
    expect(() => requireIpcBytes(new Uint8Array(MAX_IPC_BYTES + 1))).toThrow(/exceeds/i);
    expect(() => requireIpcBytes('pas des octets')).toThrow(/Uint8Array/i);
    expect(isWithinIpcLimit(null)).toBe(false);
  });

  it('rejects a non-string CSV export and accepts a short one', () => {
    expect(requireIpcText('a;b\n')).toBe('a;b\n');
    expect(() => requireIpcText(1)).toThrow(/string/i);
  });

  it('rejects text exceeding the UTF-8 byte ceiling (including multi-byte characters)', () => {
    // 3-byte UTF-8 character (`€`): 4 chars = 12 UTF-8 bytes.
    expect(requireIpcText('€€€€', 12)).toBe('€€€€');
    expect(() => requireIpcText('€€€€', 11)).toThrow(/exceeds/i);
    // Default MAX_IPC_BYTES ceiling: 100 MiB + 1 byte of ASCII.
    expect(() => requireIpcText('a'.repeat(MAX_IPC_BYTES + 1))).toThrow(/exceeds/i);
  });
});
