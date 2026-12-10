/**
 * Portable ECMA-376 password-encrypted `.xlsx` (OLE2 / CFB + Agile & Standard
 * Encryption) reader and writer.
 *
 * Zero `node:*` imports: runs identically in Node 22, Electron main/renderer,
 * and Web Workers using WebCrypto (`globalThis.crypto.subtle`) for AES-CBC and
 * portable FIPS 180-4 SHA-1/256/384/512 (`hash.ts`) for fast 100,000-spin key
 * derivation.
 */

import { strFromU8, strToU8 } from 'fflate';

import { hashBytes, hmacBytes, type HashAlgorithmName } from './hash.js';
import { attributeOf, findElement } from './xml-text.js';

const CFB_MAGIC = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1] as const;
const ENDOFCHAIN = 0xfffffffe;
const FREESECT = 0xffffffff;
const FATSECT = 0xfffffffd;
const DIFSECT = 0xfffffffc;
const NOSTREAM = 0xffffffff;

const BLK_VERIFIER_HASH_INPUT = Uint8Array.from([0xfe, 0xa7, 0xd2, 0x76, 0x3b, 0x4b, 0x9e, 0x79]);
const BLK_VERIFIER_HASH_VALUE = Uint8Array.from([0xd7, 0xaa, 0x0f, 0x6d, 0x30, 0x61, 0x34, 0x4e]);
const BLK_ENCRYPTED_KEY_VALUE = Uint8Array.from([0x14, 0x6e, 0x0b, 0xe7, 0xab, 0xac, 0xd0, 0xd6]);
const BLK_DATA_INTEGRITY_HMAC_KEY = Uint8Array.from([0x5f, 0xb2, 0xad, 0x01, 0x0c, 0xb9, 0xe1, 0xf6]);
const BLK_DATA_INTEGRITY_HMAC_VALUE = Uint8Array.from([0xa0, 0x67, 0x7f, 0x02, 0xb2, 0x2c, 0x84, 0x33]);

const SEGMENT_SIZE = 4096;
const AES_BLOCK = 16;
const DEFAULT_SPIN_COUNT = 100_000;
const MAX_ENCRYPTED_BYTES = 128 * 1024 * 1024;

/** Failure reason when opening an encrypted `.xlsx` workbook. */
export type EncryptedWorkbookErrorReason = 'passwordRequired' | 'invalidPassword' | 'unsupportedEncryption';

/** Typed error thrown when opening a password-protected `.xlsx` fails. */
export class EncryptedWorkbookError extends Error {
  readonly reason: EncryptedWorkbookErrorReason;

  constructor(reason: EncryptedWorkbookErrorReason, message: string) {
    super(message);
    this.name = 'EncryptedWorkbookError';
    this.reason = reason;
  }
}

/** Options accepted by {@link encryptWorkbookBytes}. */
export interface EncryptWorkbookOptions {
  /** Key derivation spin count (defaults to Excel's standard `100000`). */
  spinCount?: number;
}

/** Reports whether `bytes` starts with an OLE2 / CFB header (encrypted `.xlsx` container). */
export function isEncryptedWorkbook(bytes: Uint8Array): boolean {
  if (bytes.length < 8) return false;
  for (let i = 0; i < 8; i += 1) {
    if (bytes[i] !== CFB_MAGIC[i]) return false;
  }
  return true;
}

// ---------------------------------------------------------------------------
// Minimal OLE2 / Compound File Binary (CFB v3/v4) reader & writer
// ---------------------------------------------------------------------------

/** Reads named top-level streams from a CFB compound binary container. */
export function readCfbStreams(bytes: Uint8Array): Map<string, Uint8Array> {
  if (!isEncryptedWorkbook(bytes) || bytes.length < 512) {
    throw new EncryptedWorkbookError('unsupportedEncryption', 'Not a valid OLE2 encrypted container');
  }
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const sectorShift = view.getUint16(0x1e, true);
  const miniSectorShift = view.getUint16(0x20, true);
  const sectorSize = 1 << sectorShift;
  const miniSectorSize = 1 << miniSectorShift;
  if (sectorSize !== 512 && sectorSize !== 4096) {
    throw new EncryptedWorkbookError('unsupportedEncryption', `Unsupported CFB sector size ${sectorSize}`);
  }
  const majorVersion = view.getUint16(0x1a, true);
  const firstDirSector = view.getUint32(0x30, true);
  const miniStreamCutoff = view.getUint32(0x38, true);
  const firstMiniFatSector = view.getUint32(0x3c, true);
  const firstDifatSector = view.getUint32(0x44, true);
  const difatSectorCount = view.getUint32(0x48, true);

  const sectorOffset = (sid: number): number => (sid + 1) * sectorSize;
  const entriesPerSector = sectorSize / 4;

  // 1. Collect FAT sector ids from header inline DIFAT (109 entries) + extra DIFAT chain.
  const fatSectors: number[] = [];
  for (let i = 0; i < 109; i += 1) {
    const sid = view.getUint32(0x4c + i * 4, true);
    if (sid !== FREESECT && sid !== ENDOFCHAIN) fatSectors.push(sid);
  }
  let difatSid = firstDifatSector;
  let difatSeen = 0;
  while (difatSid !== ENDOFCHAIN && difatSid !== FREESECT && difatSeen < difatSectorCount && difatSeen < 4096) {
    const base = sectorOffset(difatSid);
    if (base + sectorSize > bytes.length) break;
    for (let i = 0; i < entriesPerSector - 1; i += 1) {
      const sid = view.getUint32(base + i * 4, true);
      if (sid !== FREESECT && sid !== ENDOFCHAIN) fatSectors.push(sid);
    }
    difatSid = view.getUint32(base + (entriesPerSector - 1) * 4, true);
    difatSeen += 1;
  }

  // 2. Build flat FAT table.
  const fat = new Uint32Array(fatSectors.length * entriesPerSector);
  for (let s = 0; s < fatSectors.length; s += 1) {
    const base = sectorOffset(fatSectors[s]!);
    if (base + sectorSize > bytes.length) continue;
    for (let i = 0; i < entriesPerSector; i += 1) {
      fat[s * entriesPerSector + i] = view.getUint32(base + i * 4, true);
    }
  }

  const readRegularChain = (startSid: number, expectedLength?: number): Uint8Array => {
    const chunks: Uint8Array[] = [];
    let sid = startSid;
    let total = 0;
    const visited = new Set<number>();
    while (sid !== ENDOFCHAIN && sid !== FREESECT && sid < fat.length && !visited.has(sid)) {
      visited.add(sid);
      const base = sectorOffset(sid);
      if (base + sectorSize > bytes.length) break;
      chunks.push(bytes.subarray(base, base + sectorSize));
      total += sectorSize;
      if (total > MAX_ENCRYPTED_BYTES) {
        throw new EncryptedWorkbookError('unsupportedEncryption', 'Encrypted stream exceeds size budget');
      }
      if (expectedLength !== undefined && total >= expectedLength) break;
      sid = fat[sid]!;
    }
    const len = expectedLength !== undefined ? Math.min(expectedLength, total) : total;
    const out = new Uint8Array(len);
    let pos = 0;
    for (const chunk of chunks) {
      const take = Math.min(chunk.length, len - pos);
      if (take <= 0) break;
      out.set(chunk.subarray(0, take), pos);
      pos += take;
    }
    return out;
  };

  // 3. Parse directory entries.
  const dirBytes = readRegularChain(firstDirSector);
  const dirView = new DataView(dirBytes.buffer, dirBytes.byteOffset, dirBytes.byteLength);
  interface DirEntry {
    name: string;
    type: number;
    startSector: number;
    size: number;
  }
  const entries: DirEntry[] = [];
  for (let offset = 0; offset + 128 <= dirBytes.length; offset += 128) {
    const type = dirBytes[offset + 66]!;
    if (type === 0) continue;
    const nameLen = dirView.getUint16(offset + 64, true);
    const charCount = Math.max(0, Math.min(32, Math.floor(nameLen / 2) - 1));
    let name = '';
    for (let c = 0; c < charCount; c += 1) {
      name += String.fromCharCode(dirView.getUint16(offset + c * 2, true));
    }
    const startSector = dirView.getUint32(offset + 116, true);
    const sizeLo = dirView.getUint32(offset + 120, true);
    const sizeHi = majorVersion >= 4 ? dirView.getUint32(offset + 124, true) : 0;
    const size = sizeHi * 0x100000000 + sizeLo;
    entries.push({ name, type, startSector, size });
  }

  // 4. MiniFAT & MiniStream (for streams smaller than miniStreamCutoff).
  const rootEntry = entries.find((e) => e.type === 5);
  const miniStream =
    rootEntry !== undefined && rootEntry.startSector !== ENDOFCHAIN && rootEntry.size > 0
      ? readRegularChain(rootEntry.startSector, rootEntry.size)
      : new Uint8Array(0);
  const miniFatRaw =
    firstMiniFatSector !== ENDOFCHAIN && firstMiniFatSector !== FREESECT
      ? readRegularChain(firstMiniFatSector)
      : new Uint8Array(0);
  const miniFatView = new DataView(miniFatRaw.buffer, miniFatRaw.byteOffset, miniFatRaw.byteLength);
  const miniFatCount = Math.floor(miniFatRaw.length / 4);
  const miniFat = new Uint32Array(miniFatCount);
  for (let i = 0; i < miniFatCount; i += 1) miniFat[i] = miniFatView.getUint32(i * 4, true);

  const readMiniChain = (startSid: number, length: number): Uint8Array => {
    const out = new Uint8Array(length);
    let sid = startSid;
    let pos = 0;
    const visited = new Set<number>();
    while (sid !== ENDOFCHAIN && sid !== FREESECT && pos < length && !visited.has(sid)) {
      visited.add(sid);
      const base = sid * miniSectorSize;
      if (base >= miniStream.length) break;
      const take = Math.min(miniSectorSize, length - pos, miniStream.length - base);
      out.set(miniStream.subarray(base, base + take), pos);
      pos += take;
      sid = sid < miniFat.length ? miniFat[sid]! : ENDOFCHAIN;
    }
    return out;
  };

  const result = new Map<string, Uint8Array>();
  for (const entry of entries) {
    if (entry.type !== 2) continue;
    const stream =
      entry.size < miniStreamCutoff
        ? readMiniChain(entry.startSector, entry.size)
        : readRegularChain(entry.startSector, entry.size);
    result.set(entry.name, stream);
  }
  return result;
}

/** Packs named streams into a valid OLE2 / CFB v3 compound binary container. */
export function writeCfbStreams(streams: ReadonlyArray<{ name: string; data: Uint8Array }>): Uint8Array {
  const sectorSize = 512;
  const miniSectorSize = 64;
  const miniCutoff = 4096;
  const entriesPerFat = sectorSize / 4;

  // Separate mini-stream payloads (< 4096 bytes) from regular payloads (>= 4096 bytes).
  const miniChunks: Uint8Array[] = [];
  const miniFatEntries: number[] = [];
  const streamMeta = streams.map((s) => ({
    name: s.name,
    data: s.data,
    isMini: s.data.length < miniCutoff,
    startSector: ENDOFCHAIN,
  }));

  for (const meta of streamMeta) {
    if (!meta.isMini || meta.data.length === 0) continue;
    const count = Math.ceil(meta.data.length / miniSectorSize);
    meta.startSector = miniFatEntries.length;
    for (let i = 0; i < count; i += 1) {
      const slice = new Uint8Array(miniSectorSize);
      const start = i * miniSectorSize;
      slice.set(meta.data.subarray(start, Math.min(meta.data.length, start + miniSectorSize)), 0);
      miniChunks.push(slice);
      miniFatEntries.push(i === count - 1 ? ENDOFCHAIN : miniFatEntries.length + 1);
    }
  }

  const miniStreamBytes = new Uint8Array(miniChunks.length * miniSectorSize);
  for (let i = 0; i < miniChunks.length; i += 1) {
    miniStreamBytes.set(miniChunks[i]!, i * miniSectorSize);
  }

  // Regular sectors allocation:
  // [dir sectors] [miniFat sectors] [miniStream sectors] [regular stream sectors] [fat sectors] [difat sectors]
  const sectors: Uint8Array[] = [];
  const fat: number[] = [];

  const allocChain = (data: Uint8Array): number => {
    if (data.length === 0) return ENDOFCHAIN;
    const count = Math.ceil(data.length / sectorSize);
    const startSid = sectors.length;
    for (let i = 0; i < count; i += 1) {
      const sec = new Uint8Array(sectorSize);
      const start = i * sectorSize;
      sec.set(data.subarray(start, Math.min(data.length, start + sectorSize)), 0);
      sectors.push(sec);
      fat.push(i === count - 1 ? ENDOFCHAIN : sectors.length);
    }
    return startSid;
  };

  // Directory sector(s): 1 root + streamMeta.length entries (4 entries per 512B sector).
  const dirEntryCount = 1 + streamMeta.length;
  const dirSectorCount = Math.ceil(dirEntryCount / 4);
  const firstDirSector = sectors.length;
  const dirBytes = new Uint8Array(dirSectorCount * sectorSize);
  allocChain(dirBytes);

  // MiniFAT sectors.
  let firstMiniFatSector = ENDOFCHAIN;
  let miniFatSectorCount = 0;
  if (miniFatEntries.length > 0) {
    miniFatSectorCount = Math.ceil((miniFatEntries.length * 4) / sectorSize);
    const mfBytes = new Uint8Array(miniFatSectorCount * sectorSize);
    const mfView = new DataView(mfBytes.buffer);
    for (let i = 0; i < miniFatSectorCount * entriesPerFat; i += 1) {
      mfView.setUint32(i * 4, i < miniFatEntries.length ? miniFatEntries[i]! : FREESECT, true);
    }
    firstMiniFatSector = allocChain(mfBytes);
  }

  // Root Entry MiniStream sectors.
  const rootStartSector = allocChain(miniStreamBytes);

  // Regular stream payloads.
  for (const meta of streamMeta) {
    if (!meta.isMini) meta.startSector = allocChain(meta.data);
  }

  // Write Directory entries (sorted by CFB red-black order: length first, then case-insensitive).
  const sortedIndices = streamMeta
    .map((_, idx) => idx)
    .sort((a, b) => {
      const na = streamMeta[a]!.name;
      const nb = streamMeta[b]!.name;
      return na.length - nb.length || na.toUpperCase().localeCompare(nb.toUpperCase());
    });

  const writeDirEntry = (
    slot: number,
    name: string,
    type: number,
    color: number,
    left: number,
    right: number,
    child: number,
    startSector: number,
    size: number,
  ): void => {
    const secIdx = firstDirSector + Math.floor(slot / 4);
    const offset = (slot % 4) * 128;
    const sec = sectors[secIdx]!;
    const v = new DataView(sec.buffer, sec.byteOffset, sec.byteLength);
    for (let i = 0; i < name.length && i < 31; i += 1) {
      v.setUint16(offset + i * 2, name.charCodeAt(i), true);
    }
    v.setUint16(offset + 64, (Math.min(name.length, 31) + 1) * 2, true);
    sec[offset + 66] = type;
    sec[offset + 67] = color;
    v.setUint32(offset + 68, left, true);
    v.setUint32(offset + 72, right, true);
    v.setUint32(offset + 76, child, true);
    v.setUint32(offset + 116, startSector, true);
    v.setUint32(offset + 120, size >>> 0, true);
  };

  // Build balanced binary tree over sortedIndices for Root's child tree.
  const treeLeft = new Array<number>(streamMeta.length).fill(NOSTREAM);
  const treeRight = new Array<number>(streamMeta.length).fill(NOSTREAM);
  const buildTree = (lo: number, hi: number): number => {
    if (lo > hi) return NOSTREAM;
    const mid = (lo + hi) >> 1;
    const slot = sortedIndices[mid]! + 1;
    treeLeft[sortedIndices[mid]!] = buildTree(lo, mid - 1);
    treeRight[sortedIndices[mid]!] = buildTree(mid + 1, hi);
    return slot;
  };
  const rootChild = buildTree(0, sortedIndices.length - 1);

  writeDirEntry(0, 'Root Entry', 5, 1, NOSTREAM, NOSTREAM, rootChild, rootStartSector, miniStreamBytes.length);
  for (let i = 0; i < streamMeta.length; i += 1) {
    const meta = streamMeta[i]!;
    writeDirEntry(
      i + 1,
      meta.name,
      2,
      1,
      treeLeft[i]!,
      treeRight[i]!,
      NOSTREAM,
      meta.startSector,
      meta.data.length,
    );
  }

  // Compute FAT + DIFAT sector counts iteratively until fixed point.
  const dataSectorCount = sectors.length;
  let fatSectorCount = Math.max(1, Math.ceil((dataSectorCount + 1) / entriesPerFat));
  let difatSectorCount = 0;
  for (let iter = 0; iter < 8; iter += 1) {
    const extraFat = Math.max(0, fatSectorCount - 109);
    difatSectorCount = extraFat === 0 ? 0 : Math.ceil(extraFat / (entriesPerFat - 1));
    const total = dataSectorCount + fatSectorCount + difatSectorCount;
    const neededFat = Math.max(1, Math.ceil(total / entriesPerFat));
    if (neededFat === fatSectorCount) break;
    fatSectorCount = neededFat;
  }

  const fatSectorIds: number[] = [];
  for (let i = 0; i < fatSectorCount; i += 1) {
    fatSectorIds.push(sectors.length + i);
    fat.push(FATSECT);
  }
  const difatSectorIds: number[] = [];
  for (let i = 0; i < difatSectorCount; i += 1) {
    difatSectorIds.push(sectors.length + fatSectorCount + i);
    fat.push(DIFSECT);
  }

  // Materialize FAT sectors.
  for (let f = 0; f < fatSectorCount; f += 1) {
    const sec = new Uint8Array(sectorSize);
    const v = new DataView(sec.buffer);
    for (let i = 0; i < entriesPerFat; i += 1) {
      const idx = f * entriesPerFat + i;
      v.setUint32(i * 4, idx < fat.length ? fat[idx]! : FREESECT, true);
    }
    sectors.push(sec);
  }

  // Materialize DIFAT sectors (when > 109 FAT sectors).
  for (let d = 0; d < difatSectorCount; d += 1) {
    const sec = new Uint8Array(sectorSize);
    const v = new DataView(sec.buffer);
    const base = 109 + d * (entriesPerFat - 1);
    for (let i = 0; i < entriesPerFat - 1; i += 1) {
      const idx = base + i;
      v.setUint32(i * 4, idx < fatSectorIds.length ? fatSectorIds[idx]! : FREESECT, true);
    }
    v.setUint32(
      (entriesPerFat - 1) * 4,
      d + 1 < difatSectorIds.length ? difatSectorIds[d + 1]! : ENDOFCHAIN,
      true,
    );
    sectors.push(sec);
  }

  // Assemble header (512 bytes) + all sectors.
  const out = new Uint8Array((1 + sectors.length) * sectorSize);
  const hv = new DataView(out.buffer);
  for (let i = 0; i < 8; i += 1) out[i] = CFB_MAGIC[i]!;
  hv.setUint16(0x18, 0x003e, true); // minor version
  hv.setUint16(0x1a, 0x0003, true); // major version 3
  hv.setUint16(0x1c, 0xfffe, true); // little-endian BOM
  hv.setUint16(0x1e, 9, true); // sector shift 512
  hv.setUint16(0x20, 6, true); // mini sector shift 64
  hv.setUint32(0x2c, fatSectorCount, true);
  hv.setUint32(0x30, firstDirSector, true);
  hv.setUint32(0x38, miniCutoff, true);
  hv.setUint32(0x3c, firstMiniFatSector, true);
  hv.setUint32(0x40, miniFatSectorCount, true);
  hv.setUint32(0x44, difatSectorIds.length > 0 ? difatSectorIds[0]! : ENDOFCHAIN, true);
  hv.setUint32(0x48, difatSectorCount, true);
  for (let i = 0; i < 109; i += 1) {
    hv.setUint32(0x4c + i * 4, i < fatSectorIds.length ? fatSectorIds[i]! : FREESECT, true);
  }
  for (let i = 0; i < sectors.length; i += 1) {
    out.set(sectors[i]!, (i + 1) * sectorSize);
  }
  return out;
}

// ---------------------------------------------------------------------------
// Portable WebCrypto AES helpers (raw no-padding CBC & ECB via WebCrypto)
// ---------------------------------------------------------------------------

function toArrayBuffer(bytes: Uint8Array): ArrayBuffer {
  const copy = new ArrayBuffer(bytes.byteLength);
  new Uint8Array(copy).set(bytes);
  return copy;
}

interface AesKeyHandle {
  readonly type: string;
}

interface SubtleCryptoLike {
  importKey(
    format: 'raw',
    keyData: ArrayBuffer,
    algorithm: { name: 'AES-CBC' },
    extractable: boolean,
    keyUsages: readonly ('encrypt' | 'decrypt')[],
  ): Promise<AesKeyHandle>;
  encrypt(algorithm: { name: 'AES-CBC'; iv: ArrayBuffer }, key: AesKeyHandle, data: ArrayBuffer): Promise<ArrayBuffer>;
  decrypt(algorithm: { name: 'AES-CBC'; iv: ArrayBuffer }, key: AesKeyHandle, data: ArrayBuffer): Promise<ArrayBuffer>;
}

interface CryptoLike {
  readonly subtle: SubtleCryptoLike;
  getRandomValues<T extends ArrayBufferView>(array: T): T;
}

function getCrypto(): CryptoLike {
  const c = (globalThis as unknown as { crypto?: CryptoLike }).crypto;
  if (c === undefined || c.subtle === undefined) {
    throw new EncryptedWorkbookError('unsupportedEncryption', 'WebCrypto API is not available');
  }
  return c;
}

async function importAesCbcKey(rawKey: Uint8Array): Promise<AesKeyHandle> {
  return getCrypto().subtle.importKey('raw', toArrayBuffer(rawKey), { name: 'AES-CBC' }, false, ['encrypt', 'decrypt']);
}

/** Raw (no-padding) AES-CBC encryption; `plaintext.length` must be a multiple of 16. */
async function aesCbcEncryptRaw(key: AesKeyHandle, iv: Uint8Array, plaintext: Uint8Array): Promise<Uint8Array> {
  if (plaintext.length === 0) return new Uint8Array(0);
  const padded = await getCrypto().subtle.encrypt(
    { name: 'AES-CBC', iv: toArrayBuffer(iv) },
    key,
    toArrayBuffer(plaintext),
  );
  // WebCrypto appends a full 16-byte PKCS#7 block when input is block-aligned; drop it.
  return new Uint8Array(padded, 0, plaintext.length);
}

/** Raw (no-padding) AES-CBC decryption; `ciphertext.length` must be a multiple of 16. */
async function aesCbcDecryptRaw(key: AesKeyHandle, iv: Uint8Array, ciphertext: Uint8Array): Promise<Uint8Array> {
  if (ciphertext.length === 0) return new Uint8Array(0);
  const lastBlock = ciphertext.subarray(ciphertext.length - AES_BLOCK);
  const padBlock = new Uint8Array(AES_BLOCK).fill(AES_BLOCK);
  const synthTail = await getCrypto().subtle.encrypt(
    { name: 'AES-CBC', iv: toArrayBuffer(lastBlock) },
    key,
    toArrayBuffer(padBlock),
  );
  const extended = new Uint8Array(ciphertext.length + AES_BLOCK);
  extended.set(ciphertext, 0);
  extended.set(new Uint8Array(synthTail, 0, AES_BLOCK), ciphertext.length);
  const plain = await getCrypto().subtle.decrypt(
    { name: 'AES-CBC', iv: toArrayBuffer(iv) },
    key,
    toArrayBuffer(extended),
  );
  return new Uint8Array(plain);
}

/** Raw AES-ECB decryption built from single-block AES-CBC(IV=0). */
async function aesEcbDecryptRaw(key: AesKeyHandle, ciphertext: Uint8Array): Promise<Uint8Array> {
  const zeroIv = new Uint8Array(AES_BLOCK);
  const out = new Uint8Array(ciphertext.length);
  for (let offset = 0; offset + AES_BLOCK <= ciphertext.length; offset += AES_BLOCK) {
    const plain = await aesCbcDecryptRaw(key, zeroIv, ciphertext.subarray(offset, offset + AES_BLOCK));
    out.set(plain, offset);
  }
  return out;
}

// ---------------------------------------------------------------------------
// Base64, UTF-16LE, constant-time compare, key derivation
// ---------------------------------------------------------------------------

function base64Encode(bytes: Uint8Array): string {
  let binary = '';
  for (let i = 0; i < bytes.length; i += 1) binary += String.fromCharCode(bytes[i]!);
  return btoa(binary);
}

function base64Decode(text: string): Uint8Array {
  const binary = atob(text.replace(/\s+/g, ''));
  const out = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i += 1) out[i] = binary.charCodeAt(i);
  return out;
}

function passwordToUtf16Le(password: string): Uint8Array {
  const out = new Uint8Array(password.length * 2);
  for (let i = 0; i < password.length; i += 1) {
    const code = password.charCodeAt(i);
    out[i * 2] = code & 0xff;
    out[i * 2 + 1] = (code >>> 8) & 0xff;
  }
  return out;
}

function adjustKeyLength(bytes: Uint8Array, targetLength: number, padByte = 0x36): Uint8Array {
  const out = new Uint8Array(targetLength);
  if (bytes.length >= targetLength) {
    out.set(bytes.subarray(0, targetLength), 0);
  } else {
    out.set(bytes, 0);
    out.fill(padByte, bytes.length);
  }
  return out;
}

function constantTimeEqual(a: Uint8Array, b: Uint8Array): boolean {
  if (a.length !== b.length) return false;
  let diff = 0;
  for (let i = 0; i < a.length; i += 1) diff |= a[i]! ^ b[i]!;
  return diff === 0;
}

function parseHashAlgorithm(raw: string | undefined): HashAlgorithmName {
  const norm = (raw ?? '').replace(/[^A-Za-z0-9]/g, '').toUpperCase();
  if (norm === 'SHA512') return 'SHA512';
  if (norm === 'SHA384') return 'SHA384';
  if (norm === 'SHA256') return 'SHA256';
  if (norm === 'SHA1') return 'SHA1';
  throw new EncryptedWorkbookError('unsupportedEncryption', `Unsupported hash algorithm: ${raw ?? 'unknown'}`);
}

/** MS-OFFCRYPTO §2.3.4.11 Agile Encryption key derivation. */
function deriveAgileSpinHash(
  password: string,
  salt: Uint8Array,
  spinCount: number,
  hashAlgo: HashAlgorithmName,
): Uint8Array {
  const pwBytes = passwordToUtf16Le(password);
  const initial = new Uint8Array(salt.length + pwBytes.length);
  initial.set(salt, 0);
  initial.set(pwBytes, salt.length);
  let h = hashBytes(hashAlgo, initial);
  const iterBuf = new Uint8Array(4 + h.length);
  const iterView = new DataView(iterBuf.buffer);
  for (let i = 0; i < spinCount; i += 1) {
    iterView.setUint32(0, i, true);
    iterBuf.set(h, 4);
    h = hashBytes(hashAlgo, iterBuf);
  }
  return h;
}

function deriveAgileBlockKey(
  spunHash: Uint8Array,
  blockKey: Uint8Array,
  keyLengthBytes: number,
  hashAlgo: HashAlgorithmName,
): Uint8Array {
  const combined = new Uint8Array(spunHash.length + blockKey.length);
  combined.set(spunHash, 0);
  combined.set(blockKey, spunHash.length);
  return adjustKeyLength(hashBytes(hashAlgo, combined), keyLengthBytes, 0x36);
}

function deriveSegmentIv(
  salt: Uint8Array,
  blockKey: Uint8Array | number,
  blockSize: number,
  hashAlgo: HashAlgorithmName,
): Uint8Array {
  let suffix: Uint8Array;
  if (typeof blockKey === 'number') {
    suffix = new Uint8Array(4);
    new DataView(suffix.buffer).setUint32(0, blockKey, true);
  } else {
    suffix = blockKey;
  }
  const combined = new Uint8Array(salt.length + suffix.length);
  combined.set(salt, 0);
  combined.set(suffix, salt.length);
  return adjustKeyLength(hashBytes(hashAlgo, combined), blockSize, 0x36);
}

// ---------------------------------------------------------------------------
// Public decrypt & encrypt API
// ---------------------------------------------------------------------------

/**
 * Decrypts a password-protected ECMA-376 `.xlsx` container (Agile or Standard Encryption)
 * and returns the underlying ZIP archive bytes.
 */
export async function decryptWorkbookBytes(bytes: Uint8Array, password: string | undefined): Promise<Uint8Array> {
  if (!isEncryptedWorkbook(bytes)) return bytes;
  if (password === undefined) {
    throw new EncryptedWorkbookError('passwordRequired', 'This workbook is encrypted and requires a password');
  }

  const streams = readCfbStreams(bytes);
  const encInfo = streams.get('EncryptionInfo');
  const encPackage = streams.get('EncryptedPackage');
  if (encInfo === undefined || encPackage === undefined || encInfo.length < 8 || encPackage.length < 8) {
    throw new EncryptedWorkbookError('unsupportedEncryption', 'Encrypted workbook is missing required OLE2 streams');
  }

  const infoView = new DataView(encInfo.buffer, encInfo.byteOffset, encInfo.byteLength);
  const versionMajor = infoView.getUint16(0, true);
  const versionMinor = infoView.getUint16(2, true);

  if (versionMajor === 4 && versionMinor === 4) {
    return decryptAgile(encInfo.subarray(8), encPackage, password);
  }
  if ((versionMajor === 3 || versionMajor === 4) && versionMinor === 2) {
    return decryptStandard(encInfo, encPackage, password);
  }
  throw new EncryptedWorkbookError(
    'unsupportedEncryption',
    `Unsupported ECMA-376 encryption version ${versionMajor}.${versionMinor}`,
  );
}

async function decryptAgile(xmlBytes: Uint8Array, encPackage: Uint8Array, password: string): Promise<Uint8Array> {
  const xml = strFromU8(xmlBytes).replace(/\0+$/, '');
  const keyDataEl = findElement(xml, 'keyData');
  const encKeyEl = findElement(xml, 'encryptedKey');
  if (keyDataEl === undefined || encKeyEl === undefined) {
    throw new EncryptedWorkbookError('unsupportedEncryption', 'Invalid Agile EncryptionInfo XML');
  }

  const kdAttrs = `<x ${keyDataEl.attributes}/>`;
  const keAttrs = `<x ${encKeyEl.attributes}/>`;
  const kdSalt = base64Decode(attributeOf(kdAttrs, 'saltValue') ?? '');
  const kdBlockSize = Number(attributeOf(kdAttrs, 'blockSize') ?? '16');
  const kdKeyBits = Number(attributeOf(kdAttrs, 'keyBits') ?? '256');
  const kdHashAlgo = parseHashAlgorithm(attributeOf(kdAttrs, 'hashAlgorithm'));

  const keSpinCount = Number(attributeOf(keAttrs, 'spinCount') ?? '100000');
  const keSaltSize = Number(attributeOf(keAttrs, 'saltSize') ?? '16');
  const keKeyBits = Number(attributeOf(keAttrs, 'keyBits') ?? '256');
  const keHashSize = Number(attributeOf(keAttrs, 'hashSize') ?? '64');
  const keHashAlgo = parseHashAlgorithm(attributeOf(keAttrs, 'hashAlgorithm'));
  const keSalt = base64Decode(attributeOf(keAttrs, 'saltValue') ?? '');
  const encVerifierInput = base64Decode(attributeOf(keAttrs, 'encryptedVerifierHashInput') ?? '');
  const encVerifierValue = base64Decode(attributeOf(keAttrs, 'encryptedVerifierHashValue') ?? '');
  const encKeyValue = base64Decode(attributeOf(keAttrs, 'encryptedKeyValue') ?? '');

  if (!Number.isInteger(keSpinCount) || keSpinCount < 0 || keSpinCount > 10_000_000) {
    throw new EncryptedWorkbookError('unsupportedEncryption', 'Invalid Agile spinCount');
  }

  const spun = deriveAgileSpinHash(password, keSalt, keSpinCount, keHashAlgo);
  const keKeyLen = keKeyBits / 8;

  const verifierInputKey = await importAesCbcKey(
    deriveAgileBlockKey(spun, BLK_VERIFIER_HASH_INPUT, keKeyLen, keHashAlgo),
  );
  const verifierInput = (await aesCbcDecryptRaw(verifierInputKey, keSalt, encVerifierInput)).subarray(0, keSaltSize);

  const verifierValueKey = await importAesCbcKey(
    deriveAgileBlockKey(spun, BLK_VERIFIER_HASH_VALUE, keKeyLen, keHashAlgo),
  );
  const expectedHash = (await aesCbcDecryptRaw(verifierValueKey, keSalt, encVerifierValue)).subarray(0, keHashSize);
  const computedHash = hashBytes(keHashAlgo, verifierInput);
  if (!constantTimeEqual(computedHash, expectedHash)) {
    throw new EncryptedWorkbookError('invalidPassword', 'Incorrect workbook password');
  }

  const secretKeyKey = await importAesCbcKey(
    deriveAgileBlockKey(spun, BLK_ENCRYPTED_KEY_VALUE, keKeyLen, keHashAlgo),
  );
  const secretKeyRaw = (await aesCbcDecryptRaw(secretKeyKey, keSalt, encKeyValue)).subarray(0, kdKeyBits / 8);
  const secretKey = await importAesCbcKey(secretKeyRaw);

  const pkgView = new DataView(encPackage.buffer, encPackage.byteOffset, encPackage.byteLength);
  const totalSizeLo = pkgView.getUint32(0, true);
  const totalSizeHi = pkgView.getUint32(4, true);
  const totalSize = totalSizeHi * 0x100000000 + totalSizeLo;
  if (totalSize > MAX_ENCRYPTED_BYTES) {
    throw new EncryptedWorkbookError('unsupportedEncryption', 'Decrypted workbook exceeds size limit');
  }

  const cipherData = encPackage.subarray(8);
  const out = new Uint8Array(totalSize);
  let outPos = 0;
  let segIndex = 0;
  for (let offset = 0; offset < cipherData.length && outPos < totalSize; offset += SEGMENT_SIZE) {
    const segLen = Math.min(SEGMENT_SIZE, cipherData.length - offset);
    const alignedLen = segLen - (segLen % AES_BLOCK);
    if (alignedLen === 0) break;
    const iv = deriveSegmentIv(kdSalt, segIndex, kdBlockSize, kdHashAlgo);
    const plain = await aesCbcDecryptRaw(secretKey, iv, cipherData.subarray(offset, offset + alignedLen));
    const take = Math.min(plain.length, totalSize - outPos);
    out.set(plain.subarray(0, take), outPos);
    outPos += take;
    segIndex += 1;
  }
  return out;
}

/** MS-OFFCRYPTO §2.3.4.5 Standard Encryption (AES-128-ECB + SHA-1) decryption. */
async function decryptStandard(encInfo: Uint8Array, encPackage: Uint8Array, password: string): Promise<Uint8Array> {
  const view = new DataView(encInfo.buffer, encInfo.byteOffset, encInfo.byteLength);
  const headerSize = view.getUint32(8, true);
  const headerStart = 12;
  const keyBits = view.getUint32(headerStart + 16, true);
  const verifierOffset = headerStart + headerSize;
  if (verifierOffset + 56 > encInfo.length) {
    throw new EncryptedWorkbookError('unsupportedEncryption', 'Malformed Standard EncryptionInfo header');
  }
  const saltSize = view.getUint32(verifierOffset, true);
  const salt = encInfo.subarray(verifierOffset + 4, verifierOffset + 4 + saltSize);
  const encVerifier = encInfo.subarray(verifierOffset + 20, verifierOffset + 36);
  const verifierHashSize = view.getUint32(verifierOffset + 36, true);
  const encVerifierHash = encInfo.subarray(verifierOffset + 40, verifierOffset + 72);

  // Derive key (MS-OFFCRYPTO §2.3.4.7).
  const pwBytes = passwordToUtf16Le(password);
  const init = new Uint8Array(salt.length + pwBytes.length);
  init.set(salt, 0);
  init.set(pwBytes, salt.length);
  let h = hashBytes('SHA1', init);
  const iterBuf = new Uint8Array(4 + h.length);
  const iterView = new DataView(iterBuf.buffer);
  for (let i = 0; i < 50_000; i += 1) {
    iterView.setUint32(0, i, true);
    iterBuf.set(h, 4);
    h = hashBytes('SHA1', iterBuf);
  }
  const blockBuf = new Uint8Array(h.length + 4);
  blockBuf.set(h, 0);
  const hFinal = hashBytes('SHA1', blockBuf);

  const x1 = new Uint8Array(64).fill(0x36);
  const x2 = new Uint8Array(64).fill(0x5c);
  for (let i = 0; i < hFinal.length; i += 1) {
    x1[i] = x1[i]! ^ hFinal[i]!;
    x2[i] = x2[i]! ^ hFinal[i]!;
  }
  const derived = new Uint8Array(40);
  derived.set(hashBytes('SHA1', x1), 0);
  derived.set(hashBytes('SHA1', x2), 20);
  const aesKey = await importAesCbcKey(derived.subarray(0, keyBits / 8));

  const verifier = await aesEcbDecryptRaw(aesKey, encVerifier);
  const expectedHash = (await aesEcbDecryptRaw(aesKey, encVerifierHash)).subarray(0, verifierHashSize);
  if (!constantTimeEqual(hashBytes('SHA1', verifier), expectedHash)) {
    throw new EncryptedWorkbookError('invalidPassword', 'Incorrect workbook password');
  }

  const pkgView = new DataView(encPackage.buffer, encPackage.byteOffset, encPackage.byteLength);
  const totalSize = pkgView.getUint32(0, true) + pkgView.getUint32(4, true) * 0x100000000;
  const plain = await aesEcbDecryptRaw(aesKey, encPackage.subarray(8));
  return plain.subarray(0, totalSize);
}

/**
 * Encrypts raw `.xlsx` ZIP bytes using standard ECMA-376 Agile Encryption
 * (AES-256-CBC + SHA-512 + HMAC-SHA512 data integrity) wrapped in an OLE2/CFB
 * container readable by Microsoft Excel, LibreOffice Calc, and CellForge.
 */
export async function encryptWorkbookBytes(
  xlsxBytes: Uint8Array,
  password: string,
  options: EncryptWorkbookOptions = {},
): Promise<Uint8Array> {
  if (password.length === 0) {
    throw new EncryptedWorkbookError('passwordRequired', 'Password cannot be empty');
  }
  const spinCount = options.spinCount ?? DEFAULT_SPIN_COUNT;
  const crypto = getCrypto();
  const rand = (n: number): Uint8Array => {
    const out = new Uint8Array(n);
    crypto.getRandomValues(out);
    return out;
  };

  const kdSalt = rand(16);
  const keSalt = rand(16);
  const secretKeyRaw = rand(32);
  const verifierInput = rand(16);
  const hmacKeyRaw = rand(64);
  const secretKey = await importAesCbcKey(secretKeyRaw);

  // Encrypt package in 4096-byte segments (each padded to 16-byte multiple).
  const totalLen = xlsxBytes.length;
  const segmentCount = Math.max(1, Math.ceil(totalLen / SEGMENT_SIZE));
  const encryptedChunks: Uint8Array[] = [];
  let cipherBytesLen = 0;
  for (let seg = 0; seg < segmentCount; seg += 1) {
    const start = seg * SEGMENT_SIZE;
    const end = Math.min(totalLen, start + SEGMENT_SIZE);
    const sliceLen = end - start;
    const paddedLen = Math.max(AES_BLOCK, Math.ceil(sliceLen / AES_BLOCK) * AES_BLOCK);
    const block = new Uint8Array(paddedLen);
    block.set(xlsxBytes.subarray(start, end), 0);
    const iv = deriveSegmentIv(kdSalt, seg, AES_BLOCK, 'SHA512');
    const enc = await aesCbcEncryptRaw(secretKey, iv, block);
    encryptedChunks.push(enc);
    cipherBytesLen += enc.length;
  }

  const encPackage = new Uint8Array(8 + cipherBytesLen);
  const pkgView = new DataView(encPackage.buffer);
  pkgView.setUint32(0, totalLen >>> 0, true);
  pkgView.setUint32(4, Math.floor(totalLen / 0x100000000), true);
  let pos = 8;
  for (const chunk of encryptedChunks) {
    encPackage.set(chunk, pos);
    pos += chunk.length;
  }

  // Compute HMAC-SHA512 data integrity tags (MS-OFFCRYPTO §2.3.4.14).
  const hmacValueRaw = hmacBytes('SHA512', hmacKeyRaw, encPackage);
  const encHmacKey = await aesCbcEncryptRaw(
    secretKey,
    deriveSegmentIv(kdSalt, BLK_DATA_INTEGRITY_HMAC_KEY, AES_BLOCK, 'SHA512'),
    hmacKeyRaw,
  );
  const encHmacValue = await aesCbcEncryptRaw(
    secretKey,
    deriveSegmentIv(kdSalt, BLK_DATA_INTEGRITY_HMAC_VALUE, AES_BLOCK, 'SHA512'),
    hmacValueRaw,
  );

  // Derive password keys & encrypt verifier + package secret key.
  const spun = deriveAgileSpinHash(password, keSalt, spinCount, 'SHA512');
  const verifierInputKey = await importAesCbcKey(deriveAgileBlockKey(spun, BLK_VERIFIER_HASH_INPUT, 32, 'SHA512'));
  const verifierValueKey = await importAesCbcKey(deriveAgileBlockKey(spun, BLK_VERIFIER_HASH_VALUE, 32, 'SHA512'));
  const encKeyValueKey = await importAesCbcKey(deriveAgileBlockKey(spun, BLK_ENCRYPTED_KEY_VALUE, 32, 'SHA512'));

  const encVerifierInput = await aesCbcEncryptRaw(verifierInputKey, keSalt, verifierInput);
  const encVerifierValue = await aesCbcEncryptRaw(verifierValueKey, keSalt, hashBytes('SHA512', verifierInput));
  const encKeyValue = await aesCbcEncryptRaw(encKeyValueKey, keSalt, secretKeyRaw);

  const xml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<encryption xmlns="http://schemas.microsoft.com/office/2006/encryption" ` +
    `xmlns:p="http://schemas.microsoft.com/office/2006/keyEncryptor/password">` +
    `<keyData saltSize="16" blockSize="16" keyBits="256" hashSize="64" ` +
    `cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="SHA512" ` +
    `saltValue="${base64Encode(kdSalt)}"/>` +
    `<dataIntegrity encryptedHmacKey="${base64Encode(encHmacKey)}" encryptedHmacValue="${base64Encode(encHmacValue)}"/>` +
    `<keyEncryptors><keyEncryptor uri="http://schemas.microsoft.com/office/2006/keyEncryptor/password">` +
    `<p:encryptedKey spinCount="${spinCount}" saltSize="16" blockSize="16" keyBits="256" hashSize="64" ` +
    `cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="SHA512" ` +
    `saltValue="${base64Encode(keSalt)}" ` +
    `encryptedVerifierHashInput="${base64Encode(encVerifierInput)}" ` +
    `encryptedVerifierHashValue="${base64Encode(encVerifierValue)}" ` +
    `encryptedKeyValue="${base64Encode(encKeyValue)}"/>` +
    `</keyEncryptor></keyEncryptors></encryption>`;

  const xmlBytes = strToU8(xml);
  const encInfo = new Uint8Array(8 + xmlBytes.length);
  const iv = new DataView(encInfo.buffer);
  iv.setUint16(0, 4, true); // major 4
  iv.setUint16(2, 4, true); // minor 4 (Agile)
  iv.setUint32(4, 0x40, true); // fAgile
  encInfo.set(xmlBytes, 8);

  return writeCfbStreams([
    { name: 'EncryptionInfo', data: encInfo },
    { name: 'EncryptedPackage', data: encPackage },
  ]);
}
