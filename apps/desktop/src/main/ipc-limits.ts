/**
 * Size ceilings for workbook bytes that cross the IPC boundary.
 *
 * The renderer owns the document and hands bytes to the main process for save
 * and recovery. Without a ceiling, a hostile renderer can saturate memory or
 * fill the profile directory through those channels alone.
 */

/** Largest workbook the main process will open, save, or autosave, in bytes. */
export const MAX_IPC_BYTES = 100 * 1024 * 1024;

/**
 * Reports whether a payload is a byte array within the IPC ceiling.
 *
 * @param bytes Candidate payload.
 * @returns `true` when it is a `Uint8Array` no larger than {@link MAX_IPC_BYTES}.
 */
export function isWithinIpcLimit(bytes: unknown): bytes is Uint8Array {
  return bytes instanceof Uint8Array && bytes.byteLength <= MAX_IPC_BYTES;
}

/**
 * Returns the bytes or throws when the payload is missing or too large.
 *
 * @param bytes Candidate payload from the renderer.
 * @returns The same bytes when they are acceptable.
 * @throws Error when the value is not a `Uint8Array` or exceeds the ceiling.
 */
export function requireIpcBytes(bytes: unknown): Uint8Array {
  if (!(bytes instanceof Uint8Array)) {
    throw new Error('Payload rejected: expected a Uint8Array');
  }
  if (bytes.byteLength > MAX_IPC_BYTES) {
    throw new Error(
      `Payload rejected: ${String(bytes.byteLength)} bytes exceeds the ${String(MAX_IPC_BYTES)} byte limit`,
    );
  }
  return bytes;
}

/**
 * Returns text or throws when an export payload is too large.
 *
 * CSV exports share the same ceiling as workbook bytes so a hostile renderer
 * cannot fill the disk through that channel either.
 *
 * @param text Candidate text.
 * @param maxBytes Optional ceiling override (defaults to {@link MAX_IPC_BYTES}).
 * @returns The same text when it is acceptable.
 * @throws Error when the value is not a string or exceeds the ceiling.
 */
export function requireIpcText(text: unknown, maxBytes: number = MAX_IPC_BYTES): string {
  if (typeof text !== 'string') {
    throw new Error('Payload rejected: expected a string');
  }
  const size = Buffer.byteLength(text, 'utf8');
  if (size > maxBytes) {
    throw new Error(`Payload rejected: ${String(size)} bytes exceeds the ${String(maxBytes)} byte limit`);
  }
  return text;
}
