/**
 * Pure ES2023 deep copy for plain data records, keeping the model free of both
 * DOM and Node globals.
 */

/**
 * Deep-copies plain data (primitives, arrays, plain objects).
 *
 * @param value Value to copy.
 * @returns A structurally independent copy.
 */
export function clonePlain<T>(value: T): T {
  if (value === null || typeof value !== 'object') return value;
  if (Array.isArray(value)) return value.map((entry) => clonePlain(entry)) as unknown as T;
  const copy: Record<string, unknown> = {};
  for (const [key, entry] of Object.entries(value)) {
    copy[key] = clonePlain(entry);
  }
  return copy as T;
}
