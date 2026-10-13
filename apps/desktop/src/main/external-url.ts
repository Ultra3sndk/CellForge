/**
 * Policy for URLs the main process may hand to the system browser.
 *
 * Spreadsheet cells can carry hyperlinks. Opening them must never become a way
 * to reach `file:`, loopback, or link-local addresses without the user typing
 * them into a browser themselves.
 */

/** Schemes the application will open externally. */
const ALLOWED_SCHEMES = new Set(['http:', 'https:']);

/**
 * Hostnames that always stay inside the machine and must not be opened.
 */
const BLOCKED_HOSTS = new Set(['localhost', '127.0.0.1', '::1', '0.0.0.0', '[::1]']);

/**
 * Reports whether a hostname is a private, loopback, or link-local address.
 *
 * @param hostname Host part of a URL.
 * @returns `true` when the host must not be opened externally.
 */
function isBlockedHost(hostname: string): boolean {
  const host = hostname.toLowerCase().replace(/^\[|\]$/g, '');
  if (BLOCKED_HOSTS.has(host) || BLOCKED_HOSTS.has(hostname.toLowerCase())) return true;
  if (host.endsWith('.localhost') || host.endsWith('.local')) return true;

  const ipv4 = /^(\d{1,3})\.(\d{1,3})\.(\d{1,3})\.(\d{1,3})$/.exec(host);
  if (ipv4 !== null) {
    const parts = ipv4.slice(1).map((part) => Number(part));
    if (parts.some((part) => part > 255)) return true;
    const [a, b] = parts as [number, number, number, number];
    if (a === 10) return true;
    if (a === 127) return true;
    if (a === 0) return true;
    if (a === 169 && b === 254) return true;
    if (a === 192 && b === 168) return true;
    if (a === 172 && b >= 16 && b <= 31) return true;
  }

  // IPv6 unique-local and link-local prefixes.
  if (host.startsWith('fc') || host.startsWith('fd') || host.startsWith('fe80')) return true;
  return false;
}

/**
 * Normalizes and accepts a URL the system browser may open, or refuses it.
 *
 * @param raw URL claimed by the renderer or a navigation handler.
 * @returns The normalized href, or `undefined` when it must stay closed.
 */
export function allowedExternalUrl(raw: unknown): string | undefined {
  if (typeof raw !== 'string' || raw.trim() === '') return undefined;

  let parsed: URL;
  try {
    parsed = new URL(raw);
  } catch {
    return undefined;
  }

  if (!ALLOWED_SCHEMES.has(parsed.protocol)) return undefined;
  if (parsed.username !== '' || parsed.password !== '') return undefined;
  if (parsed.hostname === '' || isBlockedHost(parsed.hostname)) return undefined;

  return parsed.href;
}
