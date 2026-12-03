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
const BLOCKED_HOSTS = new Set(['localhost', '127.0.0.1', '::1', '::', '0.0.0.0']);

/**
 * Reports whether an IPv4 address (four octets) is private, loopback,
 * link-local, CGNAT, unspecified, or broadcast.
 *
 * @param a First octet.
 * @param b Second octet.
 * @param c Third octet.
 * @param d Fourth octet.
 * @returns `true` when the address must not be opened externally.
 */
function isBlockedIpv4(a: number, b: number, c: number, d: number): boolean {
  if (a === 0) return true;
  if (a === 10) return true;
  if (a === 100 && b >= 64 && b <= 127) return true;
  if (a === 127) return true;
  if (a === 169 && b === 254) return true;
  if (a === 172 && b >= 16 && b <= 31) return true;
  if (a === 192 && b === 168) return true;
  if (a === 255 && b === 255 && c === 255 && d === 255) return true;
  return false;
}

/**
 * Parses a dotted IPv4 address and reports whether it is blocked.
 *
 * @param address Candidate IPv4 string.
 * @returns `true` when blocked, `false` when public, or `undefined` if not IPv4.
 */
function checkDottedIpv4(address: string): boolean | undefined {
  const ipv4 = /^(\d{1,3})\.(\d{1,3})\.(\d{1,3})\.(\d{1,3})$/.exec(address);
  if (ipv4 === null) return undefined;
  const parts = ipv4.slice(1).map((part) => Number(part));
  if (parts.some((part) => part > 255)) return true;
  const [a, b, c, d] = parts as [number, number, number, number];
  return isBlockedIpv4(a, b, c, d);
}

/**
 * Reports whether an IPv6 address (without brackets) is loopback, unspecified,
 * link-local (`fe80::/10`), unique-local (`fc00::/7`), or an IPv4-mapped
 * address targeting a blocked IPv4 range.
 *
 * @param host Lowercase IPv6 literal without surrounding brackets.
 * @returns `true` when the address must not be opened externally.
 */
function isBlockedIpv6(host: string): boolean {
  if (host === '::' || host === '::1') return true;
  // IPv6 unique-local (fc00::/7) and link-local (fe80::/10).
  if (/^f[cd][0-9a-f]{2}:/i.test(host) || /^fe[89ab][0-9a-f]:/i.test(host)) return true;

  if (host.startsWith('::ffff:')) {
    const tail = host.slice('::ffff:'.length);
    const dotted = checkDottedIpv4(tail);
    if (dotted !== undefined) return dotted;

    // Node's WHATWG URL parser normalizes `::ffff:a.b.c.d` to `::ffff:XXXX:YYYY`.
    const hex = /^([0-9a-f]{1,4}):([0-9a-f]{1,4})$/.exec(tail);
    if (hex !== null) {
      const high = Number.parseInt(hex[1]!, 16);
      const low = Number.parseInt(hex[2]!, 16);
      return isBlockedIpv4((high >> 8) & 0xff, high & 0xff, (low >> 8) & 0xff, low & 0xff);
    }
  }

  return false;
}

/**
 * Reports whether a hostname is a private, loopback, or link-local address.
 *
 * @param hostname Host part of a URL.
 * @returns `true` when the host must not be opened externally.
 */
function isBlockedHost(hostname: string): boolean {
  const host = hostname.toLowerCase().replace(/^\[|\]$/g, '').replace(/\.+$/, '');
  if (host === '' || BLOCKED_HOSTS.has(host)) return true;
  if (host.endsWith('.localhost') || host.endsWith('.local')) return true;

  if (host.includes(':')) return isBlockedIpv6(host);

  const ipv4Blocked = checkDottedIpv4(host);
  if (ipv4Blocked !== undefined) return ipv4Blocked;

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
