/**
 * SSRF-guarded HTTP/HTTPS text fetcher for desktop data queries.
 *
 * Runs strictly in the Electron main process using Node built-ins only so the
 * packaged `app.asar` never ships `node_modules`. Every initial URL and every
 * redirect hop is validated for scheme, embedded credentials, literal private
 * IPs, and DNS-resolved IP addresses before connecting.
 */

import { lookup } from 'node:dns/promises';
import { isIP } from 'node:net';

/** Maximum response size accepted for web query text (10 MiB). */
export const MAX_SAFE_FETCH_BYTES = 10 * 1024 * 1024;

/** Default request timeout in milliseconds. */
export const DEFAULT_SAFE_FETCH_TIMEOUT_MS = 15_000;

/** Maximum number of redirect hops followed. */
export const MAX_SAFE_FETCH_REDIRECTS = 5;

const REDIRECT_STATUSES = new Set([301, 302, 303, 307, 308]);

/** DNS lookup function signature (overridable in unit tests). */
export type LookupAddresses = (hostname: string) => Promise<readonly { address: string }[]>;

/** Options for {@link safeFetchText}. */
export interface SafeFetchOptions {
  fetch?: typeof fetch;
  lookupAddresses?: LookupAddresses;
  maxBytes?: number;
  timeoutMs?: number;
  maxRedirects?: number;
}

/**
 * Reports whether an IPv4 address belongs to a private, loopback, link-local,
 * carrier-grade NAT, multicast, or reserved range.
 *
 * @param a First octet.
 * @param b Second octet.
 * @param c Third octet.
 * @param d Fourth octet.
 * @returns `true` when the address must not be reached by web queries.
 */
function isPrivateIpv4Octets(a: number, b: number, c: number, d: number): boolean {
  if (a === 0 || a === 10 || a === 127) return true;
  if (a === 100 && b >= 64 && b <= 127) return true; // CGNAT 100.64.0.0/10
  if (a === 169 && b === 254) return true; // Link-local & cloud metadata 169.254.0.0/16
  if (a === 172 && b >= 16 && b <= 31) return true; // RFC 1918
  if (a === 192 && b === 0 && (c === 0 || c === 2)) return true;
  if (a === 192 && b === 168) return true; // RFC 1918
  if (a === 198 && (b === 18 || b === 19)) return true; // Benchmarking
  if (a === 198 && b === 51 && c === 100) return true;
  if (a === 203 && b === 0 && c === 113) return true;
  if (a >= 224) return true; // Multicast & reserved
  return a === 255 && b === 255 && c === 255 && d === 255;
}

/**
 * Parses a dotted IPv4 address (including non-standard hex/octal/integer forms)
 * into four octets.
 */
function parseIpv4Literal(host: string): [number, number, number, number] | undefined {
  const parts = host.split('.');
  if (parts.length < 1 || parts.length > 4) return undefined;
  const nums: number[] = [];
  for (const part of parts) {
    if (part === '') return undefined;
    let value: number;
    if (/^0x[0-9a-f]+$/i.test(part)) value = Number.parseInt(part.slice(2), 16);
    else if (/^0[0-7]+$/.test(part)) value = Number.parseInt(part, 8);
    else if (/^\d+$/.test(part)) value = Number.parseInt(part, 10);
    else return undefined;
    if (!Number.isSafeInteger(value) || value < 0) return undefined;
    nums.push(value);
  }
  if (nums.length === 1) {
    const n = nums[0]!;
    if (n > 0xffffffff) return undefined;
    return [(n >>> 24) & 0xff, (n >>> 16) & 0xff, (n >>> 8) & 0xff, n & 0xff];
  }
  if (nums.length === 2) {
    const [a, b] = nums as [number, number];
    if (a > 0xff || b > 0xffffff) return undefined;
    return [a, (b >>> 16) & 0xff, (b >>> 8) & 0xff, b & 0xff];
  }
  if (nums.length === 3) {
    const [a, b, c] = nums as [number, number, number];
    if (a > 0xff || b > 0xff || c > 0xffff) return undefined;
    return [a, b, (c >>> 8) & 0xff, c & 0xff];
  }
  const [a, b, c, d] = nums as [number, number, number, number];
  if (a > 0xff || b > 0xff || c > 0xff || d > 0xff) return undefined;
  return [a, b, c, d];
}

function parseIpv6Groups(raw: string): number[] | undefined {
  const zoneIndex = raw.indexOf('%');
  const text = (zoneIndex >= 0 ? raw.slice(0, zoneIndex) : raw).toLowerCase();
  if (text === '') return undefined;
  let head = text;
  let mapped: [number, number] | undefined;
  if (text.includes('.')) {
    const lastColon = text.lastIndexOf(':');
    if (lastColon < 0) return undefined;
    const v4 = parseIpv4Literal(text.slice(lastColon + 1));
    if (v4 === undefined) return undefined;
    mapped = [(v4[0] << 8) | v4[1], (v4[2] << 8) | v4[3]];
    head = text.slice(0, lastColon);
  }
  const targetGroups = mapped === undefined ? 8 : 6;
  const halves = head.split('::');
  if (halves.length > 2) return undefined;
  const parsePart = (part: string): number[] | undefined => {
    if (part === '') return [];
    const tokens = part.split(':');
    const values: number[] = [];
    for (const token of tokens) {
      if (!/^[0-9a-f]{1,4}$/.test(token)) return undefined;
      values.push(Number.parseInt(token, 16));
    }
    return values;
  };
  const left = parsePart(halves[0]!);
  const right = halves.length === 2 ? parsePart(halves[1]!) : [];
  if (left === undefined || right === undefined) return undefined;
  let groups: number[];
  if (halves.length === 1) {
    if (left.length !== targetGroups) return undefined;
    groups = left;
  } else {
    const missing = targetGroups - left.length - right.length;
    if (missing < 1) return undefined;
    groups = [...left, ...new Array<number>(missing).fill(0), ...right];
  }
  if (mapped !== undefined) groups.push(mapped[0], mapped[1]);
  return groups.length === 8 ? groups : undefined;
}

function isPrivateIpv6Groups(groups: readonly number[]): boolean {
  const allZero = groups.every((g) => g === 0);
  if (allZero) return true; // ::
  if (groups.slice(0, 7).every((g) => g === 0) && groups[7] === 1) return true; // ::1
  if (groups.slice(0, 5).every((g) => g === 0) && (groups[5] === 0xffff || groups[5] === 0)) {
    const a = (groups[6]! >>> 8) & 0xff;
    const b = groups[6]! & 0xff;
    const c = (groups[7]! >>> 8) & 0xff;
    const d = groups[7]! & 0xff;
    return isPrivateIpv4Octets(a, b, c, d);
  }
  if ((groups[0]! & 0xfe00) === 0xfc00) return true; // fc00::/7
  if ((groups[0]! & 0xffc0) === 0xfe80 || (groups[0]! & 0xffc0) === 0xfec0) return true; // link/site-local
  if ((groups[0]! & 0xff00) === 0xff00) return true; // multicast
  return false;
}

/**
 * Reports whether an IPv4 or IPv6 address literal is non-public.
 *
 * @param ip Raw IP string (with or without IPv6 brackets).
 * @returns `true` when the address is private, loopback, link-local, or unparseable.
 */
export function isPrivateIpAddress(ip: string): boolean {
  const bare = ip.startsWith('[') && ip.endsWith(']') ? ip.slice(1, -1) : ip;
  if (bare.includes(':')) {
    const groups = parseIpv6Groups(bare);
    return groups === undefined ? true : isPrivateIpv6Groups(groups);
  }
  const octets = parseIpv4Literal(bare);
  if (octets !== undefined) return isPrivateIpv4Octets(octets[0], octets[1], octets[2], octets[3]);
  return true;
}

/**
 * Validates a URL syntactically against scheme, credential, and local-host rules.
 *
 * @param raw Candidate URL or redirect `Location`.
 * @param base Optional base URL for relative redirect targets.
 * @returns The parsed, validated URL.
 */
export function validateSafeFetchUrl(raw: string, base?: URL): URL {
  if (typeof raw !== 'string' || raw.trim() === '') {
    throw new Error('URL rejected: expected a non-empty http or https address');
  }
  let parsed: URL;
  try {
    parsed = base === undefined ? new URL(raw.trim()) : new URL(raw.trim(), base);
  } catch {
    throw new Error('URL rejected: invalid address');
  }
  if (parsed.protocol !== 'http:' && parsed.protocol !== 'https:') {
    throw new Error('URL rejected: only http and https addresses are allowed');
  }
  if (parsed.username !== '' || parsed.password !== '') {
    throw new Error('URL rejected: embedded credentials are not allowed');
  }
  const hostname = parsed.hostname;
  const bare = hostname.startsWith('[') && hostname.endsWith(']') ? hostname.slice(1, -1) : hostname;
  const normalized = bare.toLowerCase().replace(/\.+$/, '');
  if (
    normalized === '' ||
    normalized === 'localhost' ||
    normalized.endsWith('.localhost') ||
    normalized === 'local' ||
    normalized.endsWith('.local') ||
    normalized === 'internal' ||
    normalized.endsWith('.internal')
  ) {
    throw new Error('URL rejected: private or local network addresses are refused');
  }
  if (bare.includes(':') || isIP(bare) !== 0 || parseIpv4Literal(normalized) !== undefined) {
    if (isPrivateIpAddress(bare)) {
      throw new Error('URL rejected: private or local network addresses are refused');
    }
  }
  return parsed;
}

async function assertPublicHost(url: URL, lookupAddresses: LookupAddresses): Promise<void> {
  const bare = url.hostname.startsWith('[') && url.hostname.endsWith(']') ? url.hostname.slice(1, -1) : url.hostname;
  if (isIP(bare) !== 0) {
    if (isPrivateIpAddress(bare)) {
      throw new Error('URL rejected: private or local network addresses are refused');
    }
    return;
  }
  const resolved = await lookupAddresses(bare);
  if (resolved.length === 0) {
    throw new Error('URL rejected: hostname could not be resolved');
  }
  for (const record of resolved) {
    if (isPrivateIpAddress(record.address)) {
      throw new Error('URL rejected: hostname resolves to a private or local network address');
    }
  }
}

/**
 * Fetches UTF-8 text from a public HTTP/HTTPS address with SSRF, redirect, size,
 * and timeout guards.
 *
 * @param url Target URL.
 * @param options Optional overrides for tests.
 * @returns The downloaded UTF-8 body.
 */
export async function safeFetchText(url: string, options: SafeFetchOptions = {}): Promise<string> {
  const fetchFn = options.fetch ?? globalThis.fetch;
  if (typeof fetchFn !== 'function') throw new Error('Fetch is unavailable');
  const lookupAddresses: LookupAddresses =
    options.lookupAddresses ?? ((hostname) => lookup(hostname, { all: true }));
  const maxBytes = options.maxBytes ?? MAX_SAFE_FETCH_BYTES;
  const timeoutMs = options.timeoutMs ?? DEFAULT_SAFE_FETCH_TIMEOUT_MS;
  const maxRedirects = options.maxRedirects ?? MAX_SAFE_FETCH_REDIRECTS;

  let current = validateSafeFetchUrl(url);
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), timeoutMs);
  try {
    let response: Response;
    for (let redirects = 0; ; redirects += 1) {
      await assertPublicHost(current, lookupAddresses);
      response = await fetchFn(current.href, {
        signal: controller.signal,
        redirect: 'manual',
        credentials: 'omit',
        headers: { accept: 'text/csv, application/json, text/plain, */*' },
      });
      if (!REDIRECT_STATUSES.has(response.status)) break;
      const location = response.headers.get('location');
      if (location === null || location.trim() === '') {
        throw new Error(`Server answered ${String(response.status)}`);
      }
      if (redirects >= maxRedirects) throw new Error('Too many redirects');
      await response.body?.cancel().catch(() => undefined);
      current = validateSafeFetchUrl(location, current);
    }

    if (!response.ok) throw new Error(`Server answered ${String(response.status)}`);
    const body = response.body;
    if (body === null) {
      const text = await response.text();
      if (Buffer.byteLength(text, 'utf8') > maxBytes) throw new Error('Response exceeds size limit');
      return text;
    }

    const reader = body.getReader();
    const decoder = new TextDecoder('utf-8');
    let totalBytes = 0;
    let text = '';
    for (;;) {
      const { done, value } = await reader.read();
      if (done) break;
      totalBytes += value.byteLength;
      if (totalBytes > maxBytes) {
        await reader.cancel().catch(() => undefined);
        throw new Error('Response exceeds size limit');
      }
      text += decoder.decode(value, { stream: true });
    }
    text += decoder.decode();
    return text;
  } catch (error) {
    if (controller.signal.aborted) throw new Error('Request timed out');
    throw error;
  } finally {
    clearTimeout(timer);
  }
}
