/**
 * External URL policy for `shell.openExternal`.
 */

import { describe, expect, it } from 'vitest';

import { allowedExternalUrl } from '../src/main/external-url.js';

describe('allowedExternalUrl', () => {
  it('accepts plain http(s) URLs, including public domains starting with fc, fd, or fe80', () => {
    expect(allowedExternalUrl('https://example.com/a')).toBe('https://example.com/a');
    expect(allowedExternalUrl('http://example.com')).toBe('http://example.com/');
    // Regression: IPv6 prefix checks must only apply to IPv6 literals, never domain names.
    expect(allowedExternalUrl('https://fdic.gov/')).toBe('https://fdic.gov/');
    expect(allowedExternalUrl('https://fcbarcelona.com/')).toBe('https://fcbarcelona.com/');
    expect(allowedExternalUrl('https://fe80-docs.example.com/')).toBe('https://fe80-docs.example.com/');
    // Boundaries outside CGNAT (100.64.0.0/10).
    expect(allowedExternalUrl('http://100.63.255.254/')).toBe('http://100.63.255.254/');
    expect(allowedExternalUrl('http://100.128.0.1/')).toBe('http://100.128.0.1/');
    // Public IPv4-mapped IPv6 address passes after IPv4 check.
    expect(allowedExternalUrl('http://[::ffff:8.8.8.8]/')).toBe('http://[::ffff:808:808]/');
  });

  it('rejects non-http schemes, credentials, and private/local IPv4 targets', () => {
    expect(allowedExternalUrl('file:///etc/passwd')).toBeUndefined();
    expect(allowedExternalUrl('javascript:alert(1)')).toBeUndefined();
    expect(allowedExternalUrl('https://user:pass@example.com/')).toBeUndefined();
    expect(allowedExternalUrl('http://localhost/admin')).toBeUndefined();
    expect(allowedExternalUrl('http://sub.localhost/')).toBeUndefined();
    expect(allowedExternalUrl('http://printer.local/')).toBeUndefined();
    expect(allowedExternalUrl('http://127.0.0.1/')).toBeUndefined();
    expect(allowedExternalUrl('http://0.0.0.0/')).toBeUndefined();
    expect(allowedExternalUrl('http://192.168.1.10/')).toBeUndefined();
    expect(allowedExternalUrl('http://10.0.0.2/')).toBeUndefined();
    expect(allowedExternalUrl('http://172.16.0.1/')).toBeUndefined();
    expect(allowedExternalUrl('http://169.254.1.1/')).toBeUndefined();
    expect(allowedExternalUrl('http://100.64.0.1/')).toBeUndefined();
    expect(allowedExternalUrl('http://100.127.255.254/')).toBeUndefined();
    expect(allowedExternalUrl('http://255.255.255.255/')).toBeUndefined();
    expect(allowedExternalUrl('not a url')).toBeUndefined();
    expect(allowedExternalUrl(null)).toBeUndefined();
  });

  it('normalizes trailing dots on local hostnames', () => {
    expect(allowedExternalUrl('http://localhost./')).toBeUndefined();
    expect(allowedExternalUrl('http://localhost../')).toBeUndefined();
    expect(allowedExternalUrl('http://sub.localhost./')).toBeUndefined();
    expect(allowedExternalUrl('http://printer.local./')).toBeUndefined();
  });

  it('rejects IPv6 loopback, unspecified, link-local, unique-local, and private IPv4-mapped targets', () => {
    expect(allowedExternalUrl('http://[::1]/')).toBeUndefined();
    expect(allowedExternalUrl('http://[::]/')).toBeUndefined();
    expect(allowedExternalUrl('http://[0:0:0:0:0:0:0:0]/')).toBeUndefined();
    expect(allowedExternalUrl('http://[fe80::1]/')).toBeUndefined();
    expect(allowedExternalUrl('http://[fe90::1]/')).toBeUndefined();
    expect(allowedExternalUrl('http://[fea0::1]/')).toBeUndefined();
    expect(allowedExternalUrl('http://[febf::1]/')).toBeUndefined();
    expect(allowedExternalUrl('http://[fc00::1]/')).toBeUndefined();
    expect(allowedExternalUrl('http://[fd12:3456::1]/')).toBeUndefined();
    // IPv4-mapped IPv6 (normalized by Node URL to `::ffff:XXXX:YYYY`).
    expect(allowedExternalUrl('http://[::ffff:127.0.0.1]/')).toBeUndefined();
    expect(allowedExternalUrl('http://[::ffff:7f00:1]/')).toBeUndefined();
    expect(allowedExternalUrl('http://[::ffff:10.0.0.1]/')).toBeUndefined();
    expect(allowedExternalUrl('http://[::ffff:192.168.1.10]/')).toBeUndefined();
    expect(allowedExternalUrl('http://[::ffff:172.16.0.1]/')).toBeUndefined();
    expect(allowedExternalUrl('http://[::ffff:169.254.169.254]/')).toBeUndefined();
    expect(allowedExternalUrl('http://[::ffff:100.64.0.1]/')).toBeUndefined();
    expect(allowedExternalUrl('http://[::ffff:0.0.0.0]/')).toBeUndefined();
  });
});
