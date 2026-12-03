/**
 * SSRF-guarded desktop web fetcher tests, including mandatory negative cases.
 */

import { describe, expect, it } from 'vitest';

import { isPrivateIpAddress, safeFetchText, validateSafeFetchUrl } from '../src/main/safe-fetch.js';

describe('safe-fetch SSRF guard', () => {
  it('classifies private, loopback, metadata, and public IP literals accurately', () => {
    for (const privateIp of [
      '127.0.0.1',
      '10.0.0.1',
      '172.16.5.1',
      '192.168.1.10',
      '169.254.169.254',
      '100.64.0.1',
      '0.0.0.0',
      '::1',
      'fe80::1',
      'fc00::1',
      '::ffff:127.0.0.1',
      '::ffff:169.254.169.254',
    ]) {
      expect(isPrivateIpAddress(privateIp), privateIp).toBe(true);
    }
    for (const publicIp of ['93.184.216.34', '1.1.1.1', '2606:2800:220:1:248:1893:25c8:1946']) {
      expect(isPrivateIpAddress(publicIp), publicIp).toBe(false);
    }
  });

  it('rejects non-http schemes, credentials, localhost, and private IP literals', () => {
    for (const bad of [
      '',
      'file:///etc/passwd',
      'ftp://example.com/data.csv',
      'https://user:pass@example.com/data.csv',
      'http://localhost:8080/secret',
      'http://api.local/data.json',
      'http://127.0.0.1/data.csv',
      'http://169.254.169.254/latest/meta-data',
      'http://[::1]/data.json',
      'http://2130706433/data.csv', // 127.0.0.1 integer form
    ]) {
      expect(() => validateSafeFetchUrl(bad), bad).toThrow(/URL rejected/);
    }
    expect(validateSafeFetchUrl('https://example.com/data.csv').hostname).toBe('example.com');
  });

  it('blocks DNS hostnames that resolve to private/loopback IP addresses', async () => {
    await expect(
      safeFetchText('https://rebind.example.com/data.csv', {
        lookupAddresses: async () => [{ address: '127.0.0.1' }],
        fetch: async () => new Response('should never run'),
      }),
    ).rejects.toThrow(/private or local/);
  });

  it('blocks redirects targeting private networks and enforces body byte limits', async () => {
    await expect(
      safeFetchText('https://example.com/start', {
        lookupAddresses: async () => [{ address: '93.184.216.34' }],
        fetch: async () =>
          new Response(null, {
            status: 302,
            headers: { location: 'http://169.254.169.254/latest/meta-data' },
          }),
      }),
    ).rejects.toThrow(/private or local/);

    await expect(
      safeFetchText('https://example.com/huge', {
        lookupAddresses: async () => [{ address: '93.184.216.34' }],
        maxBytes: 16,
        fetch: async () => new Response('0123456789abcdefghijklmnopqrstuvwxyz'),
      }),
    ).rejects.toThrow(/size limit/);
  });

  it('fetches public UTF-8 text and follows public redirects safely', async () => {
    const calls: string[] = [];
    const text = await safeFetchText('https://example.com/old.csv', {
      lookupAddresses: async () => [{ address: '93.184.216.34' }],
      fetch: async (input) => {
        const href = String(input);
        calls.push(href);
        if (href.endsWith('/old.csv')) {
          return new Response(null, { status: 301, headers: { location: '/new.csv' } });
        }
        return new Response('a,b\n1,2\n', { status: 200 });
      },
    });
    expect(calls).toEqual(['https://example.com/old.csv', 'https://example.com/new.csv']);
    expect(text).toBe('a,b\n1,2\n');
  });
});
