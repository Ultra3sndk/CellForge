/**
 * External URL policy for `shell.openExternal`.
 */

import { describe, expect, it } from 'vitest';

import { allowedExternalUrl } from '../src/main/external-url.js';

describe('allowedExternalUrl', () => {
  it('accepts plain http(s) URLs', () => {
    expect(allowedExternalUrl('https://example.com/a')).toBe('https://example.com/a');
    expect(allowedExternalUrl('http://example.com')).toBe('http://example.com/');
  });

  it('rejects non-http schemes, credentials, and local targets', () => {
    expect(allowedExternalUrl('file:///etc/passwd')).toBeUndefined();
    expect(allowedExternalUrl('javascript:alert(1)')).toBeUndefined();
    expect(allowedExternalUrl('https://user:pass@example.com/')).toBeUndefined();
    expect(allowedExternalUrl('http://localhost/admin')).toBeUndefined();
    expect(allowedExternalUrl('http://127.0.0.1/')).toBeUndefined();
    expect(allowedExternalUrl('http://192.168.1.10/')).toBeUndefined();
    expect(allowedExternalUrl('http://10.0.0.2/')).toBeUndefined();
    expect(allowedExternalUrl('http://169.254.1.1/')).toBeUndefined();
    expect(allowedExternalUrl('not a url')).toBeUndefined();
    expect(allowedExternalUrl(null)).toBeUndefined();
  });
});
