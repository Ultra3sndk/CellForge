/**
 * Content-Security-Policy production contract (audit S7).
 */

import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

const htmlPath = fileURLToPath(new URL('../src/renderer/index.html', import.meta.url));
const vitePath = fileURLToPath(new URL('../vite.config.ts', import.meta.url));

describe('CSP', () => {
  it('keeps a connect-src placeholder so production builds omit localhost', () => {
    const html = readFileSync(htmlPath, 'utf8');
    expect(html).toContain('__CELLFORGE_CSP_CONNECT__');
    const withoutPlaceholder = html.replaceAll('__CELLFORGE_CSP_CONNECT__', '');
    expect(withoutPlaceholder).not.toMatch(/localhost/);
  });

  it('hardens object-src, base-uri, form-action to none and confines worker-src', () => {
    const html = readFileSync(htmlPath, 'utf8');
    expect(html).toContain("object-src 'none'");
    expect(html).toContain("base-uri 'none'");
    expect(html).toContain("form-action 'none'");
    expect(html).toContain("worker-src 'self' blob:");
  });

  it('documents why style-src keeps unsafe-inline', () => {
    const vite = readFileSync(vitePath, 'utf8');
    expect(vite).toMatch(/unsafe-inline/);
    expect(vite).toMatch(/Univer/);
    expect(vite).toMatch(/command === 'serve'/);
  });
});
