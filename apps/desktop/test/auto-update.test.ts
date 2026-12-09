import { createHash } from 'node:crypto';
import { mkdtempSync, rmSync } from 'node:fs';
import { createServer, type Server } from 'node:http';
import { tmpdir } from 'node:os';
import path from 'node:path';

import { afterAll, beforeAll, describe, expect, it } from 'vitest';

import {
  checkForUpdates,
  downloadFileWithSha256,
  isNewerVersion,
  parseUpdateManifest,
} from '../src/main/auto-update.js';

describe('CellForge SwissNews-style auto-updater', () => {
  let server: Server;
  let baseUrl = '';
  let manifestBody = '';
  let manifestStatus = 200;
  const payloadBytes = Buffer.from('CellForge-DMG-test-payload-v1.0.1');
  const payloadSha256 = createHash('sha256').update(payloadBytes).digest('hex');

  beforeAll(async () => {
    server = createServer((req, res) => {
      if (req.url === '/latest.json') {
        res.statusCode = manifestStatus;
        res.setHeader('Content-Type', 'application/json');
        res.end(manifestBody);
        return;
      }
      if (req.url === '/redirect-dmg') {
        res.statusCode = 302;
        res.setHeader('Location', '/CellForge.dmg');
        res.end();
        return;
      }
      if (req.url === '/CellForge.dmg') {
        res.statusCode = 200;
        res.setHeader('Content-Type', 'application/octet-stream');
        res.end(payloadBytes);
        return;
      }
      res.statusCode = 404;
      res.end('not found');
    });
    await new Promise<void>((resolve) => {
      server.listen(0, '127.0.0.1', () => resolve());
    });
    const addr = server.address();
    if (addr === null || typeof addr === 'string') throw new Error('unexpected address');
    baseUrl = `http://127.0.0.1:${String(addr.port)}`;
  });

  afterAll(async () => {
    await new Promise<void>((resolve) => server.close(() => resolve()));
  });

  it('compares semantic versions numerically including multi-digit segments and build tie-break', () => {
    expect(isNewerVersion('1.0.10', '1.0.9')).toBe(true);
    expect(isNewerVersion('1.1.0', '1.0.9')).toBe(true);
    expect(isNewerVersion('2.0.0', '1.9.9')).toBe(true);
    expect(isNewerVersion('1.0.0', '1.0.0')).toBe(false);
    expect(isNewerVersion('0.9.9', '1.0.0')).toBe(false);
    expect(isNewerVersion('1.0.0', '1.0.0', 2, 1)).toBe(true);
    expect(isNewerVersion('1.0.0', '1.0.0', 1, 2)).toBe(false);
  });

  it('validates latest.json manifests and rejects insecure or malformed inputs', () => {
    const ok = parseUpdateManifest(
      JSON.stringify({
        version: '1.0.1',
        build: 2,
        url: 'https://github.com/Ultra3sndk/CellForge/releases/download/v1.0.1/CellForge-1.0.1-universal.dmg',
        sha256: payloadSha256,
      }),
    );
    expect(ok.version).toBe('1.0.1');
    expect(ok.build).toBe(2);
    expect(ok.sha256).toBe(payloadSha256);

    expect(() =>
      parseUpdateManifest(JSON.stringify({ version: '1.0.1', url: 'http://evil.example/a.dmg' })),
    ).toThrow(/HTTPS/i);
    expect(() =>
      parseUpdateManifest(JSON.stringify({ version: '1.0.1', url: 'javascript:alert(1)' })),
    ).toThrow(/HTTPS/i);
    expect(() =>
      parseUpdateManifest(
        JSON.stringify({
          version: '1.0.1',
          url: 'https://github.com/Ultra3sndk/CellForge/releases/download/v1.0.1/a.dmg',
          sha256: 'not-hex',
        }),
      ),
    ).toThrow(/sha256/i);
  });

  it('reports available, up-to-date, and failed states against a manifest server', async () => {
    manifestStatus = 200;
    manifestBody = JSON.stringify({
      version: '1.0.1',
      build: 2,
      url: `${baseUrl}/redirect-dmg`,
      sha256: payloadSha256,
    });
    const avail = await checkForUpdates({
      currentVersion: '1.0.0',
      currentBuild: 1,
      manifestUrl: `${baseUrl}/latest.json`,
      allowHttpLocalhost: true,
    });
    expect(avail.state).toBe('available');
    if (avail.state === 'available') {
      expect(avail.latestVersion).toBe('1.0.1');
      expect(avail.sha256).toBe(payloadSha256);
    }

    const upToDate = await checkForUpdates({
      currentVersion: '1.0.1',
      currentBuild: 2,
      manifestUrl: `${baseUrl}/latest.json`,
      allowHttpLocalhost: true,
    });
    expect(upToDate.state).toBe('up-to-date');

    manifestStatus = 503;
    const failed = await checkForUpdates({
      currentVersion: '1.0.0',
      manifestUrl: `${baseUrl}/latest.json`,
      allowHttpLocalhost: true,
    });
    expect(failed.state).toBe('failed');
  });

  it('follows redirects and verifies SHA-256 when downloading an update binary', async () => {
    const dir = mkdtempSync(path.join(tmpdir(), 'cf-upd-test-'));
    try {
      const dest = path.join(dir, 'CellForge.dmg');
      const actual = await downloadFileWithSha256(`${baseUrl}/redirect-dmg`, dest, {
        allowHttpLocalhost: true,
      });
      expect(actual).toBe(payloadSha256);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
