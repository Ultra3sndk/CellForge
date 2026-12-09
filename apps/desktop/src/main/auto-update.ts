/**
 * SwissNews-style 1-click auto-updater for CellForge.
 *
 * Queries a lightweight remote `latest.json` manifest:
 *   { "version": "1.0.1", "build": 2, "url": "https://.../CellForge-1.0.1-universal.dmg", "sha256": "..." }
 *
 * On macOS, 1-click installation downloads the DMG over HTTPS, verifies its
 * SHA-256 digest (when declared), mounts the DMG via `hdiutil`, verifies the
 * Apple Developer ID signature (`Identifier` + `TeamIdentifier`) via `codesign`,
 * stages the new `.app` via `ditto`, atomically swaps the bundle after exit,
 * clears quarantine, and relaunches CellForge.
 */

import { spawn, spawnSync } from 'node:child_process';
import { createHash, randomUUID } from 'node:crypto';
import {
  accessSync,
  constants as fsConstants,
  createWriteStream,
  existsSync,
  mkdirSync,
  readFileSync,
  realpathSync,
  rmSync,
} from 'node:fs';
import { request as httpRequest } from 'node:http';
import { request as httpsRequest } from 'node:https';
import { tmpdir } from 'node:os';
import path from 'node:path';

import type { UpdateStatus } from '../shared/ipc.cjs';

export const DEFAULT_MANIFEST_URL =
  'https://raw.githubusercontent.com/Ultra3sndk/CellForge/master/latest.json';
export const EXPECTED_TEAM_ID = '27UVP5RX47';
export const EXPECTED_BUNDLE_ID = 'com.cellforge.app';
export const APP_BUNDLE_NAME = 'CellForge.app';
export const CHECK_INTERVAL_MS = 6 * 60 * 60 * 1000;
const REQUEST_TIMEOUT_MS = 12_000;
const DOWNLOAD_TIMEOUT_MS = 120_000;
const MAX_REDIRECTS = 5;

/** Parsed remote update manifest. */
export interface UpdateManifest {
  version: string;
  build?: number;
  url: string;
  sha256?: string;
}

/**
 * Numeric semver comparison (`1.0.10` > `1.0.9`), with optional build tie-break
 * when version strings are numerically equal.
 */
export function isNewerVersion(
  candidateVersion: string,
  currentVersion: string,
  candidateBuild?: number,
  currentBuild?: number,
): boolean {
  const parse = (raw: string): number[] =>
    raw
      .trim()
      .replace(/^v/i, '')
      .split(/[.-]/)
      .map((part) => (/^\d+$/.test(part) ? Number.parseInt(part, 10) : Number.NaN))
      .filter((n) => Number.isFinite(n));

  const a = parse(candidateVersion);
  const b = parse(currentVersion);
  if (a.length === 0) return false;

  const len = Math.max(a.length, b.length);
  for (let i = 0; i < len; i += 1) {
    const left = a[i] ?? 0;
    const right = b[i] ?? 0;
    if (left !== right) return left > right;
  }
  if (
    candidateBuild !== undefined &&
    currentBuild !== undefined &&
    Number.isFinite(candidateBuild) &&
    Number.isFinite(currentBuild)
  ) {
    return candidateBuild > currentBuild;
  }
  return false;
}

/** Validates and parses a `latest.json` manifest string (HTTPS URL required unless allowHttpLocalhost). */
export function parseUpdateManifest(
  rawText: string,
  options: { allowHttpLocalhost?: boolean } = {},
): UpdateManifest {
  const data = JSON.parse(rawText) as Record<string, unknown>;
  if (typeof data !== 'object' || data === null) {
    throw new Error('Invalid update manifest.');
  }
  const version = typeof data.version === 'string' ? data.version.trim() : '';
  if (version === '' || !/^\d+(?:\.\d+){1,3}$/.test(version.replace(/^v/i, ''))) {
    throw new Error('Invalid version field in update manifest.');
  }
  const urlRaw = typeof data.url === 'string' ? data.url.trim() : '';
  let parsedUrl: URL;
  try {
    parsedUrl = new URL(urlRaw);
  } catch {
    throw new Error('Invalid download URL in update manifest.');
  }
  const isHttps = parsedUrl.protocol === 'https:';
  const isLocalTest =
    options.allowHttpLocalhost === true &&
    parsedUrl.protocol === 'http:' &&
    (parsedUrl.hostname === '127.0.0.1' || parsedUrl.hostname === 'localhost');
  if (!isHttps && !isLocalTest) {
    throw new Error('Invalid download URL (HTTPS required).');
  }

  let build: number | undefined;
  if (typeof data.build === 'number' && Number.isInteger(data.build) && data.build > 0) {
    build = data.build;
  }

  let sha256: string | undefined;
  if (data.sha256 !== undefined) {
    if (typeof data.sha256 !== 'string' || !/^[0-9a-fA-F]{64}$/.test(data.sha256.trim())) {
      throw new Error('Invalid sha256 field in update manifest.');
    }
    sha256 = data.sha256.trim().toLowerCase();
  }

  return { version: version.replace(/^v/i, ''), build, url: parsedUrl.toString(), sha256 };
}

/** Resolves the manifest URL from user override file, environment variable, or default GitHub feed. */
export function resolveManifestUrl(userDataDir?: string): string {
  if (userDataDir !== undefined) {
    const overrideFile = path.join(userDataDir, 'update-manifest.txt');
    if (existsSync(overrideFile)) {
      const custom = readFileSync(overrideFile, 'utf8').trim();
      if (custom !== '') return custom;
    }
  }
  const envUrl = process.env.CELLFORGE_UPDATE_URL?.trim();
  if (envUrl !== undefined && envUrl !== '') return envUrl;
  return DEFAULT_MANIFEST_URL;
}

/** Fetches UTF-8 text from an HTTPS (or localhost test HTTP) URL following up to `MAX_REDIRECTS`. */
export function fetchTextWithRedirects(
  rawUrl: string,
  options: { timeoutMs?: number; allowHttpLocalhost?: boolean; redirectsLeft?: number } = {},
): Promise<string> {
  const timeoutMs = options.timeoutMs ?? REQUEST_TIMEOUT_MS;
  const redirectsLeft = options.redirectsLeft ?? MAX_REDIRECTS;

  return new Promise((resolve, reject) => {
    let parsed: URL;
    try {
      parsed = new URL(rawUrl);
    } catch {
      reject(new Error('Invalid manifest URL.'));
      return;
    }
    const isHttps = parsed.protocol === 'https:';
    const isLocalHttp =
      options.allowHttpLocalhost === true &&
      parsed.protocol === 'http:' &&
      (parsed.hostname === '127.0.0.1' || parsed.hostname === 'localhost');
    if (!isHttps && !isLocalHttp) {
      reject(new Error('HTTPS is required to check for updates.'));
      return;
    }

    const reqFn = isHttps ? httpsRequest : httpRequest;
    const req = reqFn(
      parsed,
      {
        method: 'GET',
        headers: {
          'User-Agent': 'CellForge-Updater/1.0',
          'Cache-Control': 'no-cache',
          Accept: 'application/json',
        },
        timeout: timeoutMs,
      },
      (res) => {
        const status = res.statusCode ?? 0;
        const loc = res.headers.location;
        if (status >= 300 && status < 400 && typeof loc === 'string' && loc !== '') {
          res.resume();
          if (redirectsLeft <= 0) {
            reject(new Error('Too many HTTP redirects.'));
            return;
          }
          const nextUrl = new URL(loc, parsed).toString();
          void fetchTextWithRedirects(nextUrl, {
            ...options,
            redirectsLeft: redirectsLeft - 1,
          }).then(resolve, reject);
          return;
        }
        if (status < 200 || status >= 300) {
          res.resume();
          reject(new Error(`HTTP ${String(status)}`));
          return;
        }
        const chunks: Buffer[] = [];
        let total = 0;
        const MAX_MANIFEST_BYTES = 128 * 1024;
        res.on('data', (chunk: Buffer) => {
          total += chunk.length;
          if (total > MAX_MANIFEST_BYTES) {
            req.destroy(new Error('Manifest exceeds size limit.'));
            return;
          }
          chunks.push(chunk);
        });
        res.on('end', () => resolve(Buffer.concat(chunks).toString('utf8')));
        res.on('error', reject);
      },
    );
    req.on('timeout', () => {
      req.destroy(new Error('Update check timed out.'));
    });
    req.on('error', reject);
    req.end();
  });
}

/** Downloads a binary file over HTTPS (following redirects) and returns its lowercase hex SHA-256 digest. */
export function downloadFileWithSha256(
  rawUrl: string,
  destPath: string,
  options: { timeoutMs?: number; allowHttpLocalhost?: boolean; redirectsLeft?: number } = {},
): Promise<string> {
  const timeoutMs = options.timeoutMs ?? DOWNLOAD_TIMEOUT_MS;
  const redirectsLeft = options.redirectsLeft ?? MAX_REDIRECTS;

  return new Promise((resolve, reject) => {
    let parsed: URL;
    try {
      parsed = new URL(rawUrl);
    } catch {
      reject(new Error('Invalid download URL.'));
      return;
    }
    const isHttps = parsed.protocol === 'https:';
    const isLocalHttp =
      options.allowHttpLocalhost === true &&
      parsed.protocol === 'http:' &&
      (parsed.hostname === '127.0.0.1' || parsed.hostname === 'localhost');
    if (!isHttps && !isLocalHttp) {
      reject(new Error('Invalid download URL (HTTPS required).'));
      return;
    }

    const reqFn = isHttps ? httpsRequest : httpRequest;
    const req = reqFn(
      parsed,
      {
        method: 'GET',
        headers: { 'User-Agent': 'CellForge-Updater/1.0', 'Cache-Control': 'no-cache' },
        timeout: timeoutMs,
      },
      (res) => {
        const status = res.statusCode ?? 0;
        const loc = res.headers.location;
        if (status >= 300 && status < 400 && typeof loc === 'string' && loc !== '') {
          res.resume();
          if (redirectsLeft <= 0) {
            reject(new Error('Too many redirects during download.'));
            return;
          }
          const nextUrl = new URL(loc, parsed).toString();
          void downloadFileWithSha256(nextUrl, destPath, {
            ...options,
            redirectsLeft: redirectsLeft - 1,
          }).then(resolve, reject);
          return;
        }
        if (status < 200 || status >= 300) {
          res.resume();
          reject(new Error(`Download failed (HTTP ${String(status)}).`));
          return;
        }

        const hash = createHash('sha256');
        const out = createWriteStream(destPath);
        res.on('data', (chunk: Buffer) => {
          hash.update(chunk);
        });
        res.pipe(out);
        out.on('finish', () => {
          out.close(() => resolve(hash.digest('hex')));
        });
        res.on('error', (err) => {
          out.destroy();
          reject(err);
        });
        out.on('error', (err) => {
          req.destroy();
          reject(err);
        });
      },
    );
    req.on('timeout', () => {
      req.destroy(new Error('Download timed out.'));
    });
    req.on('error', reject);
    req.end();
  });
}

/** Checks the remote manifest against the installed version & build. */
export async function checkForUpdates(args: {
  currentVersion: string;
  currentBuild?: number;
  manifestUrl: string;
  allowHttpLocalhost?: boolean;
}): Promise<UpdateStatus> {
  try {
    const raw = await fetchTextWithRedirects(args.manifestUrl, {
      allowHttpLocalhost: args.allowHttpLocalhost,
    });
    const manifest = parseUpdateManifest(raw, { allowHttpLocalhost: args.allowHttpLocalhost });
    if (isNewerVersion(manifest.version, args.currentVersion, manifest.build, args.currentBuild)) {
      return {
        state: 'available',
        currentVersion: args.currentVersion,
        latestVersion: manifest.version,
        build: manifest.build,
        url: manifest.url,
        sha256: manifest.sha256,
      };
    }
    return {
      state: 'up-to-date',
      currentVersion: args.currentVersion,
    };
  } catch (err) {
    return {
      state: 'failed',
      currentVersion: args.currentVersion,
      message: err instanceof Error ? err.message : String(err),
    };
  }
}

/** Resolves the enclosing `.app` bundle path from an Electron `execPath` on macOS. */
export function resolveCurrentMacAppBundle(execPath: string = process.execPath): string | null {
  if (process.platform !== 'darwin') return null;
  let resolved: string;
  try {
    resolved = realpathSync(execPath);
  } catch {
    return null;
  }
  const marker = `.app${path.sep}Contents${path.sep}MacOS${path.sep}`;
  const idx = resolved.indexOf(marker);
  if (idx < 0) return null;
  const appPath = resolved.slice(0, idx + 4);
  if (path.basename(appPath) !== APP_BUNDLE_NAME) return null;
  return appPath;
}

function runCmd(file: string, args: readonly string[]): { status: number; stdout: string; stderr: string } {
  const res = spawnSync(file, [...args], { encoding: 'utf8' });
  return {
    status: res.status ?? -1,
    stdout: res.stdout ?? '',
    stderr: res.stderr ?? '',
  };
}

/**
 * Downloads, cryptographically verifies (SHA-256 + Apple Developer ID codesign),
 * stages, and schedules atomic replacement + relaunch of `CellForge.app` on macOS.
 */
export async function installMacDmgUpdate(args: {
  url: string;
  sha256?: string;
  expectedBundleId?: string;
  expectedTeamId?: string;
  targetAppPath?: string;
}): Promise<void> {
  if (process.platform !== 'darwin') {
    throw new Error('One-click update installation is only available on macOS.');
  }
  const targetApp = args.targetAppPath ?? resolveCurrentMacAppBundle();
  if (targetApp === null) {
    throw new Error('Auto-update install requires packaged CellForge.app. Use Download DMG instead.');
  }
  const targetDir = path.dirname(targetApp);
  try {
    accessSync(targetDir, fsConstants.W_OK);
  } catch {
    throw new Error(`Directory not writable: ${targetDir}. Use Download DMG instead.`);
  }

  const workDir = path.join(tmpdir(), `cellforge-update-${randomUUID()}`);
  const dmgPath = path.join(workDir, 'CellForge.dmg');
  const mountDir = path.join(workDir, 'mount');
  mkdirSync(mountDir, { recursive: true });

  let mounted = false;
  try {
    const actualSha = await downloadFileWithSha256(args.url, dmgPath);
    if (args.sha256 !== undefined && actualSha !== args.sha256.toLowerCase()) {
      throw new Error('SHA-256 checksum mismatch: downloaded DMG is corrupted.');
    }

    const attach = runCmd('/usr/bin/hdiutil', [
      'attach',
      dmgPath,
      '-nobrowse',
      '-readonly',
      '-mountpoint',
      mountDir,
      '-quiet',
    ]);
    if (attach.status !== 0) {
      throw new Error('Failed to mount update disk image.');
    }
    mounted = true;

    const mountedApp = path.join(mountDir, APP_BUNDLE_NAME);
    if (!existsSync(mountedApp)) {
      throw new Error(`${APP_BUNDLE_NAME} not found inside downloaded DMG.`);
    }

    const verify = runCmd('/usr/bin/codesign', ['--verify', '--deep', '--strict', mountedApp]);
    if (verify.status !== 0) {
      throw new Error(`Invalid Apple code signature: ${verify.stderr.trim() || 'verification failed'}`);
    }

    const details = runCmd('/usr/bin/codesign', ['-dv', '--verbose=4', mountedApp]);
    const info = `${details.stderr}\n${details.stdout}`;
    const expectedBundle = args.expectedBundleId ?? EXPECTED_BUNDLE_ID;
    const expectedTeam = args.expectedTeamId ?? EXPECTED_TEAM_ID;
    if (
      !info.includes(`Identifier=${expectedBundle}`) ||
      !info.includes(`TeamIdentifier=${expectedTeam}`)
    ) {
      throw new Error('Invalid Apple code signature: unexpected bundle or team identifier.');
    }

    const stagedApp = path.join(targetDir, `.CellForge-update-${randomUUID()}.app`);
    const copy = runCmd('/usr/bin/ditto', [mountedApp, stagedApp]);
    if (copy.status !== 0) {
      rmSync(stagedApp, { recursive: true, force: true });
      throw new Error('Failed to stage updated application bundle.');
    }

    const swapScript = [
      'PID="$1"',
      'STAGED="$2"',
      'TARGET="$3"',
      'BACKUP="${TARGET}.bak.$$"',
      'i=0',
      'while kill -0 "$PID" 2>/dev/null && [ $i -lt 75 ]; do',
      '  sleep 0.2',
      '  i=$((i + 1))',
      'done',
      'if [ -e "$TARGET" ]; then',
      '  mv "$TARGET" "$BACKUP" || exit 1',
      'fi',
      'if mv "$STAGED" "$TARGET"; then',
      '  rm -rf "$BACKUP"',
      '  /usr/bin/xattr -dr com.apple.quarantine "$TARGET" 2>/dev/null || true',
      '  /usr/bin/open "$TARGET"',
      'else',
      '  if [ -e "$BACKUP" ]; then mv "$BACKUP" "$TARGET"; fi',
      '  rm -rf "$STAGED"',
      '  exit 1',
      'fi',
    ].join('\n');

    const helper = spawn(
      '/bin/sh',
      ['-c', swapScript, 'cellforge-updater', String(process.pid), stagedApp, targetApp],
      { detached: true, stdio: 'ignore' },
    );
    helper.unref();
  } finally {
    if (mounted) {
      runCmd('/usr/bin/hdiutil', ['detach', mountDir, '-force', '-quiet']);
    }
    rmSync(workDir, { recursive: true, force: true });
  }
}

/** Reads `CFBundleVersion` numeric build number from Info.plist on macOS (or returns undefined). */
export function readInstalledBuildNumber(execPath: string = process.execPath): number | undefined {
  const appPath = resolveCurrentMacAppBundle(execPath);
  if (appPath === null) return undefined;
  const plistPath = path.join(appPath, 'Contents', 'Info.plist');
  if (!existsSync(plistPath)) return undefined;
  const res = runCmd('/usr/libexec/PlistBuddy', ['-c', 'Print :CFBundleVersion', plistPath]);
  if (res.status !== 0) return undefined;
  const n = Number.parseInt(res.stdout.trim(), 10);
  return Number.isFinite(n) && n > 0 ? n : undefined;
}
