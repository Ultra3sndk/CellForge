/**
 * Generates `apps/desktop/dist/THIRD-PARTY-NOTICES.txt` from the real installed
 * `LICENSE` and `NOTICE` files of bundled third-party components (Apache-2.0 / MIT).
 *
 * Ensures Apache-2.0 attribution requirements (`@univerjs/*`, `xlsx-format`) and
 * MIT notices (`fflate`, `react`, `react-dom`, `electron`) ship directly inside
 * the packaged `app.asar` archive.
 */

import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const appDirectory = fileURLToPath(new URL('..', import.meta.url));
const repoRoot = fileURLToPath(new URL('../../..', import.meta.url));

/** Packages whose license / notice texts must be bundled in the application. */
const NOTICED_PACKAGES = [
  { name: '@univerjs/core', searchFrom: path.join(repoRoot, 'packages/grid-ui/package.json') },
  { name: '@univerjs/presets', searchFrom: path.join(repoRoot, 'packages/grid-ui/package.json') },
  { name: '@univerjs/preset-sheets-core', searchFrom: path.join(repoRoot, 'packages/grid-ui/package.json') },
  { name: '@univerjs/sheets', searchFrom: path.join(repoRoot, 'packages/grid-ui/package.json') },
  { name: 'xlsx-format', searchFrom: path.join(repoRoot, 'packages/xlsx-io/package.json') },
  { name: 'fflate', searchFrom: path.join(repoRoot, 'packages/xlsx-io/package.json') },
  { name: 'react', searchFrom: path.join(appDirectory, 'package.json') },
  { name: 'react-dom', searchFrom: path.join(appDirectory, 'package.json') },
  { name: 'electron', searchFrom: path.join(appDirectory, 'package.json') },
];

const LICENSE_FILENAMES = ['LICENSE', 'LICENSE.txt', 'LICENSE.md', 'LICENCE', 'LICENSE-APACHE', 'LICENSE-MIT'];
const NOTICE_FILENAMES = ['NOTICE', 'NOTICE.txt', 'NOTICE.md'];

function resolvePackageDir(pkgName, searchFrom) {
  const req = createRequire(searchFrom);
  try {
    return path.dirname(req.resolve(`${pkgName}/package.json`));
  } catch {
    const entry = req.resolve(pkgName);
    let current = path.dirname(entry);
    for (let depth = 0; depth < 8; depth += 1) {
      const candidate = path.join(current, 'package.json');
      if (existsSync(candidate)) {
        const manifest = JSON.parse(readFileSync(candidate, 'utf8'));
        if (manifest.name === pkgName) return current;
      }
      const parent = path.dirname(current);
      if (parent === current) break;
      current = parent;
    }
    throw new Error(`Unable to locate package directory for ${pkgName}`);
  }
}

function readFirstExisting(directory, names) {
  for (const filename of names) {
    const full = path.join(directory, filename);
    if (existsSync(full)) return { filename, content: readFileSync(full, 'utf8').trim() };
  }
  return undefined;
}

/**
 * Generates `dist/THIRD-PARTY-NOTICES.txt` and returns its absolute path.
 */
export function generateThirdPartyNotices() {
  const sections = [
    'CellForge — Third-Party Software Notices and Licenses',
    '====================================================',
    '',
    'This application bundles open-source components under permissive licenses',
    '(Apache-2.0 and MIT). Their license and notice texts follow below.',
    '',
  ];

  for (const { name, searchFrom } of NOTICED_PACKAGES) {
    const dir = resolvePackageDir(name, searchFrom);
    const manifest = JSON.parse(readFileSync(path.join(dir, 'package.json'), 'utf8'));
    const licenseField =
      typeof manifest.license === 'string'
        ? manifest.license
        : typeof manifest.license?.type === 'string'
          ? manifest.license.type
          : 'Unknown';
    const licenseFile = readFirstExisting(dir, LICENSE_FILENAMES);
    const noticeFile = readFirstExisting(dir, NOTICE_FILENAMES);

    sections.push('------------------------------------------------------------------------');
    sections.push(`${name}@${manifest.version ?? 'unknown'} (${licenseField})`);
    if (typeof manifest.homepage === 'string' && manifest.homepage !== '') {
      sections.push(`Homepage: ${manifest.homepage}`);
    }
    sections.push('------------------------------------------------------------------------');
    sections.push('');
    if (licenseFile !== undefined) {
      sections.push(licenseFile.content);
    } else {
      sections.push(`License: ${licenseField}`);
    }
    if (noticeFile !== undefined) {
      sections.push('');
      sections.push(`[${noticeFile.filename}]`);
      sections.push(noticeFile.content);
    }
    sections.push('');
  }

  const outDir = path.join(appDirectory, 'dist');
  mkdirSync(outDir, { recursive: true });
  const outPath = path.join(outDir, 'THIRD-PARTY-NOTICES.txt');
  writeFileSync(outPath, `${sections.join('\n')}\n`, 'utf8');
  return outPath;
}

if (process.argv[1] === fileURLToPath(import.meta.url)) {
  const written = generateThirdPartyNotices();
  console.log(`cellforge: wrote ${path.relative(appDirectory, written)}`);
}
