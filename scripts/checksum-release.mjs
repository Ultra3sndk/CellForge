/**
 * SHA-256 checksums for artefacts under `apps/desktop/release/`.
 *
 * Private distribution has no code signature (decision 2026-10-13). A checksum
 * file is what a trusted channel can still verify. Writes
 * `apps/desktop/release/SHA256SUMS.txt` and prints the same lines.
 */

import { createHash } from 'node:crypto';
import { readdirSync, readFileSync, statSync, writeFileSync } from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const release = fileURLToPath(new URL('../apps/desktop/release', import.meta.url));

if (!statSync(release, { throwIfNoEntry: false })?.isDirectory()) {
  console.error(`cellforge: no release directory at ${release}. Build with pnpm package:mac (or win/linux) first.`);
  process.exit(2);
}

/** @param {string} directory */
function filesUnder(directory) {
  const found = [];
  for (const entry of readdirSync(directory, { withFileTypes: true })) {
    const where = path.join(directory, entry.name);
    if (entry.isDirectory()) found.push(...filesUnder(where));
    else found.push(where);
  }
  return found;
}

const artefacts = filesUnder(release).filter((file) => {
  const base = path.basename(file);
  if (base === 'SHA256SUMS.txt') return false;
  if (base.endsWith('.blockmap')) return false;
  if (base.endsWith('.yml') || base.endsWith('.yaml')) return false;
  return /\.(dmg|exe|AppImage|deb|zip|msi)$/i.test(base) || base.endsWith('.asar');
});

if (artefacts.length === 0) {
  console.error('cellforge: no installers or app.asar found under release/.');
  process.exit(2);
}

const lines = artefacts
  .sort((a, b) => a.localeCompare(b))
  .map((file) => {
    const hash = createHash('sha256').update(readFileSync(file)).digest('hex');
    const relative = path.relative(release, file).split(path.sep).join('/');
    return `${hash}  ${relative}`;
  });

const out = path.join(release, 'SHA256SUMS.txt');
writeFileSync(out, `${lines.join('\n')}\n`);
console.log(lines.join('\n'));
console.log(`cellforge: wrote ${out}`);
