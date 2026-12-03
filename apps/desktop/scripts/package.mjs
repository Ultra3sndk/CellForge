/**
 * Packaging.
 *
 * Builds the application and hands it to electron-builder for one platform at a
 * time. Each platform must be packaged on its own operating system: signing and
 * notarization are host-specific, and a cross-built macOS image cannot be signed.
 *
 * What the package contains is then audited, because a claim about it is worth
 * what it is checked with: this archive shipped 180 MB — the whole dependency
 * tree, its sources, and every source map — while the configuration said no
 * dependency tree was shipped at all.
 */

import { spawn, spawnSync } from 'node:child_process';
import { readdirSync, readFileSync, statSync } from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const appDirectory = fileURLToPath(new URL('..', import.meta.url));
const platform = process.argv[2];

/** electron-builder target flags, keyed by the platform argument. */
const TARGETS = {
  win: ['--win', '--x64'],
  mac: ['--mac', '--universal'],
  linux: ['--linux', '--x64'],
};

/**
 * Host OS each packaging target must run on.
 *
 * Cross-builds are refused by default: unsigned installers are still
 * host-specific (NSIS needs Windows tooling; AppImage/deb need Linux; a macOS
 * universal image must be produced on macOS). Override with
 * `CELLFORGE_FORCE_PACKAGE=1` only when you knowingly accept a broken or
 * incomplete artefact.
 */
const HOST_FOR = {
  win: 'win32',
  mac: 'darwin',
  linux: 'linux',
};

if (platform === undefined || !(platform in TARGETS)) {
  console.error(`Usage: node scripts/package.mjs <${Object.keys(TARGETS).join('|')}>`);
  process.exit(2);
}

const requiredHost = HOST_FOR[platform];
if (process.platform !== requiredHost && process.env.CELLFORGE_FORCE_PACKAGE !== '1') {
  console.error(
    `cellforge: packaging "${platform}" requires ${requiredHost} (this host is ${process.platform}). ` +
      `Build unsigned installers locally on each OS: pnpm package:win | package:mac | package:linux. ` +
      `Set CELLFORGE_FORCE_PACKAGE=1 only to force a cross-build attempt.`,
  );
  process.exit(2);
}

if (process.env.CELLFORGE_CSC_LINK || process.env.CSC_LINK || process.env.CSC_KEY_PASSWORD) {
  // Signing is a deliberate no for private distribution (decision 2026-10-13).
  // Refusing env-based signing here keeps an accidental certificate out of CI/local runs.
  if (process.env.CELLFORGE_ALLOW_SIGNING !== '1') {
    console.error(
      'cellforge: signing env vars are set, but unsigned builds are the default. ' +
        'Unset CSC_* / CELLFORGE_CSC_* or set CELLFORGE_ALLOW_SIGNING=1 after reading docs/DISTRIBUTION.md.',
    );
    process.exit(2);
  }
}

const built = spawnSync('pnpm', ['run', 'build'], { cwd: appDirectory, stdio: 'inherit', shell: true });
if (built.status !== 0) process.exit(built.status ?? 1);

const child = spawn(
  'pnpm',
  ['exec', 'electron-builder', '--config', 'electron-builder.config.mjs', ...TARGETS[platform]],
  { cwd: appDirectory, stdio: 'inherit', shell: true },
);
child.on('exit', (code) => {
  if (code !== 0) process.exit(code ?? 1);
  const problems = [...auditArchives(), ...auditBundles()];
  process.exit(problems.length === 0 ? 0 : 1);
});

/**
 * Lists every file under a directory.
 *
 * @param directory Directory to walk.
 * @returns The file paths it holds.
 */
function filesUnder(directory) {
  const found = [];
  for (const entry of readdirSync(directory, { withFileTypes: true })) {
    const where = path.join(directory, entry.name);
    if (entry.isDirectory()) found.push(...filesUnder(where));
    else found.push(where);
  }
  return found;
}

/**
 * Reads the entries an `app.asar` archive holds.
 *
 * The format starts with the header's size and then the header itself, as JSON:
 * everything after it is the payload the sizes refer to.
 *
 * @param archive Archive to read.
 * @returns One entry per file, with its path inside the archive and its size.
 */
function entriesOf(archive) {
  const buffer = readFileSync(archive);
  const headerSize = buffer.readUInt32LE(12);
  const header = JSON.parse(buffer.subarray(16, 16 + headerSize).toString('utf8'));
  const entries = [];

  /**
   * Walks the header's tree.
   *
   * @param node Directory node to walk.
   * @param prefix Path built so far.
   */
  const walk = (node, prefix) => {
    for (const [name, value] of Object.entries(node.files ?? {})) {
      const where = prefix === '' ? name : `${prefix}/${name}`;
      if (value.files !== undefined) walk(value, where);
      else entries.push({ path: where, size: Number(value.size ?? 0) });
    }
  };

  walk(header, '');
  return entries;
}

/**
 * Checks what the packaged applications carry.
 *
 * @returns One message per archive that carries something it should not.
 */
function auditArchives() {
  const release = path.join(appDirectory, 'release');
  if (!statSync(release, { throwIfNoEntry: false })?.isDirectory()) return [];
  const archives = filesUnder(release).filter((file) => file.endsWith('app.asar'));
  const problems = [];

  for (const archive of archives) {
    const entries = entriesOf(archive);
    const total = entries.reduce((sum, entry) => sum + entry.size, 0);
    const shipped = [
      ['source maps', (entry) => entry.path.endsWith('.map')],
      ['TypeScript sources', (entry) => /\.(ts|tsx|mts|cts)$/.test(entry.path)],
      ['dependencies', (entry) => entry.path.startsWith('node_modules/')],
    ];
    console.log(
      `cellforge: ${path.relative(appDirectory, archive)} — ${entries.length} fichiers, ${(total / 1048576).toFixed(1)} Mo`,
    );
    for (const [what, matches] of shipped) {
      const found = entries.filter(matches);
      if (found.length === 0) continue;
      const bytes = found.reduce((sum, entry) => sum + entry.size, 0);
      problems.push(
        `${path.relative(appDirectory, archive)} ships ${found.length} ${what} (${(bytes / 1048576).toFixed(1)} Mo),`
          + ` for example ${found[0].path}`,
      );
    }
    for (const requiredPath of ['package.json', 'dist/main/main.js', 'dist/preload/preload.cjs', 'dist/renderer/index.html']) {
      if (!entries.some((entry) => entry.path === requiredPath)) {
        problems.push(`${path.relative(appDirectory, archive)} is missing ${requiredPath}`);
      }
    }
    const notices = entries.find((entry) => entry.path === 'dist/THIRD-PARTY-NOTICES.txt');
    if (notices === undefined || notices.size < 1024) {
      problems.push(`${path.relative(appDirectory, archive)} is missing dist/THIRD-PARTY-NOTICES.txt`);
    }
  }

  for (const problem of problems) console.error(`cellforge: ${problem}`);
  return problems;
}

/**
 * Checks that the application carries the icon it declares.
 *
 * An icon is a product decision, and the one thing worse than a missing icon is
 * an application that announces one and does not hold it: the Dock falls back to
 * the generic Electron mark, which is what this check exists to notice.
 *
 * @returns One message per bundle that declares an icon it does not carry.
 */
function auditBundles() {
  const release = path.join(appDirectory, 'release');
  if (!statSync(release, { throwIfNoEntry: false })?.isDirectory()) return [];
  const problems = [];

  // Only the application itself: the bundle carries helper applications of its
  // own — a renderer, a GPU process — which declare no icon because nobody sees
  // them, and auditing those reports two failures on every packaging.
  const bundles = filesUnder(release).filter((file) => {
    if (!file.endsWith('.app/Contents/Info.plist')) return false;
    return path.relative(release, file).split(path.sep).length === 4;
  });

  for (const plist of bundles) {
    const declared = /<key>CFBundleIconFile<\/key>\s*<string>([^<]+)<\/string>/.exec(readFileSync(plist, 'utf8'))?.[1];
    if (declared === undefined) {
      problems.push(`${path.relative(appDirectory, plist)} declares no icon`);
      continue;
    }
    const icon = path.join(
      path.dirname(plist),
      'Resources',
      declared.endsWith('.icns') ? declared : `${declared}.icns`,
    );
    if (!statSync(icon, { throwIfNoEntry: false })?.isFile()) {
      problems.push(`${path.relative(appDirectory, plist)} declares ${declared}, which the bundle does not hold`);
      continue;
    }
    console.log(`cellforge: ${path.relative(appDirectory, icon)} — ${(statSync(icon).size / 1024).toFixed(0)} Ko`);
  }

  for (const problem of problems) console.error(`cellforge: ${problem}`);
  return problems;
}
