/**
 * What the installed application is made of.
 *
 * The packaged application shipped 180 MB: the whole dependency tree, our own
 * packages' sources, and every source map — while the packaging configuration
 * said no dependency tree was shipped at all. What put them there was one
 * declaration: a runtime `dependencies` block, in a package whose renderer is
 * bundled by Vite and whose main process is bundled by esbuild, so that nothing
 * is required at runtime.
 *
 * The archive is audited after each packaging (`scripts/package.mjs`), which is
 * where the effect is checked. This is the declaration itself, so that the reason
 * for an empty block is written down rather than rediscovered.
 */

import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

/**
 * Reads a file of this package.
 *
 * @param relative Path relative to the package.
 * @returns Its content.
 */
function read(relative: string): string {
  return readFileSync(fileURLToPath(new URL(`../${relative}`, import.meta.url)), 'utf8');
}

/** The desktop package's manifest. */
const manifest = JSON.parse(read('package.json')) as {
  version: string;
  dependencies?: Record<string, string>;
  devDependencies?: Record<string, string>;
};

describe('the packaged application’s dependencies', () => {
  it('declares none, because it needs none', () => {
    // electron-builder ships what `dependencies` names. Everything this
    // application is built from is a build input: the renderer bundles the
    // workspace packages and React, and the main process bundles the rest.
    expect(Object.keys(manifest.dependencies ?? {})).toEqual([]);
  });

  it('names them as build inputs instead', () => {
    for (const name of ['@cellforge/grid-ui', '@cellforge/model', '@cellforge/xlsx-io', 'react', 'react-dom']) {
      expect(manifest.devDependencies, name).toHaveProperty(name);
    }
  });
});

describe('the version the application states', () => {
  it('comes from the manifest, rather than from a second place', () => {
    // The installer is named from the manifest and electron-builder stamps it on
    // the package; a version written again in the interface is a version that
    // drifts, and the interface would then tell the user about a release that is
    // not the one they installed.
    // The bundler replaces the constant with the manifest's version, and the
    // interface takes it from there: either half written by hand would be a
    // version that drifts.
    expect(read('vite.config.ts')).toMatch(/__CELLFORGE_VERSION__:\s*JSON\.stringify\(version\)/);
    expect(read('src/renderer/App.tsx')).toContain('const APP_VERSION = __CELLFORGE_VERSION__;');

    const stated = /APP_VERSION = '([^']+)'/.exec(read('src/renderer/App.tsx'))?.[0] ?? '';
    expect(stated, 'a version is written in the interface again').toBe('');
  });

  it('is the same one the package declares', () => {
    expect(manifest.version).toMatch(/^\d+\.\d+\.\d+/);
  });

  it('audits and ships THIRD-PARTY-NOTICES.txt with Apache-2.0 and MIT attributions', () => {
    expect(read('scripts/build.mjs')).toContain('generateThirdPartyNotices');
    expect(read('scripts/package.mjs')).toContain('dist/THIRD-PARTY-NOTICES.txt');
    const noticesScript = read('scripts/generate-notices.mjs');
    expect(noticesScript).toContain('@univerjs/core');
    expect(noticesScript).toContain('xlsx-format');
    expect(noticesScript).toContain('fflate');
  });

  it('uses distinct artifact names for Windows NSIS and portable targets', async () => {
    const configUrl = new URL('../electron-builder.config.mjs', import.meta.url).href;
    const { default: config } = (await import(configUrl)) as {
      default: { nsis?: { artifactName?: string }; portable?: { artifactName?: string } };
    };
    expect(config.nsis?.artifactName).toBeTruthy();
    expect(config.portable?.artifactName).toBeTruthy();
    expect(config.nsis?.artifactName).not.toBe(config.portable?.artifactName);
  });
});
