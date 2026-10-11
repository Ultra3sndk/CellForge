/// <reference types="node" />
// Node types are opted into for this file only: the package under test must stay
// free of them, and the first assertion below enforces exactly that.

import { readdirSync, readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

const sourceDirectory = fileURLToPath(new URL('../src', import.meta.url));

/**
 * Lists the package sources.
 *
 * @returns Absolute paths of every TypeScript file under `src`.
 */
function sourceFiles(): string[] {
  return readdirSync(sourceDirectory, { recursive: true, encoding: 'utf8' })
    .filter((entry) => entry.endsWith('.ts'))
    .map((entry) => `${sourceDirectory}/${entry.replace(/\\/g, '/')}`);
}

describe('portability', () => {
  it('never imports a Node built-in, so it also runs in a browser worker', () => {
    const offenders = sourceFiles().filter((file) => /from\s+'node:/.test(readFileSync(file, 'utf8')));
    expect(offenders).toEqual([]);
  });

  it('reaches the file system only through the caller', () => {
    const offenders = sourceFiles().filter((file) => /readFileSync|writeFileSync|promises\)/.test(readFileSync(file, 'utf8')));
    expect(offenders).toEqual([]);
  });
});
