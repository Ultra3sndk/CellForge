/// <reference types="node" />
// Node types are opted into for this test file only: `@cellforge/model` source
// files must stay free of both Node and DOM dependencies.

import { readdirSync, readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

const sourceDirectory = fileURLToPath(new URL('../src', import.meta.url));
const tsconfigPath = fileURLToPath(new URL('../tsconfig.json', import.meta.url));

/**
 * Lists every TypeScript source file under `packages/model/src`.
 */
function sourceFiles(): string[] {
  return readdirSync(sourceDirectory, { recursive: true, encoding: 'utf8' })
    .filter((entry) => entry.endsWith('.ts'))
    .map((entry) => `${sourceDirectory}/${entry.replace(/\\/g, '/')}`);
}

/**
 * Removes line and block comments so JSDoc prose ("this process", "the document")
 * does not trigger identifier checks.
 */
function stripComments(source: string): string {
  return source
    .replace(/\/\*[\s\S]*?\*\//g, '')
    .replace(/\/\/[^\n]*/g, '');
}

describe('model portability', () => {
  it('never imports any node:* module', () => {
    const pattern = /(?:from\s+|import\s*\(\s*|require\s*\(\s*)['"]node:/;
    const offenders = sourceFiles().filter((file) => pattern.test(stripComments(readFileSync(file, 'utf8'))));
    expect(offenders).toEqual([]);
  });

  it('never references Node or DOM globals (Buffer, process, window, document)', () => {
    const pattern = /\b(?:Buffer|process|window|document)\b/;
    const offenders = sourceFiles().filter((file) => pattern.test(stripComments(readFileSync(file, 'utf8'))));
    expect(offenders).toEqual([]);
  });

  it('keeps tsconfig free of Node types and DOM libs', () => {
    const config = JSON.parse(readFileSync(tsconfigPath, 'utf8')) as {
      compilerOptions?: { types?: string[]; lib?: string[] };
    };
    expect(config.compilerOptions?.types ?? []).not.toContain('node');
    expect(config.compilerOptions?.lib ?? []).not.toContain('DOM');
  });
});
