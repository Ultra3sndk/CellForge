/**
 * Where the product's words live.
 *
 * A sentence a user can read has to come from a dictionary, or it is written in
 * one language and shipped in all of them. That is not a theory here: the menu was
 * French in an English window, then the native dialogs, then the compatibility
 * report — each found by looking, not by remembering.
 *
 * This test does the looking. It walks the product's sources and refuses an
 * accented sentence outside the dictionaries, so the next one is caught by the
 * suite rather than by a reader. The list of dictionaries is part of the test:
 * adding a module that speaks to the user means writing its sentences somewhere
 * this list names, which is a decision rather than an oversight.
 */

import { readFileSync, readdirSync, statSync } from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

/** The repository root, from this test file. */
const root = fileURLToPath(new URL('../../..', import.meta.url));

/**
 * Modules that hold user-facing sentences, and may therefore speak French.
 *
 * Each one is a dictionary the interface or the system reads from, keyed by a
 * locale. A module that is not on this list states no sentence a user can read.
 */
const DICTIONARIES = new Set([
  // The window's own strings, in the interface package.
  path.join('packages', 'grid-ui', 'src', 'i18n.ts'),
  // What the window says beyond the shell: the compatibility report, which names
  // features and is rendered in the reader's language.
  path.join('apps', 'desktop', 'src', 'renderer', 'app-copy.ts'),
  // What the system draws: the menu.
  path.join('apps', 'desktop', 'src', 'main', 'menu-template.ts'),
  // And the native dialogs.
  path.join('apps', 'desktop', 'src', 'main', 'dialog-copy.ts'),
]);

/** Directories the product's sources live in, relative to the root. */
const SOURCE_ROOTS = ['apps/desktop/src', 'packages/grid-ui/src', 'packages/model/src', 'packages/xlsx-io/src', 'packages/engine/src'];

/**
 * Lists the source files under a directory.
 *
 * @param directory Directory to walk.
 * @returns The `.ts`, `.tsx`, and `.cts` files it holds, as paths relative to the root.
 */
function sourceFiles(directory: string): string[] {
  const found: string[] = [];
  for (const entry of readdirSync(path.join(root, directory))) {
    const relative = path.join(directory, entry);
    if (statSync(path.join(root, relative)).isDirectory()) {
      found.push(...sourceFiles(relative));
      continue;
    }
    if (relative.endsWith('.ts') || relative.endsWith('.tsx') || relative.endsWith('.cts')) found.push(relative);
  }
  return found;
}

/** A string literal holding a French word, and where it is. */
const ACCENTED_LITERAL = /['"`][^'"`]*[éèêëàâçîïôûùÉÈÊÀÂÇÎÏÔÛÙ][^'"`]*['"`]/;

/**
 * Reports whether a line is a comment rather than code.
 *
 * The product's code comments are written in English, like the rest of the code;
 * what is being looked for is a sentence a user can read.
 *
 * @param line Line to test.
 * @returns `true` when the line is part of a comment.
 */
function isComment(line: string): boolean {
  const trimmed = line.trim();
  return trimmed.startsWith('*') || trimmed.startsWith('//') || trimmed.startsWith('/*');
}

describe('the product’s sentences', () => {
  it('are all written in a dictionary, and nowhere else', () => {
    const offenders: string[] = [];

    for (const directory of SOURCE_ROOTS) {
      for (const relative of sourceFiles(directory)) {
        if (DICTIONARIES.has(relative)) continue;
        readFileSync(path.join(root, relative), 'utf8')
          .split('\n')
          .forEach((line, index) => {
            if (isComment(line) || !ACCENTED_LITERAL.test(line)) return;
            offenders.push(`${relative}:${String(index + 1)} — ${line.trim()}`);
          });
      }
    }

    expect(
      offenders,
      `A sentence a user can read belongs in a dictionary (see DICTIONARIES in this test), so that it can be`
        + ` translated once rather than found again later:\n${offenders.join('\n')}`,
    ).toEqual([]);
  });

  it('scans the sources it claims to scan', () => {
    // A walk that finds nothing passes whatever it is looking for: the three
    // dictionaries below are files that certainly hold French.
    const files = SOURCE_ROOTS.flatMap((directory) => sourceFiles(directory));

    // A floor, not a count: the walk has to reach the product's sources, and a
    // walk that returns a handful of files would pass a scan that looks for
    // nothing.
    expect(files.length).toBeGreaterThan(30);
    for (const dictionary of DICTIONARIES) expect(files, dictionary).toContain(dictionary);
    expect(files).toContain(path.join('apps', 'desktop', 'src', 'preload', 'preload.cts'));
    expect(files).toContain(path.join('apps', 'desktop', 'src', 'shared', 'ipc.cts'));
  });
});
