import { fileURLToPath } from 'node:url';

import { defineConfig } from 'vitest/config';

/**
 * Workspace packages are consumed as TypeScript source by the test runner and by
 * Vite, so no build step is required before running tests. The same aliases are
 * declared in `apps/desktop/vite.config.ts` for the renderer bundler.
 *
 * `resolve.alias` deliberately duplicates both file-extension-less and prefixed
 * forms, because sources import packages by their public name only.
 */
const packageAliases = [
  ['@cellforge/model', 'packages/model/src/index.ts'],
  ['@cellforge/xlsx-io', 'packages/xlsx-io/src/index.ts'],
  ['@cellforge/engine', 'packages/engine/src/index.ts'],
  ['@cellforge/grid-ui', 'packages/grid-ui/src/index.ts'],
] as const;

export default defineConfig({
  define: {
    __CELLFORGE_VERSION__: JSON.stringify('0.1.0-test'),
  },
  resolve: {
    alias: packageAliases.map(([name, relativePath]) => ({
      find: name,
      replacement: fileURLToPath(new URL(relativePath, import.meta.url)),
    })),
  },
  test: {
    include: [
      'packages/*/test/**/*.test.{ts,tsx}',
      'apps/*/test/**/*.test.{ts,tsx}',
      'tools/**/test/**/*.test.ts',
    ],
    environment: 'node',
    testTimeout: 30_000,
    coverage: {
      provider: 'v8',
      reporter: ['text', 'lcov'],
      include: [
        'packages/model/src/**/*.ts',
        'packages/xlsx-io/src/**/*.ts',
        'packages/engine/src/**/*.ts',
        'packages/grid-ui/src/**/*.{ts,tsx}',
        'apps/desktop/src/**/*.{ts,tsx}',
      ],
      exclude: ['**/*.d.ts', '**/xlsx-types.ts', '**/index.ts', '**/main.tsx'],
      thresholds: {
        // Floors, not aspirations: raise them as the suites grow. Critical IO,
        // model, and engine packages must not regress below these lines unnoticed.
        'packages/model/src/**/*.ts': { lines: 80, functions: 80, statements: 80 },
        'packages/xlsx-io/src/**/*.ts': { lines: 75, functions: 75, statements: 75 },
        'packages/engine/src/**/*.ts': { lines: 80, functions: 80, statements: 80 },
      },
    },
  },
});
