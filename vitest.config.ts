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
  resolve: {
    alias: packageAliases.map(([name, relativePath]) => ({
      find: name,
      replacement: fileURLToPath(new URL(relativePath, import.meta.url)),
    })),
  },
  test: {
    include: ['packages/*/test/**/*.test.ts', 'apps/*/test/**/*.test.ts', 'tools/**/test/**/*.test.ts'],
    environment: 'node',
    testTimeout: 30_000,
  },
});
