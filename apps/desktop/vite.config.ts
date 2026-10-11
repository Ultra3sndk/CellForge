/**
 * Renderer bundler configuration.
 *
 * The renderer is the only bundled part of the application: the main process and
 * the preload bridge are compiled by TypeScript alone, which keeps the shell free
 * of a build step. Workspace packages are aliased to their sources so the grid
 * can be loaded through the public package names without a prior build of each
 * package.
 */

import { fileURLToPath } from 'node:url';

import react from '@vitejs/plugin-react';
import { defineConfig } from 'vite';

const packageAliases = [
  // Must precede the package alias: Vite matches aliases as string prefixes, so
  // the more specific specifier wins only when it is listed first.
  ['@cellforge/grid-ui/styles.css', '../../packages/grid-ui/src/styles.css'],
  ['@cellforge/model', '../../packages/model/src/index.ts'],
  ['@cellforge/xlsx-io', '../../packages/xlsx-io/src/index.ts'],
  ['@cellforge/grid-ui', '../../packages/grid-ui/src/index.ts'],
  ['@cellforge/engine', '../../packages/engine/src/index.ts'],
] as const;

export default defineConfig({
  root: fileURLToPath(new URL('./src/renderer', import.meta.url)),
  // Relative asset URLs, because the packaged application loads the page from disk.
  base: './',
  plugins: [react()],
  resolve: {
    alias: packageAliases.map(([name, relativePath]) => ({
      find: name,
      replacement: fileURLToPath(new URL(relativePath, import.meta.url)),
    })),
  },
  build: {
    outDir: fileURLToPath(new URL('./dist/renderer', import.meta.url)),
    emptyOutDir: true,
    // A spreadsheet must start fast: the bundle is split so the shell paints
    // before the grid library is parsed.
    sourcemap: true,
    chunkSizeWarningLimit: 4096,
  },
  server: {
    strictPort: true,
  },
});
