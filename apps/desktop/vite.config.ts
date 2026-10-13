/**
 * Renderer bundler configuration.
 *
 * The renderer is the only bundled part of the application: the main process and
 * the preload bridge are compiled by TypeScript alone, which keeps the shell free
 * of a build step. Workspace packages are aliased to their sources so the grid
 * can be loaded through the public package names without a prior build of each
 * package.
 */

import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import react from '@vitejs/plugin-react';
import { defineConfig, type Plugin } from 'vite';

/**
 * Injects the CSP `connect-src` extras for the current Vite mode.
 *
 * Production packages must not allow localhost WebSocket/HTTP; the Vite
 * development server needs both. Style `'unsafe-inline'` stays in both modes:
 * Univer applies dynamic styles that a hash/nonce CSP would reject today.
 *
 * @param command Vite command being run.
 * @returns Plugin rewriting the CSP placeholder in `index.html`.
 */
function contentSecurityPolicy(command: 'build' | 'serve'): Plugin {
  const connectExtras = command === 'serve' ? ' ws://localhost:* http://localhost:*' : '';
  return {
    name: 'cellforge-csp',
    transformIndexHtml(html) {
      return html.replaceAll('__CELLFORGE_CSP_CONNECT__', connectExtras);
    },
  };
}

/**
 * Version of the application being built.
 *
 * Read from the manifest, which is also what names the installers and what
 * electron-builder stamps on them: the interface says the version of the package
 * it came in, and there is one place to change it.
 */
const { version } = JSON.parse(
  readFileSync(fileURLToPath(new URL('./package.json', import.meta.url)), 'utf8'),
) as { version: string };

const packageAliases = [
  // Must precede the package alias: Vite matches aliases as string prefixes, so
  // the more specific specifier wins only when it is listed first.
  ['@cellforge/grid-ui/styles.css', '../../packages/grid-ui/src/styles.css'],
  ['@cellforge/model', '../../packages/model/src/index.ts'],
  ['@cellforge/xlsx-io', '../../packages/xlsx-io/src/index.ts'],
  ['@cellforge/grid-ui', '../../packages/grid-ui/src/index.ts'],
  ['@cellforge/engine', '../../packages/engine/src/index.ts'],
] as const;

export default defineConfig(({ command }) => ({
  root: fileURLToPath(new URL('./src/renderer', import.meta.url)),
  // Relative asset URLs, because the packaged application loads the page from disk.
  base: './',
  plugins: [react(), contentSecurityPolicy(command)],
  define: {
    __CELLFORGE_VERSION__: JSON.stringify(version),
  },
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
}));
