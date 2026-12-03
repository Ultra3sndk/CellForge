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

/** Hyphenation languages kept from `@univerjs/engine-render` (CellForge supports FR and EN). */
const KEPT_HYPHENATION_LANGS = new Set(['fr', 'en-us', 'en-gb']);

/**
 * Strips unused TeX hyphenation pattern dynamic imports from `@univerjs/engine-render`.
 *
 * Univer ships 76 hyphenation pattern modules (`hu`, `cu`, `sa`, `grc`, … totalling ~6 MB
 * of raw JS). Removing entries other than `fr`, `en-us`, and `en-gb` from `PATTERN_LOADERS`
 * prevents Vite/Rolldown from emitting 73 dead chunks into `dist/renderer/assets/` and
 * `app.asar`, while `load(lang)` returns cleanly (`if (!loader) return;`) if any other
 * language is ever requested.
 */
function trimUniverHyphenation(): Plugin {
  const loaderLine = /^\s*\["([a-z0-9-]+)"\]:\s*\(\)\s*=>\s*import\("\.\/[^"]+"\),?\r?\n/gm;
  return {
    name: 'cellforge-trim-univer-hyphenation',
    transform(code, id) {
      if (!id.includes('@univerjs') || !id.includes('engine-render')) return null;
      if (!code.includes('PATTERN_LOADERS')) return null;
      const trimmed = code.replace(loaderLine, (match, lang: string) =>
        KEPT_HYPHENATION_LANGS.has(lang) ? match : '',
      );
      if (trimmed === code) return null;
      return { code: trimmed, map: null };
    },
  };
}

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
  plugins: [react(), trimUniverHyphenation(), contentSecurityPolicy(command)],
  define: {
    __CELLFORGE_VERSION__: JSON.stringify(version),
  },
  resolve: {
    alias: packageAliases.map(([name, relativePath]) => ({
      find: name,
      replacement: fileURLToPath(new URL(relativePath, import.meta.url)),
    })),
  },
  worker: {
    format: 'es',
  },
  build: {
    outDir: fileURLToPath(new URL('./dist/renderer', import.meta.url)),
    emptyOutDir: true,
    sourcemap: true,
    chunkSizeWarningLimit: 6144,
    rolldownOptions: {
      output: {
        codeSplitting: {
          groups: [
            { name: 'univer-render', test: /node_modules[\\/].*@univerjs[\\/]engine-render/, priority: 30 },
            { name: 'univer-formula', test: /node_modules[\\/].*@univerjs[\\/](?:engine-formula|sheets-formula)/, priority: 28 },
            { name: 'univer-ui', test: /node_modules[\\/].*@univerjs[\\/](?:design|ui|sheets-ui|docs-ui|preset-sheets-core)/, priority: 25 },
            { name: 'univer-core', test: /node_modules[\\/].*@univerjs[\\/]/, priority: 20 },
            { name: 'react', test: /node_modules[\\/](?:react|react-dom|scheduler)[\\/]/, priority: 15 },
            { name: 'xlsx-io', test: /(?:packages[\\/]xlsx-io|node_modules[\\/](?:xlsx-format|fflate))/, priority: 10 },
          ],
        },
      },
    },
  },
  server: {
    strictPort: true,
  },
}));
