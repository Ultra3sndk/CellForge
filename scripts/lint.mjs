/**
 * Local lint gate (no ESLint in this repo).
 *
 * Checks that stay cheap and that typecheck does not cover: packaging targets
 * remain unsigned, CSP production placeholder is intact, and the LibreOffice /
 * Excel harness entrypoints exist. Run via `pnpm lint`.
 */

import { readFileSync, existsSync } from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const root = fileURLToPath(new URL('..', import.meta.url));
const problems = [];

/**
 * @param {boolean} ok Condition that must hold.
 * @param {string} message Failure message.
 */
function check(ok, message) {
  if (!ok) problems.push(message);
}

const builder = readFileSync(path.join(root, 'apps/desktop/electron-builder.config.mjs'), 'utf8');
check(builder.includes('forceCodeSigning: false'), 'electron-builder must keep forceCodeSigning: false');
check(builder.includes('notarize: false'), 'electron-builder must keep notarize: false');
check(/target:\s*'nsis'/.test(builder) || builder.includes("target: 'nsis'"), 'Windows NSIS target missing');
check(builder.includes("target: 'dmg'") || /target:\s*'dmg'/.test(builder), 'macOS dmg target missing');
check(builder.includes("target: 'AppImage'") || /target:\s*'AppImage'/.test(builder), 'Linux AppImage target missing');
check(builder.includes("target: 'deb'") || /target:\s*'deb'/.test(builder), 'Linux deb target missing');
check(builder.includes("target: 'portable'") || /target:\s*'portable'/.test(builder), 'Windows portable target missing');

const html = readFileSync(path.join(root, 'apps/desktop/src/renderer/index.html'), 'utf8');
check(html.includes('__CELLFORGE_CSP_CONNECT__'), 'CSP connect-src placeholder missing from index.html');
check(!/connect-src[^"]*localhost/.test(html.replace('__CELLFORGE_CSP_CONNECT__', '')), 'prod HTML must not hard-code localhost in CSP');
check(html.includes("object-src 'none'"), "CSP must include object-src 'none'");
check(html.includes("base-uri 'none'"), "CSP must include base-uri 'none'");
check(html.includes("form-action 'none'"), "CSP must include form-action 'none'");

check(existsSync(path.join(root, 'tools/libreoffice/README.md')), 'LibreOffice harness README missing');
check(existsSync(path.join(root, 'tools/excel/verify-roundtrip.ps1')), 'Excel COM script missing');
check(existsSync(path.join(root, 'apps/desktop/scripts/package.mjs')), 'package.mjs missing');
check(existsSync(path.join(root, 'apps/desktop/scripts/bundle-preload.mjs')), 'bundle-preload.mjs missing');

const tsconfig = JSON.parse(readFileSync(path.join(root, 'tsconfig.base.json'), 'utf8'));
check(tsconfig.compilerOptions?.noUnusedLocals === true, 'tsconfig.base.json must enable noUnusedLocals');
check(tsconfig.compilerOptions?.noUnusedParameters === true, 'tsconfig.base.json must enable noUnusedParameters');

const pkg = JSON.parse(readFileSync(path.join(root, 'package.json'), 'utf8'));
for (const script of ['package:win', 'package:mac', 'package:linux', 'typecheck', 'test', 'verify:xlsx']) {
  check(typeof pkg.scripts?.[script] === 'string', `root script "${script}" missing`);
}
check(
  pkg.scripts?.['verify:xlsx'] === 'vitest run tools/xlsx-verify/test',
  'verify:xlsx must run the entire tools/xlsx-verify/test suite',
);

if (problems.length > 0) {
  console.error('cellforge lint failed:');
  for (const problem of problems) console.error(`  - ${problem}`);
  process.exit(1);
}

console.log('cellforge lint ok');
