/**
 * Renders an HTML document to PDF with the Electron already in this repository.
 *
 * A document that has to be read by a person is not a build artefact, but it
 * should be reproducible: the source is `docs/CAPACITES.html`, and this is what
 * turns it into the PDF that gets handed over. Electron is the only renderer
 * installed here that prints CSS to A4 properly, and the application already
 * depends on it.
 *
 * Usage: node scripts/print-pdf.mjs <source.html> <output.pdf>
 */

import { spawn } from 'node:child_process';
import { existsSync, mkdirSync, rmSync, writeFileSync } from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

import electronPath from 'electron';

const appDirectory = fileURLToPath(new URL('..', import.meta.url));
const [source, target] = process.argv.slice(2);
if (source === undefined || target === undefined) {
  console.error('usage: node scripts/print-pdf.mjs <source.html> <output.pdf>');
  process.exit(2);
}
if (!existsSync(source)) {
  console.error(`cellforge: no such document: ${source}`);
  process.exit(1);
}

/**
 * The renderer, written out because Electron takes a file to run and the main
 * process cannot be a module this script imports.
 *
 * @returns The path of the renderer it wrote.
 */
function renderer() {
  const cacheDirectory = path.join(appDirectory, '.cache');
  mkdirSync(cacheDirectory, { recursive: true });
  const file = path.join(cacheDirectory, 'print-pdf-main.cjs');
  writeFileSync(
    file,
    `const { app, BrowserWindow } = require('electron');
const { writeFileSync } = require('node:fs');

app.whenReady()
  .then(async () => {
    const [source, target] = process.argv.slice(2).filter((argument) => !argument.startsWith('-'));
    const window = new BrowserWindow({ show: false, width: 900, height: 1200 });
    await window.loadFile(source);
    const pdf = await window.webContents.printToPDF({
      pageSize: 'A4',
      printBackground: true,
      preferCSSPageSize: true,
    });
    writeFileSync(target, pdf);
    app.exit(0);
  })
  .catch((error) => {
    console.error(error instanceof Error ? error.stack ?? error.message : String(error));
    app.exit(1);
  });
`,
    'utf8',
  );
  return file;
}

const scriptPath = renderer();
let status;
try {
  const child = spawn(electronPath, [scriptPath, path.resolve(source), path.resolve(target)], {
    stdio: 'inherit',
  });
  status = await new Promise((resolve, reject) => {
    child.on('error', reject);
    child.on('exit', resolve);
  });
} finally {
  rmSync(scriptPath, { force: true });
}

if (status !== 0) {
  console.error(`cellforge: the renderer failed with exit code ${String(status)}`);
  process.exit(status ?? 1);
}
console.log(`cellforge: wrote ${target}`);
