/**
 * Cross-check with an independent reader.
 *
 * The unit tests prove that this project's reader and its writer agree. Both
 * sides of that agreement share a lineage — `xlsx-format` is a SheetJS
 * derivative — so agreeing could still mean sharing the same mistake. This
 * harness writes a workbook with every style part the home-made OOXML layer is
 * responsible for, then has `openpyxl` read it: a Python implementation that
 * shares none of this code.
 *
 * The check is skipped when the private interpreter is absent, because
 * `pnpm test` must stay runnable without Python:
 *
 * ```bash
 * pnpm setup:verify   # creates .cache/venv and installs openpyxl
 * ```
 */

import { spawnSync } from 'node:child_process';
import { existsSync, mkdirSync, writeFileSync } from 'node:fs';
import { dirname } from 'node:path';
import { fileURLToPath } from 'node:url';

import {
  applyStyleToRange,
  createEmptyWorkbook,
  parseRange,
  setCellValue,
  type CellStyleModel,
  type WorkbookModel,
} from '@cellforge/model';
import { writeWorkbook } from '@cellforge/xlsx-io';
import { describe, expect, it } from 'vitest';

/** Interpreter of the private environment the verifier runs in. */
const pythonPath = fileURLToPath(new URL('../../../.cache/venv/bin/python', import.meta.url));

/** Verifier script. */
const verifierPath = fileURLToPath(new URL('../verify_workbook.py', import.meta.url));

/** Where the fixture is written for the verifier to read. */
const workbookPath = fileURLToPath(new URL('../../../.cache/verify/styles.xlsx', import.meta.url));

/** Where the deliberate regression the verifier must catch is written. */
const reducedPath = fileURLToPath(new URL('../../../.cache/verify/reduced.xlsx', import.meta.url));

/** Package verifier script, which reads the archive without openpyxl. */
const packageVerifierPath = fileURLToPath(new URL('../verify_package.py', import.meta.url));

/** Where the fixture the package verifier reads is written. */
const packagePath = fileURLToPath(new URL('../../../.cache/verify/package.xlsx', import.meta.url));

/** A conditional format, an auto-filter, a tab colour, and a validation rule. */
const CONDITIONAL_FORMATTING =
  '<conditionalFormatting sqref="A1:A10"><cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan">' +
  '<formula>5</formula></cfRule></conditionalFormatting>';
const DATA_VALIDATION =
  '<dataValidations count="1"><dataValidation type="list" allowBlank="1" showInputMessage="1" sqref="B1">' +
  '<formula1>"oui,non"</formula1></dataValidation></dataValidations>';
const SHEET_PROTECTION = '<sheetProtection sheet="1" objects="1" scenarios="1"/>';
/** The differential format the rule above names; without it the rule is broken. */
const DIFFERENTIAL_STYLES =
  '<dxfs count="1"><dxf><font><b/></font>' +
  '<fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf></dxfs>';

/** A drawing part, which the sheet names through a relationship. */
const DRAWING = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"/>';

/** An image, which is binary and has to come back bit for bit. */
const IMAGE = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0x00, 0xff, 0x10, 0x7f]);

/** The content types a file that holds a drawing declares. */
const CONTENT_TYPES =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
  '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>' +
  '<Override PartName="/xl/media/image1.png" ContentType="image/png"/>' +
  '</Types>';

/**
 * Encodes text as UTF-8.
 *
 * The harness deliberately avoids importing the zip library the code under test
 * uses; a fixture built with the same tools would not be much of a fixture.
 *
 * @param text Text to encode.
 * @returns Its bytes.
 */
function bytes(text: string): Uint8Array {
  return new TextEncoder().encode(text);
}

/** Probe for the environment, so an absent one skips rather than fails. */
const probe = existsSync(pythonPath)
  ? spawnSync(pythonPath, ['-c', 'import openpyxl'], { encoding: 'utf8' })
  : undefined;

/** Whether the independent reader can run here. */
const available = probe !== undefined && probe.status === 0;

/**
 * Builds the workbook the verifier reads.
 *
 * One cell per axis, plus one that uses all of them and one empty cell whose
 * only reason to exist in the file is a style the library cannot express.
 *
 * @returns The fixture workbook.
 */
function fixtureWorkbook(): WorkbookModel {
  const workbook = createEmptyWorkbook({ firstSheetName: 'Styles' });
  const sheet = workbook.sheets[0]!;
  const styles: readonly (readonly [string, CellStyleModel])[] = [
    [
      'A1',
      {
        border: {
          top: { style: 'dashed', color: 'FFFF0000' },
          right: { style: 'dotted' },
          bottom: { style: 'double', color: 'FF0000FF' },
          left: { style: 'thick' },
        },
      },
    ],
    ['B1', { border: { diagonal: { style: 'thin', color: 'FF00FF00' }, diagonalUp: true, diagonalDown: true } }],
    ['C1', { fill: { pattern: 'darkGray', fgColor: 'FF808080', bgColor: 'FFFFFFFF' } }],
    [
      'D1',
      {
        alignment: {
          horizontal: 'justify',
          vertical: 'distributed',
          textRotation: 45,
          indent: 2,
          shrinkToFit: true,
          readingOrder: 2,
        },
      },
    ],
    [
      'E1',
      {
        font: { bold: true, italic: true },
        fill: { pattern: 'darkGray', fgColor: 'FF808080', bgColor: 'FFFFFFFF' },
        border: { top: { style: 'dashed' }, diagonal: { style: 'thin' }, diagonalDown: true },
        alignment: { horizontal: 'justify', textRotation: 30 },
      },
    ],
    [
      'F1',
      {
        font: { name: 'Arial', size: 12, bold: true, color: 'FF000000' },
        fill: { pattern: 'solid', fgColor: 'FFFFFF00' },
        border: { top: { style: 'thin' }, left: { style: 'medium' } },
        alignment: { horizontal: 'center', vertical: 'middle', wrapText: true },
      },
    ],
  ];

  for (const [key, style] of styles) {
    setCellValue(sheet, key, key);
    applyStyleToRange(workbook, sheet, parseRange(key)!, style);
  }

  // No value: only the patch that adds the fill can keep this cell in the file.
  applyStyleToRange(workbook, sheet, parseRange('G1')!, {
    fill: { pattern: 'darkGray', fgColor: 'FF808080', bgColor: 'FFFFFFFF' },
  });

  // Grouping, which the writer's library knows nothing about. Rows 7 and 8 hold
  // nothing at all, so only insertion can carry their levels.
  sheet.rowLevels.set(2, 1);
  sheet.rowLevels.set(3, 1);
  sheet.rowLevels.set(6, 1);
  sheet.rowLevels.set(7, 2);
  sheet.colLevels.set(1, 1);
  sheet.colWidths.set(1, 12);

  // A tab colour, an auto-filter, and the three worksheet elements the model
  // carries verbatim: an independent reader has to accept all of them.
  sheet.tabColor = 'FF00B0F0';
  sheet.autoFilter = parseRange('A1:C10')!;
  sheet.preservedElements.set('sheetProtection', [SHEET_PROTECTION]);
  sheet.preservedElements.set('conditionalFormatting', [CONDITIONAL_FORMATTING]);
  sheet.preservedElements.set('dataValidations', [DATA_VALIDATION]);
  workbook.styles.preservedElements.set('dxfs', [DIFFERENTIAL_STYLES]);

  // A drawing, the sheet element that names it, the relationship that resolves
  // it, and the image it points at: the whole chain a reader follows.
  sheet.preservedElements.set('drawing', ['<drawing r:id="rId1"/>']);
  sheet.preservedRelationships = [
    {
      element:
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>',
      partName: 'xl/drawings/drawing1.xml',
      external: false,
    },
  ];
  workbook.preservedParts.set('xl/drawings/drawing1.xml', bytes(DRAWING));
  workbook.preservedParts.set('xl/media/image1.png', IMAGE);
  workbook.preservedParts.set(
    'xl/drawings/_rels/drawing1.xml.rels',
    bytes(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>' +
        '</Relationships>',
    ),
  );
  workbook.preservedContentTypes = CONTENT_TYPES;

  return workbook;
}

describe.skipIf(!available)('independent reader', () => {
  it('reads every style part back with openpyxl', async () => {
    const bytes = await writeWorkbook(fixtureWorkbook());
    mkdirSync(dirname(workbookPath), { recursive: true });
    writeFileSync(workbookPath, bytes);

    const result = spawnSync(pythonPath, [verifierPath, workbookPath], { encoding: 'utf8' });
    const output = `${result.stdout ?? ''}${result.stderr ?? ''}`.trim();

    if (result.status !== 0) throw new Error(`openpyxl verification failed:\n${output}`);
    expect(output).toMatch(/^OK: \d+ expectations verified/);
  });

  it('makes every copied part reachable, checked with zipfile and ElementTree', async () => {
    // A second harness, on a second file: this one never hands the workbook to
    // openpyxl, so it can hold parts openpyxl would try and fail to interpret.
    const workbook = fixtureWorkbook();
    workbook.preservedWorkbookElements.set('pivotCaches', [
      '<pivotCaches><pivotCache cacheId="1" r:id="rId9"/></pivotCaches>',
    ]);
    workbook.preservedWorkbookElements.set('externalReferences', [
      '<externalReferences><externalReference r:id="rId8"/></externalReferences>',
    ]);
    workbook.preservedWorkbookRelationships = [
      {
        element:
          '<Relationship Id="rId8" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink1.xml"/>',
        partName: 'xl/externalLinks/externalLink1.xml',
        external: false,
      },
      {
        element:
          '<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition" Target="pivotCache/pivotCacheDefinition1.xml"/>',
        partName: 'xl/pivotCache/pivotCacheDefinition1.xml',
        external: false,
      },
      // Named by the file, carried by nobody: it must not reappear.
      {
        element:
          '<Relationship Id="rId10" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/vbaProject" Target="vbaProject.bin"/>',
        partName: 'xl/vbaProject.bin',
        external: false,
      },
    ];
    workbook.preservedParts.set(
      'xl/pivotCache/pivotCacheDefinition1.xml',
      bytes('<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>'),
    );
    workbook.preservedParts.set(
      'xl/externalLinks/externalLink1.xml',
      bytes('<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>'),
    );
    workbook.preservedContentTypes =
      CONTENT_TYPES.replace(
        '</Types>',
        '<Override PartName="/xl/pivotCache/pivotCacheDefinition1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"/>' +
          '<Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/>' +
          '</Types>',
      );

    mkdirSync(dirname(packagePath), { recursive: true });
    writeFileSync(packagePath, await writeWorkbook(workbook));

    const result = spawnSync(pythonPath, [packageVerifierPath, packagePath], { encoding: 'utf8' });
    const output = `${result.stdout ?? ''}${result.stderr ?? ''}`.trim();

    if (result.status !== 0) throw new Error(`package verification failed:\n${output}`);
    expect(output).toMatch(/^OK: \d+ package expectations verified/);
  });

  it('rejects a workbook whose styles were reduced', async () => {
    // The same layout carrying only what the library expresses on its own. A
    // verifier that accepted this file would be checking nothing at all.
    const workbook = createEmptyWorkbook({ firstSheetName: 'Styles' });
    const sheet = workbook.sheets[0]!;
    for (const key of ['A1', 'B1', 'C1', 'D1', 'E1', 'F1']) setCellValue(sheet, key, key);
    applyStyleToRange(workbook, sheet, parseRange('A1')!, { border: { top: { style: 'thin' } } });
    applyStyleToRange(workbook, sheet, parseRange('C1')!, { fill: { pattern: 'solid', fgColor: 'FF808080' } });
    applyStyleToRange(workbook, sheet, parseRange('D1')!, { alignment: { horizontal: 'center' } });

    mkdirSync(dirname(reducedPath), { recursive: true });
    writeFileSync(reducedPath, await writeWorkbook(workbook));

    const result = spawnSync(pythonPath, [verifierPath, reducedPath], { encoding: 'utf8' });
    expect(result.status).not.toBe(0);
    expect(`${result.stdout ?? ''}`).toContain('FAIL:');
  });
});
