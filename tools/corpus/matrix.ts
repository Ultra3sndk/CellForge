/**
 * Reference workbooks.
 *
 * The private corpus defines what "compatible" means; this one is the net that
 * catches a regression before the corpus arrives. Each workbook covers one axis
 * of the matrix the roadmap calls N1, and all of them are built from the model
 * rather than committed as binaries: a file whose contents are written in code
 * can be read, disagreed with, and corrected in review.
 *
 * They are deliberately built to be lossless. A workbook that triggers a warning
 * would hide a silent loss behind an announced one, so an entry here that starts
 * warning is a finding, not a fixture.
 */

import {
  EXCEL_ERROR_VALUES,
  addSheet,
  applyStyleToRange,
  createEmptyWorkbook,
  parseRange,
  setCell,
  setCellValue,
  setFormula,
  type CellStyleModel,
  type WorkbookModel,
} from '@cellforge/model';

/** A workbook and the axis of the matrix it covers. */
export interface ReferenceWorkbook {
  name: string;
  workbook: WorkbookModel;
}

/**
 * Builds a sheet whose cells cover every value type the model distinguishes.
 *
 * @param workbook Workbook to fill.
 * @param name Worksheet name.
 * @returns The worksheet.
 */
function valueSheet(workbook: WorkbookModel, name: string): ReturnType<typeof addSheet> {
  const sheet = addSheet(workbook, name);
  let row = 1;
  for (const value of [0, -1, 1250.5, -0.5, 1e-10, 123456789012, 1 / 3]) {
    setCellValue(sheet, `A${row}`, value);
    row += 1;
  }
  row = 1;
  for (const text of [
    'texte',
    'accentué éàüç',
    'avec\ttabulation',
    'avec "guillemets"',
    '  espaces  ',
    '0123',
    'ligne\nsuivante',
    'x'.repeat(400),
  ]) {
    setCellValue(sheet, `B${row}`, text);
    row += 1;
  }
  setCellValue(sheet, 'C1', true);
  setCellValue(sheet, 'C2', false);
  EXCEL_ERROR_VALUES.forEach((error, index) => {
    setCell(sheet, `D${index + 1}`, { t: 'e', v: error });
  });
  return sheet;
}

/**
 * Builds the value workbook.
 *
 * @returns The reference workbook.
 */
function valuesWorkbook(): WorkbookModel {
  const workbook = createEmptyWorkbook({ firstSheetName: 'Valeurs' });
  workbook.sheets = [];
  valueSheet(workbook, 'Valeurs');
  valueSheet(workbook, 'Valeurs 2');
  return workbook;
}

/**
 * Builds a workbook of serial dates.
 *
 * @param dateSystem Epoch the serials count from.
 * @returns The reference workbook.
 */
function datesWorkbook(dateSystem: '1900' | '1904'): WorkbookModel {
  const workbook = createEmptyWorkbook({ firstSheetName: 'Dates', dateSystem });
  const sheet = workbook.sheets[0]!;
  const serials = [0, 1, 2, 59, 60, 61, 36_525, 45_000.5, -1];
  serials.forEach((serial, index) => {
    setCellValue(sheet, `A${index + 1}`, serial, { z: 'yyyy-mm-dd' });
    setCellValue(sheet, `B${index + 1}`, serial, { z: 'dd/mm/yyyy hh:mm' });
  });
  setCellValue(sheet, 'C1', 45_000, { z: 'General' });
  setCellValue(sheet, 'C2', 0.5, { z: 'hh:mm:ss' });
  return workbook;
}

/**
 * Builds the formula workbook.
 *
 * @returns The reference workbook.
 */
function formulasWorkbook(): WorkbookModel {
  const workbook = createEmptyWorkbook({ firstSheetName: 'Calculs' });
  const sheet = workbook.sheets[0]!;
  const second = addSheet(workbook, 'Données');
  setCellValue(sheet, 'A1', 1);
  setCellValue(sheet, 'A2', 2);
  setCellValue(sheet, 'A3', 3);
  setFormula(sheet, 'B1', 'SUM(A1:A3)');
  setFormula(sheet, 'B2', 'A1*$A$2+A3');
  setFormula(sheet, 'B3', "Données!A1+'Calculs'!A1");
  setFormula(sheet, 'B4', 'IF(A1>0,"positif","négatif")');
  setFormula(sheet, 'B5', 'IFERROR(1/0,"erreur")');
  setCell(sheet, 'C1', { t: 'n', f: 'SUM(A1:A3)', F: 'C1:C3', v: 6 });
  setCell(sheet, 'D1', { t: 'n', f: 'A1:A3', D: true, v: 1 });
  // A formula whose cached value was never computed: the model must keep the
  // formula and Excel must recompute it, which is what `fullCalcOnLoad` says.
  setCell(sheet, 'E1', { t: 'n', f: 'A1+A2+A3' });
  setCellValue(second, 'A1', 41);
  return workbook;
}

/**
 * Builds one style for each axis the model carries.
 *
 * @returns The style records to apply, one per row.
 */
function styleMatrix(): CellStyleModel[] {
  return [
    { font: { name: 'Calibri', size: 11 } },
    { font: { name: 'Arial', size: 14, bold: true } },
    { font: { italic: true } },
    { font: { underline: true } },
    { font: { strike: true } },
    { font: { bold: true, italic: true, underline: true, strike: true } },
    { font: { color: 'FFFF0000' } },
    { fill: { pattern: 'solid', fgColor: 'FFFFFF00' } },
    { fill: { pattern: 'darkGray', fgColor: 'FF808080', bgColor: 'FFFFFFFF' } },
    { fill: { pattern: 'lightUp', fgColor: 'FF00FF00', bgColor: 'FF0000FF' } },
    { border: { top: { style: 'thin' } } },
    { border: { left: { style: 'medium', color: 'FF0000FF' } } },
    { border: { bottom: { style: 'dashed' }, right: { style: 'dotted' } } },
    { border: { top: { style: 'double' }, bottom: { style: 'thick' }, left: { style: 'hair' }, right: { style: 'slantDashDot' } } },
    { border: { diagonal: { style: 'thin', color: 'FF00FF00' }, diagonalUp: true } },
    { border: { diagonal: { style: 'medium' }, diagonalDown: true } },
    { alignment: { horizontal: 'left' } },
    { alignment: { horizontal: 'center', vertical: 'middle' } },
    { alignment: { horizontal: 'right', vertical: 'top' } },
    { alignment: { horizontal: 'justify', vertical: 'bottom' } },
    { alignment: { horizontal: 'distributed', vertical: 'distributed' } },
    { alignment: { horizontal: 'centerContinuous', wrapText: true } },
    { alignment: { horizontal: 'fill' } },
    { alignment: { horizontal: 'general' } },
    { alignment: { textRotation: 45 } },
    { alignment: { textRotation: 255 } },
    { alignment: { indent: 3 } },
    { alignment: { shrinkToFit: true } },
    { alignment: { readingOrder: 2 } },
    { numFmt: '#,##0.00' },
    { numFmt: '0.00%' },
    { numFmt: '"€" #,##0' },
    { numFmt: '[Red]-#,##0.00;[Blue]#,##0.00' },
    {
      font: { bold: true, italic: true, color: 'FF00B0F0' },
      fill: { pattern: 'darkGray', fgColor: 'FF808080', bgColor: 'FFFFFFFF' },
      border: { top: { style: 'dashed' }, diagonal: { style: 'thin' }, diagonalDown: true },
      alignment: { horizontal: 'justify', textRotation: 30, indent: 1 },
      numFmt: '0.0',
    },
  ];
}

/**
 * Builds the style workbook.
 *
 * @returns The reference workbook.
 */
function stylesWorkbook(): WorkbookModel {
  const workbook = createEmptyWorkbook({ firstSheetName: 'Styles' });
  const sheet = workbook.sheets[0]!;
  const matrix = styleMatrix();
  matrix.forEach((style, index) => {
    const row = index + 1;
    setCellValue(sheet, `A${row}`, `style ${row}`);
    applyStyleToRange(workbook, sheet, parseRange(`A${row}`)!, style);
  });
  // A blank cell carrying a style: the case that disappears when a writer only
  // emits cells it has a value for.
  applyStyleToRange(workbook, sheet, parseRange('C3')!, matrix[7]!);
  applyStyleToRange(workbook, sheet, parseRange('C4')!, matrix[14]!);
  return workbook;
}

/**
 * Builds the structure workbook: the sheet's shape rather than its contents.
 *
 * @returns The reference workbook.
 */
function structureWorkbook(): WorkbookModel {
  const workbook = createEmptyWorkbook({ firstSheetName: 'Structure' });
  const sheet = workbook.sheets[0]!;
  setCellValue(sheet, 'A1', 'titre');
  setCellValue(sheet, 'A2', 1);
  setCellValue(sheet, 'A3', 2);
  sheet.merges.push(parseRange('B1:D1')!, parseRange('B2:B3')!);
  sheet.panes = { frozenRows: 1, frozenCols: 2 };
  sheet.colWidths.set(0, 8.43);
  sheet.colWidths.set(1, 25.5);
  sheet.colWidths.set(2, 4);
  sheet.rowHeights.set(0, 30);
  sheet.rowHeights.set(9, 45);
  sheet.hiddenCols.add(5);
  sheet.hiddenRows.add(11);
  // Grouped rows, including a grouped row that holds nothing and sits right
  // before a sized row: the shape that used to swallow that row's height.
  sheet.rowLevels.set(4, 1);
  sheet.rowLevels.set(5, 1);
  sheet.rowLevels.set(6, 2);
  sheet.rowHeights.set(7, 22);
  sheet.colLevels.set(1, 1);
  sheet.colLevels.set(2, 1);
  sheet.autoFilter = parseRange('A1:D12')!;
  sheet.tabColor = 'FF00B0F0';
  sheet.defaultColWidth = 12.5;
  sheet.defaultRowHeight = 18;
  // View settings: the gridlines are off, the sheet is looked at through a zoom,
  // and it reads right to left.
  sheet.showGridLines = false;
  sheet.zoomScale = 150;
  sheet.rightToLeft = true;
  sheet.showZeros = false;
  sheet.showFormulas = true;
  sheet.showRowColHeaders = false;
  sheet.viewMode = 'pageLayout';
  sheet.zoomScaleNormal = 120;
  sheet.baseColWidth = 10;
  sheet.customHeight = true;
  sheet.thickTop = true;
  sheet.thickBottom = true;
  // Attributes of the view this application has no name for: carried by name and
  // value, which is the only way the family stops growing with every Excel
  // release.
  sheet.preservedViewAttributes = new Map([
    ['showRuler', '0'],
    ['topLeftCell', 'B4'],
  ]);
  // Where the cursor was, which a file states on every sheet.
  sheet.selections = [{ pane: 'bottomRight', activeCell: 'C7', sqref: 'C7 D9:E11' }];
  const second = addSheet(workbook, 'Onglet rouge');
  setCellValue(second, 'A1', 1);
  second.tabColor = 'FFFF0000';
  // A split view, which is not a frozen one: the two are told apart by one
  // attribute, and a sheet holding both would be stating one too many.
  second.splitPanes = { x: 2000, y: 1200, topLeftCell: 'C4', activePane: 'bottomRight' };
  second.defaultColWidth = 20;
  // Stated the other way round, so a writer that hard-codes one answer fails.
  second.showZeros = true;
  second.zeroHeight = false;
  second.viewMode = 'normal';
  second.selections = [{ activeCell: 'B2', sqref: 'B2' }];
  return workbook;
}

/**
 * Builds the workbook whose sheets and names exercise the document level.
 *
 * @returns The reference workbook.
 */
function sheetsWorkbook(): WorkbookModel {
  const workbook = createEmptyWorkbook({ firstSheetName: 'Première' });
  setCellValue(workbook.sheets[0]!, 'A1', 1);
  const hidden = addSheet(workbook, 'Masquée');
  setCellValue(hidden, 'A1', 2);
  hidden.visibility = 'hidden';
  const veryHidden = addSheet(workbook, 'Très masquée');
  setCellValue(veryHidden, 'A1', 3);
  veryHidden.visibility = 'veryHidden';
  const spaced = addSheet(workbook, 'Nom avec espaces');
  setCellValue(spaced, 'A1', 4);
  // A workbook opens on the sheet the user was looking at, not on the first one.
  workbook.activeSheet = 3;
  workbook.definedNames.push(
    { name: 'Zone', refersTo: "'Première'!$A$1:$A$3" },
    { name: 'Masquée', refersTo: 'Masquée!$A$1', hidden: true },
    { name: 'Locale', refersTo: 'Première!$A$1', sheetId: workbook.sheets[0]!.id },
    // A name whose sheet needs quoting: the kind of text a naive writer mangles.
    { name: 'Espacée', refersTo: "'Nom avec espaces'!$A$1" },
  );
  workbook.props = {
    title: 'Classeur de référence',
    subject: 'Matrice N1',
    creator: 'CellForge',
    lastModifiedBy: 'CellForge',
    keywords: 'essai, référence',
    description: 'Un classeur qui couvre la matrice que le projet vise.',
  };
  return workbook;
}

/**
 * Builds the workbook holding elements the model does not interpret.
 *
 * These are set on the model rather than injected into an archive: the writer is
 * what puts them back, and the harness then reads the file it produced, so the
 * cycle under test is the real one.
 *
 * @returns The reference workbook.
 */
function preservedWorkbook(): WorkbookModel {
  const workbook = createEmptyWorkbook({ firstSheetName: 'Conservé' });
  const sheet = workbook.sheets[0]!;
  setCellValue(sheet, 'A1', 1);
  sheet.preservedElements.set('sheetProtection', ['<sheetProtection sheet="1" objects="1"/>']);
  sheet.preservedElements.set('conditionalFormatting', [
    '<conditionalFormatting sqref="A1:A10"><cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan">' +
      '<formula>5</formula></cfRule></conditionalFormatting>',
  ]);
  sheet.preservedElements.set('dataValidations', [
    '<dataValidations count="1"><dataValidation type="list" allowBlank="1" sqref="B1">' +
      '<formula1>"oui,non"</formula1></dataValidation></dataValidations>',
  ]);
  sheet.preservedElements.set('hyperlinks', [
    '<hyperlinks><hyperlink ref="A1" r:id="rId1" tooltip="un lien"/></hyperlinks>',
  ]);
  sheet.preservedRelationships = [
    {
      element:
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.invalid/" TargetMode="External"/>',
      external: true,
    },
  ];
  // The differential format the conditional rule names: keeping the rule without
  // it would be a broken file rather than a reduced one.
  workbook.styles.preservedElements.set('dxfs', [
    '<dxfs count="1"><dxf><font><b/></font><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf></dxfs>',
  ]);
  workbook.preservedParts.set(
    'xl/drawings/drawing1.xml',
    new TextEncoder().encode(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"/>',
    ),
  );
  workbook.preservedParts.set('xl/charts/chart1.xml', new TextEncoder().encode('<c:chartSpace/>'));
  workbook.preservedContentTypes =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>' +
    '<Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>' +
    '</Types>';
  workbook.preservedWorkbookElements.set('bookViews', ['<bookViews><workbookView activeTab="1"/></bookViews>']);
  return workbook;
}

/**
 * Lists the reference workbooks.
 *
 * @returns One entry per axis of the matrix.
 */
export function referenceWorkbooks(): ReferenceWorkbook[] {
  return [
    { name: 'valeurs', workbook: valuesWorkbook() },
    { name: 'dates-1900', workbook: datesWorkbook('1900') },
    { name: 'dates-1904', workbook: datesWorkbook('1904') },
    { name: 'formules', workbook: formulasWorkbook() },
    { name: 'styles', workbook: stylesWorkbook() },
    { name: 'structure', workbook: structureWorkbook() },
    { name: 'feuilles', workbook: sheetsWorkbook() },
    { name: 'conserves', workbook: preservedWorkbook() },
  ];
}
