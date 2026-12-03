/**
 * Random reference workbooks.
 *
 * The matrix covers each axis of the N1 scope one at a time. Every defect this
 * project found — a row height swallowed by the row before it, a defined name
 * that lost its scope, a worksheet that came back visible — lived in a
 * *combination* of axes rather than in one of them. Hand-written cases only
 * explore the combinations somebody thought of.
 *
 * This generates workbooks from a seed, so a failing case is reproducible: the
 * test prints the seed, and `randomWorkbook(seed)` gives back exactly the same
 * document. Everything it generates is a feature the project claims to preserve,
 * so an unexplained difference is a defect and not a known reduction.
 */

import {
  EXCEL_ERROR_VALUES,
  addComment,
  addDrawing,
  addQuery,
  addSheet,
  applyStyleToRange,
  createChart,
  createComment,
  createEmptyWorkbook,
  createQuery,
  createShape,
  insertTable,
  nextExternalLinkId,
  parseRange,
  setCell,
  setCellValue,
  setFormula,
  type AlignmentModel,
  type BordersModel,
  type CellStyleModel,
  type ChartType,
  type PreservedRelationshipModel,
  type SheetModel,
  type WorkbookModel,
} from '@cellforge/model';

/** Content-type namespace, for the declarations a copied part needs. */
const CONTENT_TYPES_NAMESPACE = 'http://schemas.openxmlformats.org/package/2006/content-types';

/** Relationship types the file format names. */
const RELATIONSHIP_TYPES = {
  drawing: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing',
  image: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
  comments: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments',
  vmlDrawing: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing',
  hyperlink: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink',
} as const;

/** Deterministic pseudo-random generator: the same seed gives the same stream. */
function generator(seed: number): () => number {
  let state = seed >>> 0;
  return () => {
    state = (state + 0x6d2b79f5) >>> 0;
    let value = state;
    value = Math.imul(value ^ (value >>> 15), value | 1);
    value ^= value + Math.imul(value ^ (value >>> 7), value | 61);
    return ((value ^ (value >>> 14)) >>> 0) / 4294967296;
  };
}

/**
 * Picks one element of a list.
 *
 * @param next Generator stream.
 * @param values Values to choose from.
 * @returns The chosen value.
 */
function pick<T>(next: () => number, values: readonly T[]): T {
  return values[Math.floor(next() * values.length)]!;
}

/**
 * Draws an integer in a range, both ends included.
 *
 * @param next Generator stream.
 * @param minimum Lower bound.
 * @param maximum Upper bound.
 * @returns The drawn integer.
 */
function between(next: () => number, minimum: number, maximum: number): number {
  return minimum + Math.floor(next() * (maximum - minimum + 1));
}

/**
 * Draws a boolean.
 *
 * @param next Generator stream.
 * @param probability Chance of `true`.
 * @returns The drawn boolean.
 */
function chance(next: () => number, probability: number): boolean {
  return next() < probability;
}

/** Views a worksheet can be saved in. */
const VIEW_MODES = ['normal', 'pageBreakPreview', 'pageLayout'] as const;

/** Worksheet names, including the shapes that need quoting or trimming. */
const SHEET_NAMES = ['Feuille', 'Données', 'Nom avec espaces', 'Synthèse', 'x'.repeat(31), 'a-b_c'];

/** Text values, including the shapes a writer tends to mangle. */
const TEXTS = ['texte', 'accentué éàüç', 'avec\ttabulation', 'avec "guillemets"', '  espaces  ', '0123', 'x'.repeat(120)];

/** Border line styles, including the ones the library refuses. */
const BORDER_STYLES = ['thin', 'medium', 'dashed', 'dotted', 'double', 'thick', 'hair', 'mediumDashed'];

/** Alignment values the format names. */
const HORIZONTAL = ['general', 'left', 'center', 'right', 'fill', 'justify', 'centerContinuous', 'distributed'];
const VERTICAL = ['top', 'middle', 'bottom', 'justify', 'distributed'];

/** Number formats, standard and custom. */
const FORMATS = ['#,##0.00', '0.00%', '"€" #,##0', '[Red]-#,##0.00', 'yyyy-mm-dd', 'hh:mm:ss', '0.0'];

/** Fill patterns, all of which the format names. */
const PATTERNS = ['solid', 'darkGray', 'lightUp', 'lightGray', 'gray0625'];

/**
 * Draws a colour.
 *
 * @param next Generator stream.
 * @returns An RGB hex value with its alpha byte.
 */
function colour(next: () => number): string {
  const value = between(next, 0, 0xffffff);
  return `FF${value.toString(16).padStart(6, '0').toUpperCase()}`;
}

/**
 * Draws a border.
 *
 * @param next Generator stream.
 * @returns The border, with at least one side.
 */
function border(next: () => number): BordersModel {
  const edges: BordersModel = {};
  for (const side of ['top', 'right', 'bottom', 'left'] as const) {
    if (!chance(next, 0.5)) continue;
    edges[side] = {
      style: pick(next, BORDER_STYLES),
      ...(chance(next, 0.5) ? { color: colour(next) } : {}),
    };
  }
  if (chance(next, 0.3)) {
    edges.diagonal = { style: pick(next, BORDER_STYLES) };
    if (chance(next, 0.5)) edges.diagonalUp = true;
    if (chance(next, 0.5)) edges.diagonalDown = true;
  }
  if (Object.keys(edges).length === 0) edges.top = { style: 'thin' };
  return edges;
}

/**
 * Draws an alignment.
 *
 * @param next Generator stream.
 * @returns The alignment.
 */
function alignment(next: () => number): AlignmentModel {
  const value: AlignmentModel = {};
  if (chance(next, 0.7)) value.horizontal = pick(next, HORIZONTAL);
  if (chance(next, 0.7)) value.vertical = pick(next, VERTICAL);
  if (chance(next, 0.4)) value.wrapText = true;
  if (chance(next, 0.3)) value.textRotation = between(next, 0, 180);
  if (chance(next, 0.3)) value.indent = between(next, 0, 5);
  if (chance(next, 0.2)) value.shrinkToFit = true;
  if (chance(next, 0.2)) value.readingOrder = between(next, 0, 2);
  return value;
}

/**
 * Draws a style: one independent choice per axis, and sometimes an empty one.
 *
 * @param next Generator stream.
 * @returns The style.
 */
function style(next: () => number): CellStyleModel {
  const value: CellStyleModel = {};
  if (chance(next, 0.8)) {
    value.font = {
      ...(chance(next, 0.5) ? { name: pick(next, ['Calibri', 'Arial', 'Times New Roman']) } : {}),
      ...(chance(next, 0.5) ? { size: between(next, 8, 20) } : {}),
      ...(chance(next, 0.4) ? { bold: true } : {}),
      // Single underline only: a double one is a reduction, and this generator
      // produces only what the project claims to carry.
      ...(chance(next, 0.3) ? { italic: true } : {}),
      ...(chance(next, 0.3) ? { underline: true } : {}),
      ...(chance(next, 0.3) ? { strike: true } : {}),
      ...(chance(next, 0.4) ? { color: colour(next) } : {}),
    };
  }
  if (chance(next, 0.6)) {
    const pattern = pick(next, PATTERNS);
    value.fill = {
      pattern,
      fgColor: colour(next),
      ...(pattern === 'solid' ? {} : { bgColor: colour(next) }),
    };
  }
  if (chance(next, 0.5)) value.border = border(next);
  if (chance(next, 0.6)) value.alignment = alignment(next);
  if (chance(next, 0.4)) value.numFmt = pick(next, FORMATS);
  return value;
}

/**
 * Fills one worksheet with cells.
 *
 * @param next Generator stream.
 * @param workbook Workbook owning the style table.
 * @param sheet Worksheet to fill.
 */
function fillCells(next: () => number, workbook: WorkbookModel, sheet: SheetModel): void {
  const rows = between(next, 1, 12);
  for (let row = 1; row <= rows; row += 1) {
    const columns = between(next, 1, 5);
    for (let column = 0; column < columns; column += 1) {
      const key = `${String.fromCharCode(65 + column)}${row}`;
      const kind = between(next, 0, 8);
      if (kind <= 1) setCellValue(sheet, key, between(next, -1000, 100_000) / 4);
      else if (kind === 2) setCellValue(sheet, key, pick(next, TEXTS));
      else if (kind === 3) setCellValue(sheet, key, chance(next, 0.5));
      else if (kind === 4) setCell(sheet, key, { t: 'e', v: pick(next, EXCEL_ERROR_VALUES) });
      else if (kind === 5) setFormula(sheet, key, `SUM(A1:A${between(next, 1, 5)})`);
      else if (kind === 6) setFormula(sheet, key, `'${pick(next, SHEET_NAMES)}'!A1+A1`);
      else if (kind === 7) {
        // A legacy array formula, which travels with the range it spills over.
        setCell(sheet, key, { t: 'n', f: 'SUM(A1:A3)', F: `${key}:${key.slice(0, -1)}${row + 2}`, v: 6 });
      } else {
        // A dynamic-array formula, which travels with the cell metadata.
        setCell(sheet, key, { t: 'n', f: 'A1:A3', D: true, v: 1 });
      }

      const drawn = style(next);
      if (Object.keys(drawn).length > 0) applyStyleToRange(workbook, sheet, parseRange(key)!, drawn);
      // The format goes on the cell rather than through `setCellValue`, which
      // would replace the record and drop the style just applied.
      const written = sheet.cells.get(key);
      if (written !== undefined && chance(next, 0.2)) written.z = pick(next, FORMATS);
    }
  }

  // A styled empty cell, which a writer loses when it only emits cells it has a
  // value for.
  if (chance(next, 0.5)) {
    const empty = `${String.fromCharCode(65 + between(next, 0, 4))}${between(next, 1, 15)}`;
    const drawn = style(next);
    if (Object.keys(drawn).length > 0) applyStyleToRange(workbook, sheet, parseRange(empty)!, drawn);
  }

  // A cell far down the sheet: the extent a writer declares, and the rows a
  // reader walks, are shaped by the highest cell rather than by the count.
  if (chance(next, 0.4)) {
    const far = `A${between(next, 100, 5000)}`;
    setCellValue(sheet, far, between(next, 0, 1000));
    applyStyleToRange(workbook, sheet, parseRange(far)!, style(next));
    if (chance(next, 0.5)) sheet.rowLevels.set(Number(far.slice(1)) - 1, between(next, 1, 2));
  }
}

/**
 * Gives one worksheet its shape.
 *
 * @param next Generator stream.
 * @param sheet Worksheet to shape.
 */
function shapeSheet(next: () => number, sheet: SheetModel): void {
  const merges = between(next, 0, 2);
  for (let index = 0; index < merges; index += 1) {
    const row = between(next, 1, 10);
    sheet.merges.push(parseRange(`A${row}:C${row}`)!);
  }

  for (let index = 0; index < between(next, 0, 3); index += 1) {
    sheet.colWidths.set(between(next, 0, 6), between(next, 4, 40) + 0.5);
  }
  for (let index = 0; index < between(next, 0, 3); index += 1) {
    sheet.rowHeights.set(between(next, 0, 12), between(next, 10, 60) + 0.25);
  }
  // A grouped row right before a sized one is the shape that used to swallow the
  // height of the row after it, so the generator draws them often.
  for (let index = 0; index < between(next, 0, 3); index += 1) {
    sheet.rowLevels.set(between(next, 2, 10), between(next, 1, 3));
  }
  for (let index = 0; index < between(next, 0, 2); index += 1) {
    sheet.colLevels.set(between(next, 0, 5), between(next, 1, 3));
  }
  for (let index = 0; index < between(next, 0, 2); index += 1) {
    if (chance(next, 0.5)) sheet.hiddenRows.add(between(next, 0, 14));
    else sheet.hiddenCols.add(between(next, 0, 7));
  }

  // One pane or the other: a sheet that states both would be saying one too many.
  if (chance(next, 0.4)) sheet.panes = { frozenRows: between(next, 0, 2), frozenCols: between(next, 0, 2) };
  else if (chance(next, 0.25)) {
    sheet.splitPanes = { x: between(next, 1, 4000), y: between(next, 1, 4000), topLeftCell: 'C4', activePane: 'bottomRight' };
  }
  if (chance(next, 0.4)) sheet.autoFilter = parseRange('A1:C10')!;
  if (chance(next, 0.4)) sheet.tabColor = colour(next);
  if (chance(next, 0.4)) sheet.defaultColWidth = between(next, 5, 20) + 0.43;
  if (chance(next, 0.4)) sheet.defaultRowHeight = between(next, 10, 30);

  // View settings, stated either way: a statement that matches the format's
  // default is a case of its own, because a reader that normalises it away looks
  // right until someone compares the file with what it held.
  if (chance(next, 0.3)) sheet.showGridLines = chance(next, 0.5);
  if (chance(next, 0.3)) sheet.zoomScale = between(next, 50, 200);
  if (chance(next, 0.3)) sheet.rightToLeft = chance(next, 0.5);
  if (chance(next, 0.25)) sheet.showZeros = chance(next, 0.5);
  if (chance(next, 0.25)) sheet.showFormulas = chance(next, 0.5);
  if (chance(next, 0.25)) sheet.showRowColHeaders = chance(next, 0.5);
  if (chance(next, 0.25)) sheet.viewMode = VIEW_MODES[between(next, 0, VIEW_MODES.length - 1)]!;
  if (chance(next, 0.25)) sheet.zoomScaleNormal = between(next, 50, 200);
  if (chance(next, 0.25)) sheet.zeroHeight = chance(next, 0.5);
  if (chance(next, 0.25)) sheet.baseColWidth = between(next, 4, 16);
  if (chance(next, 0.25)) sheet.customHeight = chance(next, 0.5);
  if (chance(next, 0.25)) sheet.thickTop = chance(next, 0.5);
  if (chance(next, 0.25)) sheet.thickBottom = chance(next, 0.5);
  if (chance(next, 0.3)) {
    const column = String.fromCharCode(65 + between(next, 0, 5));
    const row = between(next, 1, 9);
    sheet.selections = [
      {
        ...(chance(next, 0.5) ? { pane: 'bottomRight' } : {}),
        activeCell: `${column}${row}`,
        sqref: chance(next, 0.4) ? `${column}${row}:${column}${row + 1}` : `${column}${row}`,
      },
    ];
  }

  // An attribute nobody models, on the same element as the ones that are.
  if (chance(next, 0.3)) {
    sheet.preservedViewAttributes = new Map([
      ['showRuler', chance(next, 0.5) ? '1' : '0'],
      ['topLeftCell', `${String.fromCharCode(65 + between(next, 0, 5))}${between(next, 1, 9)}`],
    ]);
  }

  // Elements the model carries verbatim, without a relationship to resolve.
  if (chance(next, 0.3)) sheet.preservedElements.set('sheetProtection', ['<sheetProtection sheet="1"/>']);
  if (chance(next, 0.3)) {
    sheet.preservedElements.set('dataValidations', [
      '<dataValidations count="1"><dataValidation type="list" sqref="B1"><formula1>"oui,non"</formula1></dataValidation></dataValidations>',
    ]);
  }
}

/**
 * Adds the parts, relationships, and references the model carries verbatim.
 *
 * This is the riskiest layer of the project — a part copied into the package but
 * named by nothing is a feature every reader ignores — and the shape that broke
 * it was a relationship target written with a leading slash, which openpyxl
 * writes and Excel does not. Both forms are drawn here, mixed with references
 * that must survive the id renaming a save performs.
 *
 * @param next Generator stream.
 * @param workbook Workbook receiving the parts.
 * @param sheet Worksheet receiving the references.
 * @param index Worksheet index, used to keep the names apart.
 * @returns The content-type declarations the parts need.
 */
function addPreservedParts(
  next: () => number,
  workbook: WorkbookModel,
  sheet: SheetModel,
  index: number,
): { declarations: string[]; hasDrawing: boolean; hasComments: boolean } {
  const relationships: PreservedRelationshipModel[] = [];
  const declarations: string[] = [];
  const encoder = new TextEncoder();
  let hasDrawing = false;
  let hasComments = false;

  /** Draws a target the way a real writer might state it. */
  const target = (relative: string): string =>
    chance(next, 0.5) ? relative : `/${relative.replace(/^\.\.\//, 'xl/')}`;

  if (chance(next, 0.4)) {
    hasDrawing = true;
    const name = `xl/drawings/drawing${index + 1}.xml`;
    const id = `rIdDrawing${index}`;
    workbook.preservedParts.set(name, encoder.encode('<xdr:wsDr/>'));
    relationships.push({
      element: `<Relationship Id="${id}" Type="${RELATIONSHIP_TYPES.drawing}" Target="${target(`../drawings/drawing${index + 1}.xml`)}"/>`,
      partName: name,
      external: false,
    });
    sheet.preservedElements.set('drawing', [`<drawing r:id="${id}"/>`]);
    declarations.push(
      `<Override PartName="/${name}" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>`,
    );
  }

  if (chance(next, 0.35)) {
    hasComments = true;
    const name = `xl/comments/comment${index + 1}.xml`;
    const vml = `xl/drawings/commentsDrawing${index + 1}.vml`;
    const id = `rIdComments${index}`;
    const vmlId = `rIdVml${index}`;
    workbook.preservedParts.set(name, encoder.encode('<comments/>'));
    workbook.preservedParts.set(vml, encoder.encode('<xml/>'));
    relationships.push(
      {
        element: `<Relationship Id="${id}" Type="${RELATIONSHIP_TYPES.comments}" Target="${target(`../comments/comment${index + 1}.xml`)}"/>`,
        partName: name,
        external: false,
      },
      {
        element: `<Relationship Id="${vmlId}" Type="${RELATIONSHIP_TYPES.vmlDrawing}" Target="${target(`../drawings/commentsDrawing${index + 1}.vml`)}"/>`,
        partName: vml,
        external: false,
      },
    );
    // Two references in the same sheet, so the id renaming has to keep them apart.
    sheet.preservedElements.set('legacyDrawing', [`<legacyDrawing r:id="${vmlId}"/>`]);
    declarations.push(
      `<Override PartName="/${name}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/>`,
    );
  }

  if (chance(next, 0.35)) {
    // An external relationship has no part to carry: it must survive all the same.
    const id = `rIdLink${index}`;
    relationships.push({
      element: `<Relationship Id="${id}" Type="${RELATIONSHIP_TYPES.hyperlink}" Target="https://example.invalid/${index}" TargetMode="External"/>`,
      external: true,
    });
    sheet.preservedElements.set('hyperlinks', [`<hyperlinks><hyperlink ref="A1" r:id="${id}"/></hyperlinks>`]);
  }

  if (relationships.length > 0) sheet.preservedRelationships = relationships;
  return { declarations, hasDrawing, hasComments };
}

/** Editable chart kinds drawn by the fuzzer. */
const FUZZ_CHART_TYPES: readonly ChartType[] = ['col', 'bar', 'line', 'pie', 'area'];

/**
 * Adds modelled Phase 5 objects (page setup, tables, comments, charts, shapes,
 * and cell hyperlinks) on parts not already claimed by raw preserved stubs.
 */
function addModelledFeatures(
  next: () => number,
  workbook: WorkbookModel,
  sheet: SheetModel,
  index: number,
  used: { hasDrawing: boolean; hasComments: boolean },
): void {
  if (chance(next, 0.45)) {
    sheet.pageSetup = {
      orientation: chance(next, 0.5) ? 'landscape' : 'portrait',
      paperSize: pick(next, [1, 9] as const),
      scale: between(next, 50, 120),
      margins: { left: 0.5, right: 0.5, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 },
      headerFooter: { oddHeader: '&CRapport', oddFooter: '&LPage &P/&N' },
      printGridlines: chance(next, 0.5),
      printHeadings: chance(next, 0.4),
      ...(chance(next, 0.4) ? { rowBreaks: [10] } : {}),
      ...(chance(next, 0.4) ? { colBreaks: [3] } : {}),
    };
  }

  if (chance(next, 0.35)) {
    setCellValue(sheet, 'G1', 'Cat');
    setCellValue(sheet, 'H1', 'Val');
    setCellValue(sheet, 'G2', 'Alpha');
    setCellValue(sheet, 'H2', between(next, 1, 100));
    setCellValue(sheet, 'G3', 'Beta');
    setCellValue(sheet, 'H3', between(next, 1, 100));
    insertTable(workbook, sheet, {
      name: `Table_${index + 1}`,
      range: 'G1:H3',
      styleName: 'TableStyleMedium2',
    });
  }

  if (!used.hasComments && chance(next, 0.4)) {
    addComment(
      sheet,
      createComment({
        ref: `D${between(next, 1, 6)}`,
        author: 'Fuzzer',
        text: pick(next, TEXTS),
        visible: chance(next, 0.3),
      }),
    );
  }

  if (!used.hasDrawing && chance(next, 0.35)) {
    setCellValue(sheet, 'G5', 'Cat');
    setCellValue(sheet, 'H5', 'S1');
    setCellValue(sheet, 'G6', 'A');
    setCellValue(sheet, 'H6', 12);
    setCellValue(sheet, 'G7', 'B');
    setCellValue(sheet, 'H7', 24);
    const chart = createChart(sheet, {
      type: pick(next, FUZZ_CHART_TYPES),
      title: `Graph ${index + 1}`,
      dataRange: 'G5:H7',
    });
    sheet.charts = [...(sheet.charts ?? []), chart];
  }

  if (!used.hasDrawing && chance(next, 0.35)) {
    addDrawing(
      sheet,
      createShape(sheet, {
        preset: pick(next, ['rect', 'ellipse', 'roundRect'] as const),
        at: 'J2',
        fill: '4472C4',
        text: 'Forme',
      }),
    );
  }
}

/**
 * Builds a workbook from a seed.
 *
 * @param seed Seed to draw from.
 * @returns The workbook, and the seed that produced it.
 */
export function randomWorkbook(seed: number): WorkbookModel {
  const next = generator(seed);
  const workbook = createEmptyWorkbook({
    firstSheetName: pick(next, SHEET_NAMES),
    dateSystem: chance(next, 0.2) ? '1904' : '1900',
  });

  for (let index = 1; index < between(next, 1, 3); index += 1) addSheet(workbook, pick(next, SHEET_NAMES));

  const declarations: string[] = [];
  workbook.sheets.forEach((sheet, index) => {
    shapeSheet(next, sheet);
    fillCells(next, workbook, sheet);
    const preserved = addPreservedParts(next, workbook, sheet, index);
    declarations.push(...preserved.declarations);
    addModelledFeatures(next, workbook, sheet, index, preserved);
    if (chance(next, 0.2)) sheet.visibility = pick(next, ['hidden', 'veryHidden'] as const);
  });
  if (declarations.length > 0) {
    workbook.preservedContentTypes = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="${CONTENT_TYPES_NAMESPACE}">${declarations.join('')}</Types>`;
  }

  if (chance(next, 0.3)) {
    workbook.externalLinks = [
      {
        id: nextExternalLinkId(),
        target: 'source.xlsx',
        sheetNames: ['Data'],
        cache: [{ sheet: 'Data', cells: [{ ref: 'A1', t: 'n', v: between(next, 1, 999) }] }],
      },
    ];
  }
  if (chance(next, 0.3)) {
    addQuery(
      workbook,
      createQuery({
        name: 'ImportFuzz',
        source: { kind: 'file', location: 'source.csv', format: 'csv' },
        steps: [{ kind: 'selectColumns', columns: ['A'] }],
        load: { sheet: workbook.sheets[0]!.name },
      }),
    );
  }

  // A hidden sheet is never the one a workbook opens on: a model that said so
  // would be stating something no reader can show, and the file written from it
  // would carry two contradictory hints.
  const visible = workbook.sheets.map((sheet, index) => (sheet.visibility === 'visible' ? index : -1)).filter((index) => index >= 0);
  workbook.activeSheet = visible[between(next, 0, visible.length - 1)] ?? 0;
  const names = between(next, 0, 2);
  for (let index = 0; index < names; index += 1) {
    const target = pick(next, workbook.sheets);
    workbook.definedNames.push({
      name: `Nom${index}`,
      refersTo: `${target.name.includes(' ') ? `'${target.name}'` : target.name}!$A$1`,
      ...(chance(next, 0.5) ? { sheetId: target.id } : {}),
      ...(chance(next, 0.3) ? { hidden: true } : {}),
    });
  }
  if (chance(next, 0.3)) workbook.styles.preservedElements.set('dxfs', ['<dxfs count="1"><dxf><font><b/></font></dxf></dxfs>']);
  if (chance(next, 0.4)) workbook.props = { title: pick(next, TEXTS), creator: 'CellForge' };
  return workbook;
}
