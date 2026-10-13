/**
 * Structured tables: lifted from a package into the model, written back as real
 * `xl/tables/tableN.xml` parts that Excel, LibreOffice and openpyxl can open.
 *
 * Fidelity rule: only tables this application wrote are lifted. A table part
 * is lifted when it carries the CellForge stamp and re-serializes byte for byte
 * from what was parsed out of it — so nothing Excel added (a sort state, a
 * calculated column formula, query-table plumbing) can be lost by the
 * round trip. Every other table stays in the carried parts and is written back
 * unchanged.
 */

import { strFromU8, strToU8, zipSync } from 'fflate';
import {
  cellDisplayText,
  nextTableId,
  parseRange,
  tableRange,
  toCellKey,
  uniqueColumnNames,
  type SheetModel,
  type TableColumnModel,
  type TableModel,
  type TableTotalsFunction,
  type WorkbookModel,
} from '@cellforge/model';

import { safeUnzip } from './archive.js';
import {
  addRelationship,
  ensureContentType,
  ensureRootNamespace,
  escapeAttr,
  escapeBody,
  freeRelationshipId,
  hasStamp,
  insertWorksheetChild,
  mainStamp,
  nextIndex,
  NS_MAIN,
  NS_R,
  readRelationships,
  relationshipsPartOf,
  relativeTarget,
  removeWorksheetChildren,
  sheetPartPaths,
  stripContentType,
  worksheetChildren,
} from './package-parts.js';
import { reportDegradation, type CompatibilityReport } from './report.js';
import { attributeOf, childElement, childElements, decodeText, findElement } from './xml-text.js';

const REL_TABLE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/table';
const CT_TABLE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml';
const TABLE_PART = /^xl\/tables\/table(\d+)\.xml$/;

const TOTALS_FUNCTIONS = new Set<string>([
  'none',
  'sum',
  'min',
  'max',
  'average',
  'count',
  'countNums',
  'stdDev',
  'var',
  'custom',
]);

/**
 * Reports whether the workbook holds at least one modelled table.
 *
 * @param model Workbook to inspect.
 * @returns `true` when a sheet carries tables.
 */
export function workbookHasTables(model: WorkbookModel): boolean {
  return model.sheets.some((sheet) => (sheet.tables?.length ?? 0) > 0);
}

/**
 * Serializes a table to its part.
 *
 * Deterministic on purpose: the reader lifts a part only when this function
 * reproduces it exactly.
 *
 * @param table Table to write.
 * @param id Numeric table id, unique in the package.
 * @returns The part's XML.
 */
export function serializeTable(table: Omit<TableModel, 'id'>, id: number): string {
  const range = parseRange(table.ref);
  if (range === undefined) throw new Error(`Table ${table.name} has an invalid range: ${table.ref}`);
  const first = range.start.row;
  const last = range.end.row;
  const dataEnd = last - (table.totalsRow ? 1 : 0);
  const columnName = (col: number): string => toCellKey({ row: 0, col }).replace(/\d+$/, '');
  const filterRef = `${columnName(range.start.col)}${first + 1}:${columnName(range.end.col)}${dataEnd + 1}`;

  const attributes =
    `id="${id}" name="${escapeAttr(table.name)}" displayName="${escapeAttr(table.name)}" ref="${table.ref}"` +
    (table.headerRow ? '' : ' headerRowCount="0"') +
    (table.totalsRow ? ' totalsRowCount="1"' : ' totalsRowShown="0"');
  const filter = table.headerRow && table.autoFilter !== false ? `<autoFilter ref="${filterRef}"/>` : '';
  const columns = table.columns
    .map((column, index) => {
      const fn = column.totalsRowFunction ?? 'none';
      const totals =
        !table.totalsRow
          ? ''
          : fn !== 'none'
            ? ` totalsRowFunction="${fn}"`
            : column.totalsRowLabel === undefined
              ? ''
              : ` totalsRowLabel="${escapeAttr(column.totalsRowLabel)}"`;
      const formula =
        table.totalsRow && fn === 'custom' && column.totalsRowFormula !== undefined
          ? `<totalsRowFormula>${escapeBody(column.totalsRowFormula)}</totalsRowFormula>`
          : '';
      const head = `<tableColumn id="${index + 1}" name="${escapeAttr(column.name)}"${totals}`;
      return formula === '' ? `${head}/>` : `${head}>${formula}</tableColumn>`;
    })
    .join('');
  const style =
    table.styleName === undefined || table.styleName === ''
      ? ''
      : `<tableStyleInfo name="${escapeAttr(table.styleName)}" showFirstColumn="${table.showFirstColumn === true ? 1 : 0}" ` +
        `showLastColumn="${table.showLastColumn === true ? 1 : 0}" showRowStripes="${table.showRowStripes === false ? 0 : 1}" ` +
        `showColumnStripes="${table.showColumnStripes === true ? 1 : 0}"/>`;

  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<table xmlns="${NS_MAIN}" ${attributes}>${filter}` +
    `<tableColumns count="${table.columns.length}">${columns}</tableColumns>${style}${mainStamp()}</table>`
  );
}

/**
 * Reads a table part this application wrote.
 *
 * @param xml Part content.
 * @returns The table without its model id, and the numeric id the part states; `undefined` when the part is not understood.
 */
export function parseTable(xml: string): { id: number; table: Omit<TableModel, 'id'> } | undefined {
  const root = findElement(xml, 'table');
  if (root === undefined) return undefined;
  const open = `<x ${root.attributes}>`;
  const id = Number(attributeOf(open, 'id'));
  const name = attributeOf(open, 'name');
  const ref = attributeOf(open, 'ref');
  if (!Number.isInteger(id) || name === undefined || ref === undefined) return undefined;
  if (parseRange(ref) === undefined) return undefined;

  const headerRow = (attributeOf(open, 'headerRowCount') ?? '1') !== '0';
  const totalsRow = (attributeOf(open, 'totalsRowCount') ?? '0') !== '0';

  const columnsElement = childElement(root.body, 'tableColumns');
  if (columnsElement === undefined) return undefined;
  const columns: TableColumnModel[] = [];
  for (const element of childElements(columnsElement, 'tableColumn')) {
    const columnName = attributeOf(element, 'name');
    if (columnName === undefined) return undefined;
    const fn = attributeOf(element, 'totalsRowFunction');
    const label = attributeOf(element, 'totalsRowLabel');
    const formula = /<(?:\w+:)?totalsRowFormula\b[^>]*>([\s\S]*?)<\/(?:\w+:)?totalsRowFormula\s*>/.exec(element)?.[1];
    if (fn !== undefined && !TOTALS_FUNCTIONS.has(fn)) return undefined;
    columns.push({
      name: decodeText(columnName),
      ...(fn === undefined || fn === 'none' ? {} : { totalsRowFunction: fn as TableTotalsFunction }),
      ...(label === undefined ? {} : { totalsRowLabel: decodeText(label) }),
      ...(formula === undefined ? {} : { totalsRowFormula: decodeText(formula) }),
    });
  }

  const styleElement = childElement(root.body, 'tableStyleInfo');
  const styleName = styleElement === undefined ? undefined : attributeOf(styleElement, 'name');
  const flag = (attribute: string): boolean => attributeOf(styleElement ?? '', attribute) === '1';

  const table: Omit<TableModel, 'id'> = {
    name: decodeText(name),
    ref,
    columns,
    headerRow,
    totalsRow,
    ...(styleElement === undefined
      ? { styleName: '' }
      : { styleName: styleName === undefined ? '' : decodeText(styleName) }),
    ...(flag('showFirstColumn') ? { showFirstColumn: true } : {}),
    ...(flag('showLastColumn') ? { showLastColumn: true } : {}),
    showRowStripes: styleElement === undefined ? false : attributeOf(styleElement, 'showRowStripes') !== '0',
    ...(flag('showColumnStripes') ? { showColumnStripes: true } : {}),
    ...(headerRow && childElement(root.body, 'autoFilter') === undefined ? { autoFilter: false } : {}),
  };
  return { id, table };
}

/**
 * Lifts the tables this application wrote out of the carried parts.
 *
 * @param model Workbook built from a file.
 */
export function extractTables(model: WorkbookModel): void {
  for (const sheet of model.sheets) {
    const kept: NonNullable<SheetModel['preservedRelationships']> = [];
    const lifted: TableModel[] = [];
    const liftedRelationshipIds = new Set<string>();

    for (const entry of sheet.preservedRelationships ?? []) {
      const partName = entry.partName;
      const isTable = partName !== undefined && TABLE_PART.test(partName) && /\/relationships\/table"/.test(entry.element);
      const bytes = isTable ? model.preservedParts.get(partName) : undefined;
      if (!isTable || bytes === undefined || model.preservedParts.has(relationshipsPartOf(partName))) {
        kept.push(entry);
        continue;
      }
      const xml = strFromU8(bytes);
      const parsed = hasStamp(xml) ? parseTable(xml) : undefined;
      if (parsed === undefined || serializeTable(parsed.table, parsed.id) !== xml) {
        kept.push(entry);
        continue;
      }
      lifted.push({ id: nextTableId(), ...parsed.table });
      model.preservedParts.delete(partName);
      stripContentType(model, partName);
      const relationshipId = attributeOf(entry.element, 'Id');
      if (relationshipId !== undefined) liftedRelationshipIds.add(relationshipId);
    }

    if (lifted.length === 0) continue;
    sheet.tables = [...(sheet.tables ?? []), ...lifted];
    sheet.preservedRelationships = kept.length === 0 ? undefined : kept;

    // The element that named the lifted parts goes; the ones that name foreign
    // tables stay, with their count corrected.
    const fragments = sheet.preservedElements.get('tableParts');
    if (fragments !== undefined) {
      const remaining = fragments
        .flatMap((fragment) => childElements(fragment, 'tablePart'))
        .filter((part) => !liftedRelationshipIds.has(attributeOf(part, 'r:id') ?? ''));
      if (remaining.length === 0) sheet.preservedElements.delete('tableParts');
      else sheet.preservedElements.set('tableParts', [`<tableParts count="${remaining.length}">${remaining.join('')}</tableParts>`]);
    }
  }
}

/**
 * Returns a copy of the table whose column names match the header cells.
 *
 * Excel repairs a file whose header cells differ from the column names, and the
 * header cells are what the user edits in the grid: they win.
 *
 * @param sheet Worksheet that holds the table.
 * @param table Table to read.
 * @returns The table as it must be written.
 */
function withHeaderNames(sheet: SheetModel, table: TableModel): TableModel {
  if (!table.headerRow) return table;
  const range = tableRange(table);
  const names = table.columns.map((column, index) => {
    const cell = sheet.cells.get(toCellKey({ row: range.start.row, col: range.start.col + index }));
    const text = cell === undefined || cell.t === 'z' ? '' : cellDisplayText(cell).trim();
    return text === '' ? column.name : text;
  });
  const unique = uniqueColumnNames(names);
  return { ...table, columns: table.columns.map((column, index) => ({ ...column, name: unique[index]! })) };
}

/**
 * Writes modelled tables into a package after the hybrid patches.
 *
 * Tables the file already carries are left as they are; ours are added next to
 * them — ids and names are chosen so they cannot collide, and a table whose
 * cells a carried table already covers is not written (and is reported).
 *
 * @param bytes Package produced by the hybrid writer.
 * @param model Workbook owning the tables.
 * @param report Report receiving a degradation when a table had to be dropped.
 * @returns The package with the table parts attached.
 */
export function applyTables(bytes: Uint8Array, model: WorkbookModel, report?: CompatibilityReport): Uint8Array {
  if (!workbookHasTables(model)) return bytes;
  const archive = safeUnzip(bytes);
  const sheetParts = sheetPartPaths(archive);

  // What the carried tables already use.
  const usedIds = new Set<number>();
  const usedNames = new Set<string>();
  for (const [name, content] of Object.entries(archive)) {
    if (!TABLE_PART.test(name)) continue;
    const root = findElement(strFromU8(content), 'table');
    if (root === undefined) continue;
    const open = `<x ${root.attributes}>`;
    const id = Number(attributeOf(open, 'id'));
    if (Number.isInteger(id)) usedIds.add(id);
    for (const attribute of ['name', 'displayName']) {
      const value = attributeOf(open, attribute);
      if (value !== undefined) usedNames.add(decodeText(value).toLowerCase());
    }
  }
  for (const defined of model.definedNames) usedNames.add(defined.name.toLowerCase());

  let partIndex = nextIndex([...Object.keys(archive), ...model.preservedParts.keys()], TABLE_PART);
  let nextId = Math.max(0, ...usedIds) + 1;

  model.sheets.forEach((sheet, sheetIndex) => {
    const tables = sheet.tables;
    const sheetPart = sheetParts[sheetIndex];
    if (tables === undefined || tables.length === 0 || sheetPart === undefined) return;

    const relationships = readRelationships(archive, sheetPart);
    const foreignRanges = relationships
      .filter((entry) => entry.type === REL_TABLE && entry.part !== undefined && archive[entry.part] !== undefined)
      .map((entry) => {
        const root = findElement(strFromU8(archive[entry.part!]!), 'table');
        return root === undefined ? undefined : parseRange(attributeOf(`<x ${root.attributes}>`, 'ref') ?? '');
      })
      .filter((range): range is NonNullable<typeof range> => range !== undefined);

    const written: string[] = [];
    let filterConflict = false;
    for (const modelled of tables) {
      const table = withHeaderNames(sheet, modelled);
      const range = tableRange(table);
      const overlaps = foreignRanges.some(
        (other) =>
          other.start.row <= range.end.row &&
          range.start.row <= other.end.row &&
          other.start.col <= range.end.col &&
          range.start.col <= other.end.col,
      );
      if (overlaps) {
        if (report !== undefined) reportDegradation(report, 'tables');
        continue;
      }

      let name = table.name;
      if (usedNames.has(name.toLowerCase())) {
        let suffix = 2;
        while (usedNames.has(`${table.name}_${suffix}`.toLowerCase())) suffix += 1;
        name = `${table.name}_${suffix}`;
      }
      usedNames.add(name.toLowerCase());

      const id = nextId;
      nextId += 1;
      const partName = `xl/tables/table${partIndex}.xml`;
      partIndex += 1;
      archive[partName] = strToU8(serializeTable({ ...table, name }, id));
      ensureContentType(archive, partName, CT_TABLE);

      const relationshipId = freeRelationshipId(relationships, 'cftb');
      relationships.push({ id: relationshipId, type: REL_TABLE, target: '', part: partName, element: '' });
      addRelationship(archive, sheetPart, {
        id: relationshipId,
        type: REL_TABLE,
        target: relativeTarget(sheetPart, partName),
      });
      written.push(`<tablePart r:id="${relationshipId}"/>`);

      if (
        sheet.autoFilter !== undefined &&
        sheet.autoFilter.start.row <= range.end.row &&
        range.start.row <= sheet.autoFilter.end.row &&
        sheet.autoFilter.start.col <= range.end.col &&
        range.start.col <= sheet.autoFilter.end.col
      ) {
        filterConflict = true;
      }
    }
    if (written.length === 0) return;

    let sheetXml = strFromU8(archive[sheetPart]!);
    // A sheet-level filter over a table is a second filter on the same cells;
    // Excel repairs the file. The table's own filter replaces it.
    if (filterConflict) sheetXml = removeWorksheetChildren(sheetXml, 'autoFilter');

    const existing = worksheetChildren(sheetXml).find((child) => child.name === 'tableParts');
    const carried = existing === undefined ? [] : childElements(sheetXml.slice(existing.start, existing.end), 'tablePart');
    const element = `<tableParts count="${carried.length + written.length}">${[...carried, ...written].join('')}</tableParts>`;
    sheetXml =
      existing === undefined
        ? insertWorksheetChild(sheetXml, 'tableParts', element)
        : `${sheetXml.slice(0, existing.start)}${element}${sheetXml.slice(existing.end)}`;
    sheetXml = ensureRootNamespace(sheetXml, 'r', NS_R);
    archive[sheetPart] = strToU8(sheetXml);
  });

  return zipSync(archive, { level: 6 });
}
