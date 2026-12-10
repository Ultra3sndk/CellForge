/**
 * Worksheet structure, views, columns, rows (including outlines, sparse high-index
 * rows, and default row/column styles), hyperlinks, tab colours, sheet namespaces,
 * and `pageSetUpPr` flags.
 */

import {
  parseCellKey,
  parseRange,
  resolveStyle,
  styleKey,
  toCellKey,
  type CellStyleModel,
  type FrozenPanesModel,
  type HyperlinkModel,
  type PageSetupModel,
  type SelectionModel,
  type SheetViewMode,
  type SplitPanesModel,
  type WorkbookModel,
} from '@cellforge/model';
import { strFromU8, strToU8 } from 'fflate';

import {
  MAX_DENSE_ROW_INDEX,
  NAMED_VIEW_ATTRIBUTES,
  PREFIX,
  REL_HYPERLINK,
} from './ooxml-shared.js';
import { createArchiveStyleInterner, type ArchiveStyleInterner } from './ooxml-styles.js';
import {
  NS_R,
  addRelationship,
  ensureRootNamespace,
  freeRelationshipId,
  insertWorksheetChild,
  readRelationships,
} from './package-parts.js';
import { withPageSetUpPr } from './page-setup.js';
import {
  attributeOf,
  childElement,
  childElements,
  decodeText,
  directChildren,
  escapeAttribute,
  findElement,
  replaceElement,
  setAttribute,
  withAttribute,
} from './xml-text.js';

/** Cell hyperlinks to write or update, per worksheet index then cell ref. */
export type WorkbookHyperlinks = Map<number, Map<string, HyperlinkModel>>;

/** Tab colours to write, per worksheet index; `undefined` removes one. */
export type WorkbookTabColors = Map<number, string | undefined>;

/** Namespace declarations to state on each worksheet root, by sheet index. */
export type WorkbookSheetNamespaces = Map<number, Record<string, string>>;

/** Page setups whose `sheetPr` facts (fit to page, automatic breaks) must be written, by sheet index. */
export type WorkbookPageSetUpPr = Map<number, PageSetupModel>;

/** Column metadata `<cols>` has to state for a worksheet. */
export interface ColumnOutline {
  /** Width in Excel character units, absent when the column keeps the default. */
  width?: number;
  hidden: boolean;
  /** Outline level, 0 for a column that is not grouped. */
  level: number;
  /** Default style applied to unstyled cells of this column (`<col style="..."/>`). */
  style?: CellStyleModel;
}

/** The shape of one worksheet: its columns, its grouping, its default sizes and styles. */
export interface SheetStructure {
  /** Row index to outline level; every level is 1 or more. */
  rowLevels: Map<number, number>;
  /** Column index to outline level; every level is 1 or more. */
  colLevels: Map<number, number>;
  /** Every column the sheet describes, widths, hiding, outline, and default styles included. */
  columns: Map<number, ColumnOutline>;
  /** Row index to default style (`<row s="..." customFormat="1">`). */
  rowStyles?: Map<number, CellStyleModel>;
  /** Whether the grid is drawn behind the cells; absent means the format default. */
  showGridLines?: boolean;
  /** Display zoom in percent, when the sheet states one. */
  zoomScale?: number;
  /** Whether the sheet runs right to left; absent means left to right. */
  rightToLeft?: boolean;
  /** Whether a cell holding zero shows it; absent means nothing was stated. */
  showZeros?: boolean;
  /** Whether cells show their formulas; absent means nothing was stated. */
  showFormulas?: boolean;
  /** Whether the row and column headers are drawn; absent means nothing was stated. */
  showRowColHeaders?: boolean;
  /** View the file was saved in; absent means nothing was stated. */
  viewMode?: SheetViewMode;
  /** Zoom of the ordinary grid view in percent; absent means nothing was stated. */
  zoomScaleNormal?: number;
  /** Whether every row starts hidden; absent means nothing was stated. */
  zeroHeight?: boolean;
  /** Characters a column of default width holds; absent means nothing was stated. */
  baseColWidth?: number;
  /** Whether the default row height was set by hand; absent means nothing was stated. */
  customHeight?: boolean;
  /** Whether the top edge carries the thick border; absent means nothing was stated. */
  thickTop?: boolean;
  /** Whether the bottom edge carries the thick border; absent means nothing was stated. */
  thickBottom?: boolean;
  /** Attributes of `<sheetView>` kept verbatim, by name. */
  preservedViewAttributes?: Map<string, string>;
  /** Selections the file stated, per pane. */
  selections?: SelectionModel[];
  /** Split view the model carries, when it carries one. */
  splitPanes?: SplitPanesModel;
  /** Frozen panes carrying non-default `topLeftCell`, `activePane`, or `state="frozenSplit"`. */
  frozenPanes?: FrozenPanesModel;
  /** Default column width in character units, when the sheet states one. */
  defaultColWidth?: number;
  /** Default row height in points, when the sheet states one. */
  defaultRowHeight?: number;
  /** Sparse row height/hidden overrides at indices >= `MAX_DENSE_ROW_INDEX`. */
  sparseRows?: Map<number, { height?: number; hidden?: boolean }>;
}

/** The shape of a workbook, keyed by worksheet index. */
export type WorkbookStructure = Map<number, SheetStructure>;

function maximumLevel(levels: ReadonlyMap<number, number>): number {
  let maximum = 0;
  for (const level of levels.values()) maximum = Math.max(maximum, level);
  return maximum;
}

/** Collects the shape the model asks for, worksheet by worksheet. */
export function structurePlan(model: WorkbookModel): WorkbookStructure {
  const plan: WorkbookStructure = new Map();
  model.sheets.forEach((sheet, index) => {
    const rowLevels = new Map([...sheet.rowLevels].filter(([, level]) => level > 0));
    const colLevels = new Map([...sheet.colLevels].filter(([, level]) => level > 0));

    const columns = new Map<number, ColumnOutline>();
    for (const column of new Set([
      ...sheet.colWidths.keys(),
      ...sheet.hiddenCols,
      ...colLevels.keys(),
      ...(sheet.colStyles?.keys() ?? []),
    ])) {
      if (!Number.isInteger(column) || column < 0 || column > 16_383) continue;
      const width = sheet.colWidths.get(column);
      const colStyleIdx = sheet.colStyles?.get(column);
      const style = colStyleIdx === undefined ? undefined : resolveStyle(model, colStyleIdx);
      columns.set(column, {
        ...(width === undefined ? {} : { width }),
        hidden: sheet.hiddenCols.has(column),
        level: colLevels.get(column) ?? 0,
        ...(style === undefined ? {} : { style }),
      });
    }

    const rowStyles = new Map<number, CellStyleModel>();
    for (const [rowIndex, styleIndex] of sheet.rowStyles ?? []) {
      if (Number.isInteger(rowIndex) && rowIndex >= 0 && rowIndex <= 1_048_575) {
        rowStyles.set(rowIndex, resolveStyle(model, styleIndex));
      }
    }

    const sparseRows = new Map<number, { height?: number; hidden?: boolean }>();
    for (const [rowIndex, height] of sheet.rowHeights) {
      if (Number.isInteger(rowIndex) && rowIndex >= MAX_DENSE_ROW_INDEX && rowIndex <= 1_048_575) {
        sparseRows.set(rowIndex, { height });
      }
    }
    for (const rowIndex of sheet.hiddenRows) {
      if (Number.isInteger(rowIndex) && rowIndex >= MAX_DENSE_ROW_INDEX && rowIndex <= 1_048_575) {
        const existing = sparseRows.get(rowIndex);
        sparseRows.set(rowIndex, { ...(existing ?? {}), hidden: true });
      }
    }

    plan.set(index, {
      rowLevels,
      colLevels,
      columns,
      ...(rowStyles.size === 0 ? {} : { rowStyles }),
      ...(sparseRows.size === 0 ? {} : { sparseRows }),
      defaultColWidth: sheet.defaultColWidth,
      defaultRowHeight: sheet.defaultRowHeight,
      ...(sheet.showGridLines === undefined ? {} : { showGridLines: sheet.showGridLines }),
      ...(sheet.zoomScale === undefined ? {} : { zoomScale: sheet.zoomScale }),
      ...(sheet.rightToLeft === undefined ? {} : { rightToLeft: sheet.rightToLeft }),
      ...(sheet.showZeros === undefined ? {} : { showZeros: sheet.showZeros }),
      ...(sheet.showFormulas === undefined ? {} : { showFormulas: sheet.showFormulas }),
      ...(sheet.showRowColHeaders === undefined ? {} : { showRowColHeaders: sheet.showRowColHeaders }),
      ...(sheet.viewMode === undefined ? {} : { viewMode: sheet.viewMode }),
      ...(sheet.zoomScaleNormal === undefined ? {} : { zoomScaleNormal: sheet.zoomScaleNormal }),
      ...(sheet.zeroHeight === undefined ? {} : { zeroHeight: sheet.zeroHeight }),
      ...(sheet.baseColWidth === undefined ? {} : { baseColWidth: sheet.baseColWidth }),
      ...(sheet.customHeight === undefined ? {} : { customHeight: sheet.customHeight }),
      ...(sheet.thickTop === undefined ? {} : { thickTop: sheet.thickTop }),
      ...(sheet.thickBottom === undefined ? {} : { thickBottom: sheet.thickBottom }),
      ...(sheet.preservedViewAttributes === undefined
        ? {}
        : { preservedViewAttributes: new Map(sheet.preservedViewAttributes) }),
      ...(sheet.selections === undefined || sheet.selections.length === 0
        ? {}
        : { selections: sheet.selections.map((selection) => ({ ...selection })) }),
      ...(sheet.splitPanes === undefined ? {} : { splitPanes: { ...sheet.splitPanes } }),
      ...((sheet.panes.frozenRows > 0 || sheet.panes.frozenCols > 0) &&
      (sheet.panes.state === 'frozenSplit' ||
        sheet.panes.topLeftCell !== undefined ||
        sheet.panes.activePane !== undefined)
        ? { frozenPanes: { ...sheet.panes } }
        : {}),
    });
  });
  return plan;
}

interface ResolvedColumnOutline {
  width?: number;
  hidden: boolean;
  level: number;
  styleId?: number;
}

function columnElements(columns: ReadonlyMap<number, ResolvedColumnOutline>): string[] {
  const elements: string[] = [];
  let start: number | undefined;
  let end: number | undefined;
  let current: ResolvedColumnOutline | undefined;

  const flush = (): void => {
    if (current === undefined || start === undefined || end === undefined) return;
    const attributes = [`min="${start + 1}"`, `max="${end + 1}"`];
    if (current.width !== undefined) attributes.push(`width="${current.width}"`, 'customWidth="1"');
    if (current.styleId !== undefined && current.styleId > 0) attributes.push(`style="${current.styleId}"`);
    if (current.hidden) attributes.push('hidden="1"');
    if (current.level > 0) attributes.push(`outlineLevel="${current.level}"`);
    elements.push(`<col ${attributes.join(' ')}/>`);
  };

  for (const index of [...columns.keys()].sort((left, right) => left - right)) {
    const outline = columns.get(index)!;
    const continues =
      current !== undefined &&
      end === index - 1 &&
      current.width === outline.width &&
      current.hidden === outline.hidden &&
      current.level === outline.level &&
      current.styleId === outline.styleId;
    if (!continues) {
      flush();
      start = index;
      current = outline;
    }
    end = index;
  }
  flush();
  return elements;
}

function replaceColumns(xml: string, columns: ReadonlyMap<number, ResolvedColumnOutline>): string | undefined {
  const cols = `<cols>${columnElements(columns).join('')}</cols>`;
  const existing = findElement(xml, 'cols');
  if (existing !== undefined) return replaceElement(xml, existing, cols);

  const sheetData = findElement(xml, 'sheetData');
  if (sheetData === undefined) return undefined;
  return `${xml.slice(0, sheetData.start)}${cols}${xml.slice(sheetData.start)}`;
}

function applyRowMetadata(
  xml: string,
  levels: ReadonlyMap<number, number>,
  sparseRows?: ReadonlyMap<number, { height?: number; hidden?: boolean }>,
  rowStyleIds?: ReadonlyMap<number, number>,
): string | undefined {
  if (
    levels.size === 0 &&
    (sparseRows === undefined || sparseRows.size === 0) &&
    (rowStyleIds === undefined || rowStyleIds.size === 0)
  ) {
    return undefined;
  }
  const sheetData = findElement(xml, 'sheetData');
  if (sheetData === undefined) return undefined;

  const pending = new Map<number, { level?: number; height?: number; hidden?: boolean; styleId?: number }>();
  for (const [index, level] of levels) {
    pending.set(index, { level });
  }
  for (const [index, meta] of sparseRows ?? []) {
    pending.set(index, { ...(pending.get(index) ?? {}), ...meta });
  }
  for (const [index, styleId] of rowStyleIds ?? []) {
    if (styleId > 0) pending.set(index, { ...(pending.get(index) ?? {}), styleId });
  }
  if (pending.size === 0) return undefined;

  const output: string[] = [];
  let changed = false;

  const buildEmptyRow = (
    index: number,
    entry: { level?: number; height?: number; hidden?: boolean; styleId?: number },
  ): string => {
    const attrs = [`r="${index + 1}"`];
    if (entry.styleId !== undefined) attrs.push(`s="${entry.styleId}"`, 'customFormat="1"');
    if (entry.height !== undefined) attrs.push(`ht="${entry.height}"`, 'customHeight="1"');
    if (entry.hidden === true) attrs.push('hidden="1"');
    if (entry.level !== undefined) attrs.push(`outlineLevel="${entry.level}"`);
    return `<row ${attrs.join(' ')}></row>`;
  };

  const insertBefore = (limit: number): void => {
    for (const index of [...pending.keys()].filter((candidate) => candidate < limit).sort((left, right) => left - right)) {
      output.push(buildEmptyRow(index, pending.get(index)!));
      pending.delete(index);
      changed = true;
    }
  };

  for (const element of childElements(sheetData.body, 'row')) {
    const reference = attributeOf(element, 'r');
    if (reference === undefined) {
      output.push(element);
      continue;
    }
    const index = Number(reference) - 1;
    insertBefore(index);
    const entry = pending.get(index);
    if (entry === undefined) {
      output.push(element);
      continue;
    }
    pending.delete(index);
    let updated = element;
    if (entry.styleId !== undefined) {
      updated = withAttribute(withAttribute(updated, 's', String(entry.styleId)), 'customFormat', '1');
    }
    if (entry.height !== undefined) {
      updated = withAttribute(withAttribute(updated, 'ht', String(entry.height)), 'customHeight', '1');
    }
    if (entry.hidden === true) {
      updated = withAttribute(updated, 'hidden', '1');
    }
    if (entry.level !== undefined) {
      updated = withAttribute(updated, 'outlineLevel', String(entry.level));
    }
    output.push(updated);
    changed = true;
  }
  insertBefore(Number.POSITIVE_INFINITY);

  if (!changed) return undefined;
  return replaceElement(xml, sheetData, `<sheetData${sheetData.attributes}>${output.join('')}</sheetData>`);
}

function applySheetFormat(xml: string, structure: SheetStructure): string | undefined {
  const sheetFormatPr = findElement(xml, 'sheetFormatPr');
  if (sheetFormatPr === undefined) return undefined;

  let attributes = sheetFormatPr.attributes;
  const rowLevel = maximumLevel(structure.rowLevels);
  const colLevel = maximumLevel(structure.colLevels);
  if (rowLevel > 0) attributes = setAttribute(attributes, 'outlineLevelRow', String(rowLevel));
  if (colLevel > 0) attributes = setAttribute(attributes, 'outlineLevelCol', String(colLevel));
  if (structure.defaultColWidth !== undefined) {
    attributes = setAttribute(attributes, 'defaultColWidth', String(structure.defaultColWidth));
  }
  if (structure.defaultRowHeight !== undefined) {
    attributes = setAttribute(attributes, 'defaultRowHeight', String(structure.defaultRowHeight));
  }
  if (structure.baseColWidth !== undefined) {
    attributes = setAttribute(attributes, 'baseColWidth', String(structure.baseColWidth));
  }
  for (const [name, value] of [
    ['zeroHeight', structure.zeroHeight],
    ['customHeight', structure.customHeight],
    ['thickTop', structure.thickTop],
    ['thickBottom', structure.thickBottom],
  ] as const) {
    if (value !== undefined) attributes = setAttribute(attributes, name, value ? '1' : '0');
  }
  if (attributes === sheetFormatPr.attributes) return undefined;
  return replaceElement(xml, sheetFormatPr, `<sheetFormatPr${attributes}/>`);
}

function applySheetViews(xml: string, structure: SheetStructure): string | undefined {
  const view = findElement(xml, 'sheetView');
  if (view === undefined) return undefined;

  let attributes = view.attributes;
  if (structure.showGridLines !== undefined) {
    attributes = setAttribute(attributes, 'showGridLines', structure.showGridLines ? '1' : '0');
  }
  if (structure.zoomScale !== undefined) {
    attributes = setAttribute(attributes, 'zoomScale', String(structure.zoomScale));
  }
  if (structure.rightToLeft !== undefined) {
    attributes = setAttribute(attributes, 'rightToLeft', structure.rightToLeft ? '1' : '0');
  }
  for (const [name, value] of [
    ['showZeros', structure.showZeros],
    ['showFormulas', structure.showFormulas],
    ['showRowColHeaders', structure.showRowColHeaders],
  ] as const) {
    if (value !== undefined) attributes = setAttribute(attributes, name, value ? '1' : '0');
  }
  if (structure.viewMode !== undefined) attributes = setAttribute(attributes, 'view', structure.viewMode);
  if (structure.zoomScaleNormal !== undefined) {
    attributes = setAttribute(attributes, 'zoomScaleNormal', String(structure.zoomScaleNormal));
  }
  for (const [name, value] of structure.preservedViewAttributes ?? []) {
    if (NAMED_VIEW_ATTRIBUTES.has(name)) continue;
    attributes = setAttribute(attributes, name, value);
  }
  if (attributes === view.attributes) return undefined;

  const openTagMatch = /^<((?:\w+:)?sheetView)\b/.exec(xml.slice(view.start));
  const tagName = openTagMatch?.[1] ?? 'sheetView';
  const opening = `<${tagName}${view.attributes}`;
  return xml.slice(0, view.start) + `<${tagName}${attributes}` + xml.slice(view.start + opening.length);
}

function applySheetViewChildren(xml: string, structure: SheetStructure): string | undefined {
  const selections = structure.selections ?? [];
  const pane = paneElement(structure.splitPanes) || frozenPaneElement(structure.frozenPanes);
  if (pane === '' && selections.length === 0) return undefined;
  const view = findElement(xml, 'sheetView');
  if (view === undefined) return undefined;

  const openTagMatch = /^<((?:\w+:)?sheetView)\b/.exec(xml.slice(view.start));
  const tagName = openTagMatch?.[1] ?? 'sheetView';

  const elements = selections.map((selection) => {
    const attributes = [
      ...(selection.pane === undefined ? [] : [`pane="${escapeAttribute(selection.pane)}"`]),
      ...(selection.activeCell === undefined ? [] : [`activeCell="${escapeAttribute(selection.activeCell)}"`]),
      ...(selection.sqref === undefined ? [] : [`sqref="${escapeAttribute(selection.sqref)}"`]),
    ];
    return `<selection ${attributes.join(' ')}/>`;
  });

  const withoutSelections = view.body.replace(
    new RegExp(`<${PREFIX}selection\\b[^>]*\\/>|<${PREFIX}selection\\b[^>]*>[\\s\\S]*?</${PREFIX}selection\\s*>`, 'g'),
    '',
  );
  const body =
    pane === ''
      ? withoutSelections
      : withoutSelections.replace(
          new RegExp(`<${PREFIX}pane\\b[^>]*\\/>|<${PREFIX}pane\\b[^>]*>[\\s\\S]*?</${PREFIX}pane\\s*>`),
          '',
        );
  return replaceElement(xml, view, `<${tagName}${view.attributes}>${pane}${body}${elements.join('')}</${tagName}>`);
}

function paneElement(split: SplitPanesModel | undefined): string {
  if (split === undefined) return '';
  const attributes = [
    ...(split.x === undefined ? [] : [`xSplit="${String(split.x)}"`]),
    ...(split.y === undefined ? [] : [`ySplit="${String(split.y)}"`]),
    ...(split.topLeftCell === undefined ? [] : [`topLeftCell="${escapeAttribute(split.topLeftCell)}"`]),
    ...(split.activePane === undefined ? [] : [`activePane="${escapeAttribute(split.activePane)}"`]),
    'state="split"',
  ];
  return `<pane ${attributes.join(' ')}/>`;
}

function frozenPaneElement(frozen: FrozenPanesModel | undefined): string {
  if (frozen === undefined || (frozen.frozenRows <= 0 && frozen.frozenCols <= 0)) return '';
  const defaultTopLeft = toCellKey({ row: Math.max(0, frozen.frozenRows), col: Math.max(0, frozen.frozenCols) });
  const defaultActive =
    frozen.frozenCols > 0 && frozen.frozenRows > 0
      ? 'bottomRight'
      : frozen.frozenCols > 0
        ? 'topRight'
        : 'bottomLeft';
  const attributes = [
    ...(frozen.frozenCols > 0 ? [`xSplit="${String(frozen.frozenCols)}"`] : []),
    ...(frozen.frozenRows > 0 ? [`ySplit="${String(frozen.frozenRows)}"`] : []),
    `topLeftCell="${escapeAttribute(frozen.topLeftCell ?? defaultTopLeft)}"`,
    `activePane="${escapeAttribute(frozen.activePane ?? defaultActive)}"`,
    `state="${frozen.state === 'frozenSplit' ? 'frozenSplit' : 'frozen'}"`,
  ];
  return `<pane ${attributes.join(' ')}/>`;
}

/** Writes the shape of every worksheet: columns, grouping, default sizes, views, and row/column default styles. */
export function applyStructure(
  archive: Record<string, Uint8Array>,
  plan: WorkbookStructure,
  partPaths: readonly (string | undefined)[],
): boolean {
  let interner: ArchiveStyleInterner | undefined;
  let internerInit = false;
  const resolvedStyleCache = new Map<string, number | undefined>();
  const resolveDefaultStyleId = (style: CellStyleModel | undefined): number | undefined => {
    if (style === undefined) return undefined;
    const key = styleKey(style);
    if (resolvedStyleCache.has(key)) return resolvedStyleCache.get(key);
    if (!internerInit) {
      internerInit = true;
      interner = createArchiveStyleInterner(archive);
    }
    const id = interner?.intern(style);
    resolvedStyleCache.set(key, id);
    return id;
  };

  let patched = false;
  for (const [sheetIndex, structure] of [...plan.entries()].sort((left, right) => left[0] - right[0])) {
    const partName = partPaths[sheetIndex];
    if (partName === undefined) continue;
    const part = archive[partName];
    if (part === undefined) continue;

    let xml = strFromU8(part);
    let changed = false;
    if (structure.columns.size > 0) {
      const resolvedColumns = new Map<number, ResolvedColumnOutline>();
      for (const [colIdx, col] of structure.columns) {
        const styleId = resolveDefaultStyleId(col.style);
        resolvedColumns.set(colIdx, {
          ...(col.width === undefined ? {} : { width: col.width }),
          hidden: col.hidden,
          level: col.level,
          ...(styleId === undefined || styleId <= 0 ? {} : { styleId }),
        });
      }
      const columns = replaceColumns(xml, resolvedColumns);
      if (columns !== undefined) {
        xml = columns;
        changed = true;
      }
    }

    let resolvedRowStyles: Map<number, number> | undefined;
    if (structure.rowStyles !== undefined && structure.rowStyles.size > 0) {
      resolvedRowStyles = new Map();
      for (const [rowIdx, style] of structure.rowStyles) {
        const styleId = resolveDefaultStyleId(style);
        if (styleId !== undefined && styleId > 0) resolvedRowStyles.set(rowIdx, styleId);
      }
    }
    const rows = applyRowMetadata(xml, structure.rowLevels, structure.sparseRows, resolvedRowStyles);
    if (rows !== undefined) {
      xml = rows;
      changed = true;
    }
    const format = applySheetFormat(xml, structure);
    if (format !== undefined) {
      xml = format;
      changed = true;
    }
    const views = applySheetViews(xml, structure);
    if (views !== undefined) {
      xml = views;
      changed = true;
    }
    const selections = applySheetViewChildren(xml, structure);
    if (selections !== undefined) {
      xml = selections;
      changed = true;
    }
    if (changed) {
      archive[partName] = strToU8(xml);
      patched = true;
    }
  }
  if (interner?.flush() === true) patched = true;
  return patched;
}

/** Collects cell hyperlinks (`CellModel.l`) to write or update, worksheet by worksheet. */
export function hyperlinksPlan(model: WorkbookModel): WorkbookHyperlinks {
  const plan: WorkbookHyperlinks = new Map();
  model.sheets.forEach((sheet, index) => {
    const links = new Map<string, HyperlinkModel>();
    for (const [key, cell] of sheet.cells) {
      if (cell.l !== undefined && cell.l.target !== '') {
        links.set(key.toUpperCase(), {
          target: cell.l.target,
          ...(cell.l.tooltip === undefined ? {} : { tooltip: cell.l.tooltip }),
        });
      }
    }
    if (links.size > 0) plan.set(index, links);
  });
  return plan;
}

/** Ensures every cell hyperlink in the model is represented in `<hyperlinks>`. */
export function applyHyperlinks(
  archive: Record<string, Uint8Array>,
  plan: WorkbookHyperlinks,
  partPaths: readonly (string | undefined)[],
): boolean {
  let patched = false;
  for (const [sheetIndex, links] of plan) {
    const partName = partPaths[sheetIndex];
    if (partName === undefined) continue;
    const part = archive[partName];
    if (part === undefined) continue;

    let xml = strFromU8(part);
    const existingRels = readRelationships(archive, partName);
    const relTargetsById = new Map(existingRels.map((rel) => [rel.id, rel.target]));

    const existingBlock = directChildren(xml).find((child) => child.name === 'hyperlinks');
    const existingXml = existingBlock === undefined ? '' : xml.slice(existingBlock.start, existingBlock.end);
    const existingEntries = existingBlock === undefined ? [] : childElements(existingXml, 'hyperlink');

    const entriesByRef = new Map<string, string>();
    const orderedRefs: string[] = [];
    const existingRangeEntries: Array<{
      startRow: number;
      startCol: number;
      endRow: number;
      endCol: number;
      entry: string;
    }> = [];
    for (const entry of existingEntries) {
      const ref = attributeOf(entry, 'ref');
      if (ref === undefined) continue;
      const key = ref.toUpperCase();
      entriesByRef.set(key, entry);
      orderedRefs.push(key);
      if (key.includes(':')) {
        const parsed = parseRange(key);
        if (parsed !== undefined) {
          existingRangeEntries.push({
            startRow: Math.min(parsed.start.row, parsed.end.row),
            startCol: Math.min(parsed.start.col, parsed.end.col),
            endRow: Math.max(parsed.start.row, parsed.end.row),
            endCol: Math.max(parsed.start.col, parsed.end.col),
            entry,
          });
        }
      }
    }

    const hyperlinkMatchesEntry = (
      entry: string,
      isInternal: boolean,
      expectedTarget: string,
      tooltip: string | undefined,
    ): boolean => {
      const currentTooltip = attributeOf(entry, 'tooltip');
      const decodedTooltip = currentTooltip === undefined ? undefined : decodeText(currentTooltip);
      const tooltipMatches = (decodedTooltip ?? '') === (tooltip ?? '');
      if (!tooltipMatches) return false;
      if (isInternal) {
        const loc = attributeOf(entry, 'location');
        return loc !== undefined && decodeText(loc) === expectedTarget;
      }
      const rid = attributeOf(entry, 'r:id');
      return rid !== undefined && relTargetsById.get(rid) === expectedTarget;
    };

    let sheetChanged = false;
    let needsRNamespace = false;
    for (const [ref, link] of links) {
      const isInternal = link.target.startsWith('#');
      const expectedTarget = isInternal ? link.target.slice(1) : link.target;
      const existing = entriesByRef.get(ref);
      if (existing !== undefined && hyperlinkMatchesEntry(existing, isInternal, expectedTarget, link.tooltip)) {
        continue;
      }
      if (existing === undefined && existingRangeEntries.length > 0) {
        const coord = parseCellKey(ref);
        if (
          coord !== undefined &&
          existingRangeEntries.some(
            (range) =>
              coord.row >= range.startRow &&
              coord.row <= range.endRow &&
              coord.col >= range.startCol &&
              coord.col <= range.endCol &&
              hyperlinkMatchesEntry(range.entry, isInternal, expectedTarget, link.tooltip),
          )
        ) {
          continue;
        }
      }

      const tooltipAttr =
        link.tooltip === undefined || link.tooltip === ''
          ? ''
          : ` tooltip="${escapeAttribute(link.tooltip)}"`;
      let newEntry: string;
      if (isInternal) {
        newEntry = `<hyperlink ref="${escapeAttribute(ref)}" location="${escapeAttribute(expectedTarget)}"${tooltipAttr}/>`;
      } else {
        const id = freeRelationshipId(existingRels, 'cfh');
        addRelationship(archive, partName, {
          id,
          type: REL_HYPERLINK,
          target: expectedTarget,
          targetMode: 'External',
        });
        existingRels.push({
          id,
          type: REL_HYPERLINK,
          target: expectedTarget,
          part: undefined,
          element: '',
        });
        relTargetsById.set(id, expectedTarget);
        needsRNamespace = true;
        newEntry = `<hyperlink ref="${escapeAttribute(ref)}" r:id="${id}"${tooltipAttr}/>`;
      }
      if (!entriesByRef.has(ref)) orderedRefs.push(ref);
      entriesByRef.set(ref, newEntry);
      sheetChanged = true;
    }

    if (!sheetChanged) continue;
    const rebuilt = `<hyperlinks>${orderedRefs.map((ref) => entriesByRef.get(ref)!).join('')}</hyperlinks>`;
    if (existingBlock !== undefined) {
      xml = `${xml.slice(0, existingBlock.start)}${rebuilt}${xml.slice(existingBlock.end)}`;
    } else {
      xml = insertWorksheetChild(xml, 'hyperlinks', rebuilt);
    }
    if (needsRNamespace) xml = ensureRootNamespace(xml, 'r', NS_R);
    archive[partName] = strToU8(xml);
    patched = true;
  }
  return patched;
}

/** Collects the namespace declarations each worksheet root has to carry. */
export function sheetNamespacePlan(model: WorkbookModel): WorkbookSheetNamespaces {
  const plan: WorkbookSheetNamespaces = new Map();
  model.sheets.forEach((sheet, index) => {
    const namespaces = sheet.preservedSheetNamespaces;
    if (namespaces !== undefined && Object.keys(namespaces).length > 0) plan.set(index, namespaces);
  });
  return plan;
}

/** Collects the tab colour of every worksheet. */
export function tabColorPlan(model: WorkbookModel): WorkbookTabColors {
  const plan: WorkbookTabColors = new Map();
  model.sheets.forEach((sheet, index) => {
    plan.set(index, sheet.tabColor === undefined || sheet.tabColor === '' ? undefined : sheet.tabColor);
  });
  return plan;
}

/** States, on each worksheet root, the namespaces its kept content uses. */
export function applySheetNamespaces(
  archive: Record<string, Uint8Array>,
  plan: WorkbookSheetNamespaces,
  partPaths: readonly (string | undefined)[],
): boolean {
  let patched = false;
  for (const [sheetIndex, namespaces] of plan) {
    const partName = partPaths[sheetIndex];
    if (partName === undefined) continue;
    const part = archive[partName];
    if (part === undefined) continue;

    const xml = strFromU8(part);
    const root = findElement(xml, 'worksheet');
    if (root === undefined) continue;
    const missing = Object.entries(namespaces).filter(
      ([prefix]) => !root.attributes.includes(`xmlns:${prefix}=`),
    );
    if (missing.length === 0) continue;

    const declarations = missing.map(([prefix, uri]) => ` xmlns:${prefix}="${escapeAttribute(uri)}"`).join('');
    archive[partName] = strToU8(
      replaceElement(xml, root, `<worksheet${root.attributes}${declarations}>${root.body}</worksheet>`),
    );
    patched = true;
  }
  return patched;
}

/** Writes or updates the tab colour of each worksheet. */
export function applyTabColors(
  archive: Record<string, Uint8Array>,
  plan: WorkbookTabColors,
  partPaths: readonly (string | undefined)[],
): boolean {
  let patched = false;
  for (const [sheetIndex, color] of plan) {
    const partName = partPaths[sheetIndex];
    if (partName === undefined) continue;
    const part = archive[partName];
    if (part === undefined) continue;

    if (color === undefined) continue;

    const xml = strFromU8(part);
    const sheetPr = findElement(xml, 'sheetPr');
    const existing = sheetPr === undefined ? undefined : childElement(sheetPr.body, 'tabColor');
    const tabColor = `<tabColor rgb="${escapeAttribute(color)}"/>`;
    const stated = existing === undefined ? undefined : attributeOf(existing, 'rgb');
    if (stated !== undefined && stated.toUpperCase() === color.toUpperCase()) continue;

    let updated: string;
    if (sheetPr !== undefined) {
      const body = existing === undefined ? `${tabColor}${sheetPr.body}` : sheetPr.body.replace(existing, tabColor);
      updated = replaceElement(xml, sheetPr, `<sheetPr${sheetPr.attributes}>${body}</sheetPr>`);
    } else {
      const opening = new RegExp(`<${PREFIX}worksheet\\b[^>]*>`).exec(xml);
      if (opening === null) continue;
      const at = opening.index + opening[0].length;
      updated = `${xml.slice(0, at)}<sheetPr>${tabColor}</sheetPr>${xml.slice(at)}`;
    }
    if (updated === xml) continue;
    archive[partName] = strToU8(updated);
    patched = true;
  }
  return patched;
}

/** Collects the sheets whose page setup states `pageSetUpPr`. */
export function pageSetUpPrPlan(model: WorkbookModel): WorkbookPageSetUpPr {
  const plan: WorkbookPageSetUpPr = new Map();
  model.sheets.forEach((sheet, index) => {
    const setup = sheet.pageSetup;
    if (setup !== undefined && (setup.fitToPage !== undefined || setup.autoPageBreaks !== undefined)) plan.set(index, setup);
  });
  return plan;
}

/** Writes `pageSetUpPr` into the worksheets that state it. */
export function applyPageSetUpPr(
  archive: Record<string, Uint8Array>,
  plan: WorkbookPageSetUpPr,
  partPaths: readonly (string | undefined)[],
): boolean {
  let patched = false;
  for (const [sheetIndex, setup] of plan) {
    const partName = partPaths[sheetIndex];
    if (partName === undefined) continue;
    const part = archive[partName];
    if (part === undefined) continue;
    const xml = strFromU8(part);
    const updated = withPageSetUpPr(xml, setup);
    if (updated === xml) continue;
    archive[partName] = strToU8(updated);
    patched = true;
  }
  return patched;
}
