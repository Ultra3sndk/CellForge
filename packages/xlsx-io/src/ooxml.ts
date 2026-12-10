/**
 * Minimal OOXML surgery for what `xlsx-format` does not carry.
 *
 * Modular architecture:
 * - `archive.ts` — bounded ZIP decompression
 * - `library-repairs.ts` — pre-read workarounds for `xlsx-format` regex gaps
 * - `xml-text.ts` — shared XML scanners, part-size budget, linear attribute lookup
 * - `ooxml-shared.ts` — constants, sequences, low-level XML / part helpers
 * - `ooxml-styles.ts` — fonts, decorations, fills, borders, alignments, cell protection, theme palettes
 * - `ooxml-structure.ts` — columns, rows, outlines, row/column default styles, views, hyperlinks, tab colours
 * - `ooxml-preserved.ts` — preserved elements, parts, relationships, content types, dynamic arrays
 * - `ooxml-props.ts` — `docProps/core.xml` and `<calcPr>`
 * - this façade — orchestrates `mergeRawParts`, `patchWorkbookArchiveEntries`, `patchWorkbookArchive`
 */

import {
  cloneStyle,
  internStyle,
  resolveStyle,
  toCellKey,
  type DocumentPropsModel,
  type WorkbookModel,
} from '@cellforge/model';
import { strFromU8, zipSync } from 'fflate';

import { ArchiveLimitError, safeUnzip } from './archive.js';
import {
  applyPreserved,
  applyPreservedParts,
  applyRelationships,
  applyWorkbookParts,
  dynamicArrayCells,
  normalizeWorksheetOrder,
  readWorkbookNamespaces,
  relationshipsFrom,
  resolveRelationshipCollisions,
  type PreservedParts,
  type WorkbookParts,
  type WorkbookPreserved,
  type WorkbookRelationships,
} from './ooxml-preserved.js';
import { applyCoreProperties, forceFullCalculation, readCoreProperties } from './ooxml-props.js';
import {
  DROPPED_PARTS,
  FALSY_VALUES,
  MAX_DENSE_ROW_INDEX,
  NAMED_VIEW_ATTRIBUTES,
  PRESERVED_ELEMENTS,
  PRESERVED_WORKBOOK_ELEMENTS,
  RICH_RUN_OPENING,
  booleanAttributeOf,
  findTagEnd,
  isRegeneratedPart,
  readPartNamespaces,
  repeatsTabColor,
  richTextParts,
  serialFromIsoDate,
} from './ooxml-shared.js';
import {
  applyHyperlinks,
  applyPageSetUpPr,
  applySheetNamespaces,
  applyStructure,
  applyTabColors,
  type WorkbookHyperlinks,
  type WorkbookPageSetUpPr,
  type WorkbookSheetNamespaces,
  type WorkbookStructure,
  type WorkbookTabColors,
} from './ooxml-structure.js';
import {
  applyDecorations,
  applyPreservedStyles,
  applyStyleExtras,
  colorOfElement,
  readRawStyles,
  readThemePalette,
  type RawStyleParts,
  type WorkbookDecorations,
  type WorkbookPreservedStyles,
  type WorkbookStyleExtras,
} from './ooxml-styles.js';
import { relationshipsPartOf, sheetPartPaths } from './package-parts.js';
import { liftPageSetup, splitPageSetUpPr, type SheetPrFlags } from './page-setup.js';
import {
  assertXmlBudget,
  attributeOf,
  childElement,
  childElements,
  decodeText,
  directChildren,
  findElement,
} from './xml-text.js';

export { readableArchive } from './library-repairs.js';
export { WORKSHEET_SEQUENCE, sheetPartPaths } from './package-parts.js';
export { MAX_DENSE_ROW_INDEX } from './ooxml-shared.js';
export {
  decorationPlan,
  needsStyleExtras,
  preservedStylesPlan,
  readThemePalette,
  styleExtrasPlan,
  type FontDecorations,
  type SheetDecorations,
  type SheetStyleExtras,
  type StyleExtras,
  type WorkbookDecorations,
  type WorkbookPreservedStyles,
  type WorkbookStyleExtras,
} from './ooxml-styles.js';
export {
  hyperlinksPlan,
  pageSetUpPrPlan,
  sheetNamespacePlan,
  structurePlan,
  tabColorPlan,
  type ColumnOutline,
  type SheetStructure,
  type WorkbookHyperlinks,
  type WorkbookPageSetUpPr,
  type WorkbookSheetNamespaces,
  type WorkbookStructure,
  type WorkbookTabColors,
} from './ooxml-structure.js';
export {
  preservedPlan,
  relationshipsPlan,
  workbookPartsPlan,
  type PreservedParts,
  type RestoredRelationship,
  type SheetRelationships,
  type WorkbookParts,
  type WorkbookPreserved,
  type WorkbookRelationships,
} from './ooxml-preserved.js';

/** Edits {@link patchWorkbookArchive} can apply to a written archive. */
export interface ArchivePatches {
  /** Decorations to add, from {@link decorationPlan}. */
  decorations?: WorkbookDecorations;
  /** Pattern fills, borders, alignments, and cell protection to add, from {@link styleExtrasPlan}. */
  styleExtras?: WorkbookStyleExtras;
  /** Columns, grouping, default sizes, and default row/col styles to write, from {@link structurePlan}. */
  structure?: WorkbookStructure;
  /** Elements the model carries verbatim to restore, from {@link preservedPlan}. */
  preserved?: WorkbookPreserved;
  /** Cell hyperlinks from `CellModel.l` to ensure in `<hyperlinks>`. */
  hyperlinks?: WorkbookHyperlinks;
  /** Tab colours to write, from {@link tabColorPlan}. */
  tabColors?: WorkbookTabColors;
  /** Whether each sheet is fitted to pages (`pageSetUpPr`), from {@link pageSetUpPrPlan}. */
  pageSetUpPr?: WorkbookPageSetUpPr;
  /** Namespace declarations to state on the worksheet roots, from the model. */
  sheetNamespaces?: WorkbookSheetNamespaces;
  /** Style parts to restore, from {@link preservedStylesPlan}. */
  preservedStyles?: WorkbookPreservedStyles;
  /** Archive entries to copy back, from `WorkbookModel.preservedParts`. */
  preservedParts?: PreservedParts;
  /** Content types the source file declared, merged into the written ones. */
  preservedContentTypes?: string;
  /** Relationships to restore, from {@link relationshipsPlan}. */
  relationships?: WorkbookRelationships;
  /** `workbook.xml` elements and relationships to restore, from {@link workbookPartsPlan}. */
  workbookParts?: WorkbookParts;
  /** Document properties to write into `docProps/core.xml`. */
  coreProperties?: DocumentPropsModel;
  /** Ask readers to recompute every formula on open. */
  fullRecalculation?: boolean;
}

/** What a file holds and the model cannot carry. */
export interface RawArchiveFindings {
  /** A font sets something the model has no field for, such as `outline` or `shadow`. */
  fontAttributes: boolean;
  /** A colour names a theme slot or palette entry that cannot be resolved. */
  themeColors: boolean;
  /** A gradient fill has no usable stop, so it cannot be rewritten. */
  gradientFill: boolean;
  /** A row or column default format referenced an unresolvable style index. */
  defaultFormats: boolean;
  /** A cell's text is formatted in runs, which the model holds as plain text. */
  richText: boolean;
  /** Reserved: cell protection is now preserved in `CellStyleModel.protection`. */
  cellProtection: boolean;
  /** `xl/metadata.xml` declares metadata types other than `XLDAPR` (such as `XLRICHVALUE`). */
  richMetadata: boolean;
}

/**
 * Merges everything the raw parts of a file hold and the library let go.
 *
 * @param model Workbook being built from the file.
 * @param bytes Content the model was read from.
 * @param unzipped Optional already-decompressed archive to avoid re-unzipping.
 * @returns What the model cannot carry, for the report.
 */
export function mergeRawParts(
  model: WorkbookModel,
  bytes: Uint8Array,
  unzipped?: Readonly<Record<string, Uint8Array>>,
): RawArchiveFindings {
  const findings: RawArchiveFindings = {
    fontAttributes: false,
    themeColors: false,
    gradientFill: false,
    defaultFormats: false,
    richText: false,
    cellProtection: false,
    richMetadata: false,
  };

  let archive: Record<string, Uint8Array>;
  if (unzipped !== undefined) {
    archive = unzipped as Record<string, Uint8Array>;
  } else {
    try {
      archive = safeUnzip(bytes);
    } catch (error) {
      if (error instanceof ArchiveLimitError) throw error;
      return findings;
    }
  }

  const partPaths = sheetPartPaths(archive);
  const resolvedWorksheetParts = new Set<string>();
  for (const path of partPaths) {
    if (path !== undefined) {
      resolvedWorksheetParts.add(path);
      resolvedWorksheetParts.add(relationshipsPartOf(path));
    }
  }

  for (const [name, part] of Object.entries(archive)) {
    if (name === '[Content_Types].xml') {
      model.preservedContentTypes = strFromU8(part);
      continue;
    }
    if (isRegeneratedPart(name, resolvedWorksheetParts) || DROPPED_PARTS.has(name)) continue;
    model.preservedParts.set(name, part);
  }

  for (const name of richTextParts(archive)) {
    const richXml = strFromU8(archive[name]!);
    assertXmlBudget(richXml, name);
    if (RICH_RUN_OPENING.test(richXml)) findings.richText = true;
  }

  const workbookRootPart = archive['xl/workbook.xml'];
  if (workbookRootPart !== undefined) {
    const namespaces = readWorkbookNamespaces(strFromU8(workbookRootPart));
    if (Object.keys(namespaces).length > 0) model.preservedWorkbookNamespaces = namespaces;
  }

  const stylesPart = archive['xl/styles.xml'];
  const themePart = archive['xl/theme/theme1.xml'];
  const themePalette = themePart === undefined ? undefined : readThemePalette(strFromU8(themePart));
  if (themePalette !== undefined) model.themePalette = themePalette;
  const raw: RawStyleParts =
    stylesPart === undefined
      ? {
          decorationsByFont: [],
          xfs: [],
          fullStyles: [],
          fontAttributes: false,
          preservedStyles: new Map(),
          gradientFill: false,
          unresolvedColors: false,
        }
      : readRawStyles(strFromU8(stylesPart), themePalette);
  findings.fontAttributes = raw.fontAttributes;
  findings.gradientFill = raw.gradientFill;
  findings.themeColors = raw.unresolvedColors;
  for (const [name, fragments] of raw.preservedStyles) model.styles.preservedElements.set(name, fragments);

  const dynamicInfo = dynamicArrayCells(archive, partPaths);
  const dynamicArrays = dynamicInfo.marked;
  findings.richMetadata = dynamicInfo.richMetadata;
  const preservedElementSet = new Set<string>(PRESERVED_ELEMENTS);

  partPaths.forEach((partName, sheetIndex) => {
    const sheet = model.sheets[sheetIndex];
    if (sheet === undefined || partName === undefined) return;
    const part = archive[partName];
    if (part === undefined) return;
    const xml = strFromU8(part);
    assertXmlBudget(xml, partName);

    const sheetDataEl = findElement(xml, 'sheetData');
    const sheetDataBody = sheetDataEl?.body ?? '';
    const colsBody = findElement(xml, 'cols')?.body ?? '';

    for (const element of childElements(sheetDataBody, 'c')) {
      const openingEnd = findTagEnd(element, 1);
      if (openingEnd < 0) continue;
      const opening = element.slice(0, openingEnd + 1);
      const reference = attributeOf(opening, 'r');
      if (reference === undefined) continue;
      const key = reference.toUpperCase();

      if (attributeOf(opening, 't') === 'd') {
        const valueEl = findElement(element, 'v');
        if (valueEl !== undefined) {
          const serial = serialFromIsoDate(decodeText(valueEl.body), model.dateSystem);
          if (serial !== undefined) {
            const existing = sheet.cells.get(key);
            if (existing !== undefined) {
              existing.t = 'd';
              existing.v = serial;
            } else {
              sheet.cells.set(key, { t: 'd', v: serial });
            }
          }
        }
      }

      const styleIndex = attributeOf(opening, 's');
      if (styleIndex === undefined) continue;
      const xf = raw.xfs[Number(styleIndex)];
      if (xf === undefined) continue;
      const hasExtras =
        xf.fill !== undefined ||
        xf.border !== undefined ||
        xf.alignment !== undefined ||
        xf.protection !== undefined;
      if (xf.decorations === undefined && !hasExtras) continue;

      let cell = sheet.cells.get(key);
      if (cell === undefined) {
        cell = { t: 'z' };
        sheet.cells.set(key, cell);
      }

      const merged = cloneStyle(resolveStyle(model, cell.s));
      if (xf.decorations !== undefined) {
        merged.font = { ...merged.font };
        if (xf.decorations.italic === true) merged.font.italic = true;
        if (xf.decorations.underline === true) merged.font.underline = true;
        if (xf.decorations.strike === true) merged.font.strike = true;
        if (xf.decorations.underlineStyle !== undefined) merged.font.underlineStyle = xf.decorations.underlineStyle;
        if (xf.decorations.vertAlign !== undefined) merged.font.vertAlign = xf.decorations.vertAlign;
        if (xf.decorations.colorTheme !== undefined) merged.font.colorTheme = { ...xf.decorations.colorTheme };
        if (xf.decorations.color !== undefined) merged.font.color = xf.decorations.color;
      }
      if (xf.fill !== undefined) merged.fill = { ...xf.fill };
      if (xf.border !== undefined) merged.border = { ...merged.border, ...xf.border };
      if (xf.alignment !== undefined) merged.alignment = { ...merged.alignment, ...xf.alignment };
      if (xf.protection !== undefined) merged.protection = { ...xf.protection };
      cell.s = internStyle(model.styles, merged);
    }

    const rowElements = childElements(sheetDataBody, 'row');
    const colElements = childElements(colsBody, 'col');

    // Grouping, default row styles, and high-index row heights/visibility.
    for (const row of rowElements) {
      const reference = attributeOf(row, 'r');
      if (reference === undefined) continue;
      const index = Number(reference) - 1;
      if (!Number.isInteger(index) || index < 0 || index > 1_048_575) continue;
      const level = Number(attributeOf(row, 'outlineLevel') ?? '0');
      if (level > 0) sheet.rowLevels.set(index, level);
      const rowStyleAttr = attributeOf(row, 's');
      if (rowStyleAttr !== undefined && booleanAttributeOf(row, 'customFormat') !== false) {
        const xfIndex = Number(rowStyleAttr);
        if (Number.isInteger(xfIndex) && xfIndex > 0) {
          const full = raw.fullStyles[xfIndex];
          if (full === undefined) {
            findings.defaultFormats = true;
          } else if (Object.keys(full).length > 0) {
            if (sheet.rowStyles === undefined) sheet.rowStyles = new Map();
            sheet.rowStyles.set(index, internStyle(model.styles, full));
          }
        }
      }
      if (index >= MAX_DENSE_ROW_INDEX) {
        const ht = Number(attributeOf(row, 'ht'));
        if (Number.isFinite(ht) && ht > 0 && !sheet.rowHeights.has(index)) {
          sheet.rowHeights.set(index, ht);
        }
        if (booleanAttributeOf(row, 'hidden') === true) {
          sheet.hiddenRows.add(index);
        }
      }
    }
    for (const column of colElements) {
      const min = Number(attributeOf(column, 'min') ?? '0');
      const max = Math.min(16_384, Number(attributeOf(column, 'max') ?? '0'));
      const level = Number(attributeOf(column, 'outlineLevel') ?? '0');
      if (level > 0) {
        for (let index = Math.max(0, min - 1); index < max; index += 1) sheet.colLevels.set(index, level);
      }
      const colStyleAttr = attributeOf(column, 'style');
      if (colStyleAttr !== undefined) {
        const xfIndex = Number(colStyleAttr);
        if (Number.isInteger(xfIndex) && xfIndex > 0) {
          const full = raw.fullStyles[xfIndex];
          if (full === undefined) {
            findings.defaultFormats = true;
          } else if (Object.keys(full).length > 0) {
            const interned = internStyle(model.styles, full);
            if (sheet.colStyles === undefined) sheet.colStyles = new Map();
            for (let index = Math.max(0, min - 1); index < max; index += 1) {
              sheet.colStyles.set(index, interned);
            }
          }
        }
      }
    }

    const namespaces = readPartNamespaces(xml);
    if (Object.keys(namespaces).length > 0) sheet.preservedSheetNamespaces = namespaces;

    const sheetPr = findElement(xml, 'sheetPr');
    const tabColor = sheetPr === undefined ? undefined : colorOfElement(childElement(sheetPr.body, 'tabColor'));
    if (tabColor !== undefined) sheet.tabColor = tabColor;

    let sheetPrFlags: SheetPrFlags = {};
    for (const child of directChildren(xml)) {
      if (!preservedElementSet.has(child.name)) continue;
      const original = xml.slice(child.start, child.end);
      let fragment: string | undefined = original;
      if (child.name === 'sheetPr') {
        const split = splitPageSetUpPr(original);
        fragment = split.fragment;
        sheetPrFlags = { ...sheetPrFlags, ...split.flags };
      }
      if (fragment === undefined || repeatsTabColor(fragment, child.name, sheet.tabColor)) continue;
      const fragments = sheet.preservedElements.get(child.name);
      if (fragments === undefined) sheet.preservedElements.set(child.name, [fragment]);
      else fragments.push(fragment);
    }
    liftPageSetup(sheet, sheetPrFlags);

    const marked = dynamicArrays.get(partName);
    if (marked !== undefined) {
      for (const ref of marked) {
        const cell = sheet.cells.get(ref);
        if (cell !== undefined) cell.D = true;
      }
    }

    const format = findElement(xml, 'sheetFormatPr');
    if (format !== undefined) {
      const baseColWidth = Number(attributeOf(format.attributes, 'baseColWidth'));
      if (Number.isFinite(baseColWidth) && baseColWidth > 0) sheet.baseColWidth = baseColWidth;
      const zeroHeight = booleanAttributeOf(format.attributes, 'zeroHeight');
      if (zeroHeight !== undefined) sheet.zeroHeight = zeroHeight;
      const customHeight = booleanAttributeOf(format.attributes, 'customHeight');
      if (customHeight !== undefined) sheet.customHeight = customHeight;
      const thickTop = booleanAttributeOf(format.attributes, 'thickTop');
      if (thickTop !== undefined) sheet.thickTop = thickTop;
      const thickBottom = booleanAttributeOf(format.attributes, 'thickBottom');
      if (thickBottom !== undefined) sheet.thickBottom = thickBottom;
      const defaultColWidth = attributeOf(format.attributes, 'defaultColWidth');
      const defaultRowHeight = attributeOf(format.attributes, 'defaultRowHeight');
      if (defaultColWidth !== undefined && Number.isFinite(Number(defaultColWidth))) {
        sheet.defaultColWidth = Number(defaultColWidth);
      }
      if (defaultRowHeight !== undefined && Number.isFinite(Number(defaultRowHeight))) {
        sheet.defaultRowHeight = Number(defaultRowHeight);
      }
    }

    const views = findElement(xml, 'sheetViews');
    const view = views === undefined ? undefined : childElement(views.body, 'sheetView');
    if (view !== undefined) {
      const gridLines = attributeOf(view, 'showGridLines');
      if (gridLines !== undefined) sheet.showGridLines = !FALSY_VALUES.has(gridLines.toLowerCase());
      const zoom = Number(attributeOf(view, 'zoomScale'));
      if (Number.isFinite(zoom) && zoom > 0) sheet.zoomScale = zoom;
      const rightToLeft = attributeOf(view, 'rightToLeft');
      if (rightToLeft !== undefined) sheet.rightToLeft = !FALSY_VALUES.has(rightToLeft.toLowerCase());

      const showZeros = booleanAttributeOf(view, 'showZeros');
      if (showZeros !== undefined) sheet.showZeros = showZeros;
      const showFormulas = booleanAttributeOf(view, 'showFormulas');
      if (showFormulas !== undefined) sheet.showFormulas = showFormulas;
      const showRowColHeaders = booleanAttributeOf(view, 'showRowColHeaders');
      if (showRowColHeaders !== undefined) sheet.showRowColHeaders = showRowColHeaders;
      const zoomScaleNormal = Number(attributeOf(view, 'zoomScaleNormal'));
      if (Number.isFinite(zoomScaleNormal) && zoomScaleNormal > 0) sheet.zoomScaleNormal = zoomScaleNormal;
      const viewMode = attributeOf(view, 'view');
      if (viewMode === 'normal' || viewMode === 'pageBreakPreview' || viewMode === 'pageLayout') {
        sheet.viewMode = viewMode;
      }

      const pane = childElement(view, 'pane');
      const paneState = pane === undefined ? undefined : attributeOf(pane, 'state');
      if (pane !== undefined && paneState === 'split') {
        const xSplit = Number(attributeOf(pane, 'xSplit'));
        const ySplit = Number(attributeOf(pane, 'ySplit'));
        const topLeftCell = attributeOf(pane, 'topLeftCell');
        const activePane = attributeOf(pane, 'activePane');
        sheet.splitPanes = {
          ...(Number.isFinite(xSplit) && xSplit > 0 ? { x: xSplit } : {}),
          ...(Number.isFinite(ySplit) && ySplit > 0 ? { y: ySplit } : {}),
          ...(topLeftCell === undefined ? {} : { topLeftCell: decodeText(topLeftCell) }),
          ...(activePane === undefined ? {} : { activePane: decodeText(activePane) }),
        };
      } else if (pane !== undefined && (paneState === 'frozen' || paneState === 'frozenSplit')) {
        const rawX = Number(attributeOf(pane, 'xSplit'));
        const rawY = Number(attributeOf(pane, 'ySplit'));
        const frozenCols = Number.isFinite(rawX) && rawX > 0 ? Math.trunc(rawX) : 0;
        const frozenRows = Number.isFinite(rawY) && rawY > 0 ? Math.trunc(rawY) : 0;
        if (frozenCols > 0 || frozenRows > 0) {
          const topLeftCellAttr = attributeOf(pane, 'topLeftCell');
          const topLeftCell = topLeftCellAttr === undefined ? undefined : decodeText(topLeftCellAttr).toUpperCase();
          const activePaneAttr = attributeOf(pane, 'activePane');
          const activePane = activePaneAttr === undefined ? undefined : decodeText(activePaneAttr);
          const defaultTopLeft = toCellKey({ row: frozenRows, col: frozenCols });
          const defaultActivePane =
            frozenCols > 0 && frozenRows > 0
              ? 'bottomRight'
              : frozenCols > 0
                ? 'topRight'
                : 'bottomLeft';
          const needsExtra =
            paneState === 'frozenSplit' ||
            (topLeftCell !== undefined && topLeftCell !== defaultTopLeft) ||
            (activePane !== undefined && activePane !== defaultActivePane);
          sheet.panes = {
            frozenRows,
            frozenCols,
            ...(needsExtra && topLeftCell !== undefined ? { topLeftCell } : {}),
            ...(needsExtra && activePane !== undefined ? { activePane } : {}),
            ...(paneState === 'frozenSplit' ? { state: 'frozenSplit' as const } : {}),
          };
        }
      }

      const selections = childElements(view, 'selection')
        .map((element) => {
          const paneAttr = attributeOf(element, 'pane');
          const activeCellAttr = attributeOf(element, 'activeCell');
          const sqrefAttr = attributeOf(element, 'sqref');
          return {
            ...(paneAttr === undefined ? {} : { pane: decodeText(paneAttr) }),
            ...(activeCellAttr === undefined ? {} : { activeCell: decodeText(activeCellAttr) }),
            ...(sqrefAttr === undefined ? {} : { sqref: decodeText(sqrefAttr) }),
          };
        })
        .filter((selection) => selection.activeCell !== undefined || selection.sqref !== undefined);
      if (selections.length > 0) sheet.selections = selections;

      const openingEnd = findTagEnd(view, 1);
      const opening = openingEnd < 0 ? view : view.slice(0, openingEnd + 1);
      const preserved = new Map<string, string>();
      for (const match of opening.matchAll(/([\w:.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) {
        const name = match[1];
        const value = match[2] ?? match[3];
        if (name === undefined || value === undefined) continue;
        if (NAMED_VIEW_ATTRIBUTES.has(name)) continue;
        preserved.set(name, decodeText(value));
      }
      if (preserved.size > 0) sheet.preservedViewAttributes = preserved;
    }

    const relsPart = archive[relationshipsPartOf(partName)];
    if (relsPart !== undefined) {
      const entries = relationshipsFrom(strFromU8(relsPart), partName);
      if (entries.length > 0) sheet.preservedRelationships = entries;
    }
  });

  const workbookPart = archive['xl/workbook.xml'];
  if (workbookPart !== undefined) {
    const xml = strFromU8(workbookPart);
    assertXmlBudget(xml, 'xl/workbook.xml');
    const preservedWbSet = new Set<string>(PRESERVED_WORKBOOK_ELEMENTS);
    for (const child of directChildren(xml)) {
      if (!preservedWbSet.has(child.name)) continue;
      const fragment = xml.slice(child.start, child.end);
      const list = model.preservedWorkbookElements.get(child.name);
      if (list === undefined) model.preservedWorkbookElements.set(child.name, [fragment]);
      else list.push(fragment);
    }
    const views = findElement(xml, 'bookViews');
    const view = views === undefined ? undefined : childElement(views.body, 'workbookView');
    const activeTab = view === undefined ? undefined : attributeOf(view, 'activeTab');
    if (activeTab !== undefined && Number.isFinite(Number(activeTab))) {
      const maxIndex = Math.max(0, model.sheets.length - 1);
      model.activeSheet = Math.max(0, Math.min(maxIndex, Math.trunc(Number(activeTab))));
    }
  }
  const coreProperties = archive['docProps/core.xml'];
  if (coreProperties !== undefined) readCoreProperties(model, strFromU8(coreProperties));

  const workbookRels = archive['xl/_rels/workbook.xml.rels'];
  if (workbookRels !== undefined) {
    const entries = relationshipsFrom(strFromU8(workbookRels), 'xl/workbook.xml');
    if (entries.length > 0) model.preservedWorkbookRelationships = entries;
  }

  return findings;
}

function hasAnyPatch(patches: ArchivePatches): boolean {
  const hasCoreProps =
    patches.coreProperties !== undefined &&
    Object.values(patches.coreProperties).some((value) => value !== undefined && value !== '');
  return (
    (patches.decorations !== undefined && patches.decorations.size > 0) ||
    (patches.styleExtras !== undefined && patches.styleExtras.size > 0) ||
    (patches.structure !== undefined && patches.structure.size > 0) ||
    (patches.preserved !== undefined && patches.preserved.size > 0) ||
    (patches.hyperlinks !== undefined && patches.hyperlinks.size > 0) ||
    (patches.tabColors !== undefined && patches.tabColors.size > 0) ||
    (patches.pageSetUpPr !== undefined && patches.pageSetUpPr.size > 0) ||
    (patches.preservedStyles !== undefined && patches.preservedStyles.size > 0) ||
    (patches.preservedParts !== undefined && patches.preservedParts.size > 0) ||
    patches.preservedContentTypes !== undefined ||
    (patches.sheetNamespaces !== undefined && patches.sheetNamespaces.size > 0) ||
    (patches.relationships !== undefined && patches.relationships.size > 0) ||
    patches.workbookParts !== undefined ||
    hasCoreProps ||
    patches.fullRecalculation === true
  );
}

/** Applies hybrid OOXML patches directly to an already-decompressed archive map. */
export function patchWorkbookArchiveEntries(
  archive: Record<string, Uint8Array>,
  patches: ArchivePatches,
): boolean {
  if (!hasAnyPatch(patches)) return false;

  const partPaths = sheetPartPaths(archive);
  const resolvedWorksheetParts = new Set<string>();
  for (const path of partPaths) {
    if (path !== undefined) {
      resolvedWorksheetParts.add(path);
      resolvedWorksheetParts.add(relationshipsPartOf(path));
    }
  }

  const rawRelationships = patches.relationships ?? new Map();
  const relationships: WorkbookRelationships = new Map();
  for (const [sheetIndex, planned] of rawRelationships) {
    const partName = partPaths[sheetIndex];
    relationships.set(
      sheetIndex,
      partName === undefined ? planned : resolveRelationshipCollisions(archive, partName, planned, 'cfp'),
    );
  }

  let changed = false;
  if (patches.decorations !== undefined && patches.decorations.size > 0) {
    changed = applyDecorations(archive, patches.decorations, partPaths) || changed;
  }
  if (patches.styleExtras !== undefined && patches.styleExtras.size > 0) {
    changed = applyStyleExtras(archive, patches.styleExtras, partPaths) || changed;
  }
  if (patches.structure !== undefined && patches.structure.size > 0) {
    changed = applyStructure(archive, patches.structure, partPaths) || changed;
  }
  changed = normalizeWorksheetOrder(archive, partPaths) || changed;

  if (patches.preserved !== undefined && patches.preserved.size > 0) {
    changed = applyPreserved(archive, patches.preserved, partPaths, relationships) || changed;
  }
  if (relationships.size > 0) {
    changed = applyRelationships(archive, relationships, partPaths) || changed;
  }
  if (patches.hyperlinks !== undefined && patches.hyperlinks.size > 0) {
    changed = applyHyperlinks(archive, patches.hyperlinks, partPaths) || changed;
  }
  if (patches.tabColors !== undefined && patches.tabColors.size > 0) {
    changed = applyTabColors(archive, patches.tabColors, partPaths) || changed;
  }
  if (patches.pageSetUpPr !== undefined && patches.pageSetUpPr.size > 0) {
    changed = applyPageSetUpPr(archive, patches.pageSetUpPr, partPaths) || changed;
  }
  if (patches.sheetNamespaces !== undefined && patches.sheetNamespaces.size > 0) {
    changed = applySheetNamespaces(archive, patches.sheetNamespaces, partPaths) || changed;
  }
  if (patches.preservedStyles !== undefined && patches.preservedStyles.size > 0) {
    changed = applyPreservedStyles(archive, patches.preservedStyles) || changed;
  }
  if (
    (patches.preservedParts !== undefined && patches.preservedParts.size > 0) ||
    patches.preservedContentTypes !== undefined
  ) {
    changed =
      applyPreservedParts(
        archive,
        patches.preservedParts ?? new Map(),
        patches.preservedContentTypes,
        resolvedWorksheetParts,
      ) || changed;
  }
  if (applyCoreProperties(archive, patches.coreProperties)) changed = true;
  if (patches.fullRecalculation === true) changed = forceFullCalculation(archive) || changed;
  if (patches.workbookParts !== undefined) {
    changed = applyWorkbookParts(archive, patches.workbookParts) || changed;
  }

  return changed;
}

/** Edits a written archive in place. */
export function patchWorkbookArchive(bytes: Uint8Array, patches: ArchivePatches): Uint8Array | undefined {
  if (!hasAnyPatch(patches)) return undefined;

  let archive: Record<string, Uint8Array>;
  try {
    archive = safeUnzip(bytes);
  } catch (error) {
    if (error instanceof ArchiveLimitError) throw error;
    return undefined;
  }

  if (!patchWorkbookArchiveEntries(archive, patches)) return undefined;

  return zipSync(archive, { level: 6 });
}
