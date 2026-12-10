/**
 * Comparing two workbook models.
 *
 * The corpus harness asks one question: after a load and a save, has anything
 * the file held been lost? Answering it needs a comparison that is strict where
 * the format is exact and tolerant where it is not — a float serialized as text
 * comes back with the same digits, but a comparison that insisted on bit
 * equality would report differences that do not exist.
 *
 * Two rules shape what counts as a difference here:
 *
 * - **Styles are compared resolved, not indexed.** Interning may hand a cell a
 *   different format index in a rewritten file; what matters is the format the
 *   cell ends up with.
 * - **A difference is a difference.** This module reports everything it finds and
 *   judges nothing; deciding whether a difference was predicted by the
 *   compatibility report is the caller's job, and keeping the two apart is what
 *   makes "nothing was lost in silence" a testable claim.
 */

import {
  DEFAULT_COMMENT_SIZE,
  normalizeRange,
  resolveStyle,
  styleKey,
  toCellKey,
  type CellModel,
  type CellStyleModel,
  type SheetModel,
  type WorkbookModel,
} from '@cellforge/model';

/** One way two models differ. */
export interface Difference {
  /** Where it is: `sheet`, `sheet!A1`, or `sheet (merges)`. */
  where: string;
  /** What differs, in one line. */
  detail: string;
}

/** Relative tolerance on floats, the one the roadmap commits to. */
const FLOAT_TOLERANCE = 1e-9;

/**
 * Properties whose value is the format's own default.
 *
 * A file always names the font it uses and the colour of its text, and a model
 * that states neither means exactly that: the default. Comparing the two
 * literally reports a difference on every cell of every workbook — which is how
 * a comparison stops being read, and the blanket "any style difference" excuse
 * that used to hide those also hid a style that was genuinely lost.
 */
const DEFAULT_FONT_NAME = 'Calibri';
const DEFAULT_FONT_SIZE = 11;
const DEFAULT_TEXT_COLOR = 'FF000000';
const DEFAULT_NUMBER_FORMAT = 'General';

/**
 * Removes what a file states without changing anything.
 *
 * @param style Resolved style of a cell.
 * @returns The same style, without the properties that are the format's default.
 */
function withoutDefaults(style: CellStyleModel): CellStyleModel {
  const copy: CellStyleModel = { ...style };
  // An object that states nothing says the same as no object at all: a style
  // record can hold an empty `<alignment/>` or an empty `<border/>`, and what the
  // cell displays does not depend on whether it was written.
  for (const key of ['font', 'fill', 'border', 'alignment', 'protection'] as const) {
    const nested = copy[key];
    if (nested !== undefined && Object.values(nested).every((value) => value === undefined)) delete copy[key];
  }
  if (copy.font !== undefined) {
    const font = { ...copy.font };
    if (font.name === DEFAULT_FONT_NAME) delete font.name;
    if (font.size === DEFAULT_FONT_SIZE) delete font.size;
    if (font.color === DEFAULT_TEXT_COLOR) delete font.color;
    if (Object.keys(font).length === 0) delete copy.font;
    else copy.font = font;
  }
  // The number format is compared on the cell rather than inside the style: a
  // `z` on the cell and a `numFmt` on the format it uses describe one display.
  delete copy.numFmt;
  return copy;
}

/**
 * Reads the number format a cell ends up with.
 *
 * The model keeps whichever of the two places the file stated it in, so reading
 * both and treating the format's own default as no statement is what makes the
 * comparison speak about the display rather than about where it was written.
 *
 * @param model Workbook the cell belongs to.
 * @param cell Cell to read.
 * @returns The format text, or `undefined` for the format's default.
 */
function numberFormatOf(model: WorkbookModel, cell: CellModel): string | undefined {
  const format = cell.z ?? resolveStyle(model, cell.s).numFmt;
  return format === undefined || format === DEFAULT_NUMBER_FORMAT ? undefined : format;
}

/**
 * Reports whether two values are the same number.
 *
 * @param left First value.
 * @param right Second value.
 * @returns `true` when they agree within the tolerance.
 */
function sameNumber(left: number, right: number): boolean {
  if (left === right) return true;
  if (!Number.isFinite(left) || !Number.isFinite(right)) return false;
  return Math.abs(left - right) <= FLOAT_TOLERANCE * Math.max(1, Math.abs(left), Math.abs(right));
}

/**
 * Renders a cell value for a difference message.
 *
 * @param value Value to render.
 * @returns A short, quoted form.
 */
function describe(value: unknown): string {
  if (value === undefined) return 'absent';
  if (typeof value === 'string') return JSON.stringify(value);
  return String(value);
}

/**
 * Compares one cell.
 *
 * @param where Location label.
 * @param left First cell.
 * @param right Second cell.
 * @param leftModel Model owning the first cell, for style resolution.
 * @param rightModel Model owning the second.
 * @param into Differences collected so far.
 */
function compareCell(
  where: string,
  left: CellModel | undefined,
  right: CellModel | undefined,
  leftModel: WorkbookModel,
  rightModel: WorkbookModel,
  into: Difference[],
): void {
  if (left === undefined || right === undefined) {
    into.push({ where, detail: `cell ${left === undefined ? 'absent on the left' : 'absent on the right'}` });
    return;
  }
  if (left.t !== right.t) into.push({ where, detail: `type ${left.t} became ${right.t}` });

  if (typeof left.v === 'number' && typeof right.v === 'number') {
    if (!sameNumber(left.v, right.v)) into.push({ where, detail: `value ${left.v} became ${right.v}` });
  } else if (left.v !== right.v) {
    into.push({ where, detail: `value ${describe(left.v)} became ${describe(right.v)}` });
  }

  if (left.f !== right.f) into.push({ where, detail: `formula ${describe(left.f)} became ${describe(right.f)}` });
  if (left.F !== right.F) into.push({ where, detail: `array range ${describe(left.F)} became ${describe(right.F)}` });
  if (left.D !== right.D) into.push({ where, detail: `dynamic flag ${describe(left.D)} became ${describe(right.D)}` });
  const leftFormat = numberFormatOf(leftModel, left);
  const rightFormat = numberFormatOf(rightModel, right);
  if (leftFormat !== rightFormat) {
    into.push({ where, detail: `number format ${describe(leftFormat)} became ${describe(rightFormat)}` });
  }
  if (left.l?.target !== right.l?.target || left.l?.tooltip !== right.l?.tooltip) {
    into.push({
      where,
      detail: `hyperlink ${describe(left.l?.target)}${left.l?.tooltip === undefined ? '' : ` (${describe(left.l.tooltip)})`} became ${describe(right.l?.target)}${right.l?.tooltip === undefined ? '' : ` (${describe(right.l.tooltip)})`}`,
    });
  }

  const leftStyle = styleKey(withoutDefaults(resolveStyle(leftModel, left.s)));
  const rightStyle = styleKey(withoutDefaults(resolveStyle(rightModel, right.s)));
  if (leftStyle !== rightStyle) into.push({ where, detail: `style ${leftStyle} became ${rightStyle}` });
  if (JSON.stringify(left.richText ?? null) !== JSON.stringify(right.richText ?? null)) {
    into.push({ where, detail: 'richText runs differ' });
  }
}

/**
 * Compares the sheet-level structure of one worksheet.
 *
 * @param left First worksheet.
 * @param right Second worksheet.
 * @param into Differences collected so far.
 */
/** Sheet settings no view shown by this application has a control for. */
const UNCONTROLLED_SETTINGS = [
  'showZeros',
  'showFormulas',
  'showRowColHeaders',
  'viewMode',
  'zoomScaleNormal',
  'zeroHeight',
  'baseColWidth',
  'customHeight',
  'thickTop',
  'thickBottom',
] as const satisfies readonly (keyof SheetModel)[];

function compareStructure(
  left: SheetModel,
  right: SheetModel,
  leftModel: WorkbookModel,
  rightModel: WorkbookModel,
  into: Difference[],
): void {
  const where = (label: string): string => `${left.name} (${label})`;

  if (left.name !== right.name) into.push({ where: 'sheet', detail: `name ${left.name} became ${right.name}` });
  if (left.visibility !== right.visibility) {
    into.push({ where: where('visibility'), detail: `${left.visibility} became ${right.visibility}` });
  }
  if (left.defaultColWidth !== right.defaultColWidth) {
    into.push({
      where: where('defaultColWidth'),
      detail: `${left.defaultColWidth} became ${right.defaultColWidth}`,
    });
  }
  if (left.defaultRowHeight !== right.defaultRowHeight) {
    into.push({
      where: where('defaultRowHeight'),
      detail: `${left.defaultRowHeight} became ${right.defaultRowHeight}`,
    });
  }
  if (left.showGridLines !== right.showGridLines) {
    into.push({
      where: where('showGridLines'),
      detail: `${describe(left.showGridLines)} became ${describe(right.showGridLines)}`,
    });
  }
  if (left.zoomScale !== right.zoomScale) {
    into.push({ where: where('zoomScale'), detail: `${describe(left.zoomScale)} became ${describe(right.zoomScale)}` });
  }
  if (left.rightToLeft !== right.rightToLeft) {
    into.push({
      where: where('rightToLeft'),
      detail: `${describe(left.rightToLeft)} became ${describe(right.rightToLeft)}`,
    });
  }
  const splitPanes = (sheet: SheetModel): string => JSON.stringify(sheet.splitPanes ?? null);
  if (splitPanes(left) !== splitPanes(right)) {
    into.push({ where: where('splitPanes'), detail: `${splitPanes(left)} became ${splitPanes(right)}` });
  }
  const selections = (sheet: SheetModel): string => JSON.stringify(sheet.selections ?? []);
  if (selections(left) !== selections(right)) {
    into.push({ where: where('selections'), detail: `${selections(left)} became ${selections(right)}` });
  }
  const viewAttributes = (sheet: SheetModel): string =>
    JSON.stringify([...(sheet.preservedViewAttributes ?? [])].sort(([left], [right]) => left.localeCompare(right)));
  if (viewAttributes(left) !== viewAttributes(right)) {
    into.push({ where: where('preservedViewAttributes'), detail: `${viewAttributes(left)} became ${viewAttributes(right)}` });
  }
  // The settings the interface has no control for are the easiest to lose without
  // anyone noticing, which is exactly why they are compared like the rest.
  for (const key of UNCONTROLLED_SETTINGS) {
    if (left[key] !== right[key]) {
      into.push({ where: where(key), detail: `${describe(left[key])} became ${describe(right[key])}` });
    }
  }

  const merges = (sheet: SheetModel): string[] =>
    sheet.merges
      .map((merge) => {
        const normalized = normalizeRange(merge);
        return `${toCellKey(normalized.start)}:${toCellKey(normalized.end)}`;
      })
      .sort();
  if (JSON.stringify(merges(left)) !== JSON.stringify(merges(right))) {
    into.push({ where: where('merges'), detail: `${merges(left).join(',')} became ${merges(right).join(',')}` });
  }

  if (JSON.stringify(left.panes) !== JSON.stringify(right.panes)) {
    into.push({ where: where('panes'), detail: `${JSON.stringify(left.panes)} became ${JSON.stringify(right.panes)}` });
  }

  const maps = (label: string, first: Map<number, number>, second: Map<number, number>): void => {
    if (JSON.stringify([...first].sort()) !== JSON.stringify([...second].sort())) {
      into.push({ where: where(label), detail: `${JSON.stringify([...first].sort())} became ${JSON.stringify([...second].sort())}` });
    }
  };
  const sets = (label: string, first: Set<number>, second: Set<number>): void => {
    if (JSON.stringify([...first].sort()) !== JSON.stringify([...second].sort())) {
      into.push({ where: where(label), detail: `${[...first].sort().join(',')} became ${[...second].sort().join(',')}` });
    }
  };
  maps('colWidths', left.colWidths, right.colWidths);
  maps('rowHeights', left.rowHeights, right.rowHeights);
  maps('rowLevels', left.rowLevels, right.rowLevels);
  maps('colLevels', left.colLevels, right.colLevels);
  const styleMapKey = (model: WorkbookModel, map: Map<number, number> | undefined): string =>
    JSON.stringify(
      [...(map ?? [])]
        .sort(([a], [b]) => a - b)
        .map(([index, styleIndex]) => [index, styleKey(withoutDefaults(resolveStyle(model, styleIndex)))]),
    );
  if (styleMapKey(leftModel, left.colStyles) !== styleMapKey(rightModel, right.colStyles)) {
    into.push({
      where: where('colStyles'),
      detail: `${styleMapKey(leftModel, left.colStyles)} became ${styleMapKey(rightModel, right.colStyles)}`,
    });
  }
  if (styleMapKey(leftModel, left.rowStyles) !== styleMapKey(rightModel, right.rowStyles)) {
    into.push({
      where: where('rowStyles'),
      detail: `${styleMapKey(leftModel, left.rowStyles)} became ${styleMapKey(rightModel, right.rowStyles)}`,
    });
  }
  sets('hiddenCols', left.hiddenCols, right.hiddenCols);
  sets('hiddenRows', left.hiddenRows, right.hiddenRows);

  const filter = (sheet: SheetModel): string =>
    sheet.autoFilter === undefined ? 'absent' : JSON.stringify(normalizeRange(sheet.autoFilter));
  if (filter(left) !== filter(right)) into.push({ where: where('autoFilter'), detail: `${filter(left)} became ${filter(right)}` });

  if (left.tabColor !== right.tabColor) {
    into.push({ where: where('tabColor'), detail: `${describe(left.tabColor)} became ${describe(right.tabColor)}` });
  }

  // How the sheet prints, compared by meaning: keys in a fixed order, so a file that
  // states the same attributes in another order is not reported as a change.
  // A relationship id (`r:id` of the printer settings) is renumbered by the writer: its
  // presence is compared, not its spelling — the relationship itself is compared elsewhere.
  const stable = (value: unknown): string =>
    JSON.stringify(value, (key, entry: unknown) => {
      if (key === 'r:id') return '<relationship>';
      return entry !== null && typeof entry === 'object' && !Array.isArray(entry)
        ? Object.fromEntries(Object.entries(entry).sort(([a], [b]) => a.localeCompare(b)))
        : entry;
    });
  if (stable(left.pageSetup) !== stable(right.pageSetup)) {
    into.push({ where: where('pageSetup'), detail: `${stable(left.pageSetup)} became ${stable(right.pageSetup)}` });
  }

  const chartsOf = (sheet: SheetModel): string =>
    JSON.stringify(
      (sheet.charts ?? []).map((chart) => ({
        type: chart.type,
        grouping: chart.grouping,
        showDataLabels: chart.showDataLabels,
        trendline: chart.trendline,
        comboSecondaryType: chart.comboSecondaryType,
        xAxisTitle: chart.xAxisTitle,
        yAxisTitle: chart.yAxisTitle,
        yAxisMin: chart.yAxisMin,
        yAxisMax: chart.yAxisMax,
        yAxisLog: chart.yAxisLog,
        title: chart.title,
        showLegend: chart.showLegend,
        legendPosition: chart.legendPosition,
        editable: chart.editable,
        series: chart.series,
        view3D: chart.view3D,
        radarFilled: chart.radarFilled,
        anchor: chart.anchor,
        rawXml: chart.rawXml,
      })),
    );
  if (chartsOf(left) !== chartsOf(right)) {
    into.push({ where: where('charts'), detail: `${chartsOf(left)} became ${chartsOf(right)}` });
  }

  const pivotsOf = (sheet: SheetModel): string =>
    JSON.stringify(
      (sheet.pivots ?? []).map((pivot) => ({
        name: pivot.name,
        cacheId: pivot.cacheId,
        sourceRef: pivot.sourceRef,
        location: pivot.location,
        rowFields: pivot.rowFields,
        colFields: pivot.colFields,
        pageFields: pivot.pageFields,
        dataFields: pivot.dataFields,
        pageFilterValues: pivot.pageFilterValues,
        rowGrouping: pivot.rowGrouping,
        calculatedFields: pivot.calculatedFields,
        editable: pivot.editable,
        rawXml: pivot.rawXml,
        rawCacheDefinitionXml: pivot.rawCacheDefinitionXml,
        rawCacheRecordsXml: pivot.rawCacheRecordsXml,
      })),
    );
  if (pivotsOf(left) !== pivotsOf(right)) {
    into.push({ where: where('pivots'), detail: `${pivotsOf(left)} became ${pivotsOf(right)}` });
  }

  const tablesOf = (sheet: SheetModel): string =>
    JSON.stringify(
      (sheet.tables ?? []).map((table) => ({
        name: table.name,
        ref: table.ref,
        columns: table.columns,
        headerRow: table.headerRow,
        totalsRow: table.totalsRow,
        styleName: table.styleName ?? '',
        showFirstColumn: table.showFirstColumn === true,
        showLastColumn: table.showLastColumn === true,
        showRowStripes: table.showRowStripes !== false,
        showColumnStripes: table.showColumnStripes === true,
        autoFilter: table.autoFilter !== false,
      })),
    );
  if (tablesOf(left) !== tablesOf(right)) {
    into.push({ where: where('tables'), detail: `${tablesOf(left)} became ${tablesOf(right)}` });
  }

  const commentsOf = (sheet: SheetModel): string =>
    JSON.stringify(
      [...(sheet.comments ?? [])]
        .map((comment) => ({
          ref: comment.ref,
          author: comment.author ?? '',
          text: comment.text,
          visible: comment.visible === true,
          width: comment.width ?? DEFAULT_COMMENT_SIZE.width,
          height: comment.height ?? DEFAULT_COMMENT_SIZE.height,
        }))
        .sort((a, b) => a.ref.localeCompare(b.ref)),
    );
  if (commentsOf(left) !== commentsOf(right)) {
    into.push({ where: where('comments'), detail: `${commentsOf(left)} became ${commentsOf(right)}` });
  }

  const drawingsOf = (sheet: SheetModel): string =>
    JSON.stringify(
      (sheet.drawings ?? []).map((drawing) => ({
        kind: drawing.kind,
        name: drawing.name,
        description: drawing.description ?? '',
        // Spelled out field by field: the order of keys must not matter.
        anchor: {
          kind: drawing.anchor.kind,
          from: [drawing.anchor.from.col, drawing.anchor.from.row, drawing.anchor.from.colOff, drawing.anchor.from.rowOff],
          to:
            drawing.anchor.to === undefined
              ? null
              : [drawing.anchor.to.col, drawing.anchor.to.row, drawing.anchor.to.colOff, drawing.anchor.to.rowOff],
          ext: drawing.anchor.ext === undefined ? null : [drawing.anchor.ext.cx, drawing.anchor.ext.cy],
        },
        // A picture is compared by what it holds: format, size and a hash of its
        // bytes, so a re-encoded or truncated picture is not mistaken for the same one.
        image:
          drawing.image === undefined
            ? null
            : { format: drawing.image.format, bytes: drawing.image.data.length, hash: fingerprint(drawing.image.data) },
        shape:
          drawing.shape === undefined
            ? null
            : {
                preset: drawing.shape.preset,
                fill: drawing.shape.fill ?? '',
                line: drawing.shape.line ?? '',
                lineWidth: drawing.shape.lineWidth ?? 0,
                text: drawing.shape.text ?? '',
              },
      })),
    );
  if (drawingsOf(left) !== drawingsOf(right)) {
    into.push({ where: where('drawings'), detail: `${drawingsOf(left)} became ${drawingsOf(right)}` });
  }

  const conditionalFormatsOf = (sheet: SheetModel): string =>
    JSON.stringify(
      (sheet.conditionalFormats ?? []).map((rule) => ({
        sqref: rule.sqref,
        kind: rule.kind,
        priority: rule.priority,
        operator: rule.operator ?? null,
        formula1: rule.formula1 ?? null,
        formula2: rule.formula2 ?? null,
        text: rule.text ?? null,
        rank: rule.rank ?? null,
        percent: rule.percent === true,
        bottom: rule.bottom === true,
        aboveAverage: rule.aboveAverage ?? null,
        stopIfTrue: rule.stopIfTrue === true,
        style: rule.style ?? null,
        dataBarColor: rule.dataBarColor ?? null,
        colorScaleColors: rule.colorScaleColors ?? null,
        iconSet: rule.iconSet ?? null,
        iconReverse: rule.iconReverse === true,
        iconShowValue: rule.iconShowValue !== false,
      })),
    );
  if (conditionalFormatsOf(left) !== conditionalFormatsOf(right)) {
    into.push({
      where: where('conditionalFormats'),
      detail: `${conditionalFormatsOf(left)} became ${conditionalFormatsOf(right)}`,
    });
  }

  const dataValidationsOf = (sheet: SheetModel): string =>
    JSON.stringify(
      (sheet.dataValidations ?? []).map((rule) => ({
        sqref: rule.sqref,
        type: rule.type,
        operator: rule.operator ?? null,
        formula1: rule.formula1 ?? null,
        formula2: rule.formula2 ?? null,
        allowBlank: rule.allowBlank !== false,
        showDropDown: rule.showDropDown !== false,
        promptTitle: rule.promptTitle ?? null,
        prompt: rule.prompt ?? null,
        errorStyle: rule.errorStyle ?? 'stop',
        errorTitle: rule.errorTitle ?? null,
        error: rule.error ?? null,
      })),
    );
  if (dataValidationsOf(left) !== dataValidationsOf(right)) {
    into.push({
      where: where('dataValidations'),
      detail: `${dataValidationsOf(left)} became ${dataValidationsOf(right)}`,
    });
  }

  const sparklinesOf = (sheet: SheetModel): string =>
    JSON.stringify(
      (sheet.sparklines ?? []).map((s) => ({
        cell: s.cell,
        dataRange: s.dataRange,
        type: s.type,
        color: s.color ?? null,
        negativeColor: s.negativeColor ?? null,
        highPointColor: s.highPointColor ?? null,
        lowPointColor: s.lowPointColor ?? null,
        showMarkers: s.showMarkers === true,
      })),
    );
  if (sparklinesOf(left) !== sparklinesOf(right)) {
    into.push({
      where: where('sparklines'),
      detail: `${sparklinesOf(left)} became ${sparklinesOf(right)}`,
    });
  }

  const protectionOf = (sheet: SheetModel): string =>
    sheet.protection === undefined
      ? 'null'
      : JSON.stringify({
          sheet: sheet.protection.sheet,
          passwordHash: sheet.protection.passwordHash ?? null,
          allowFormatCells: sheet.protection.allowFormatCells === true,
          allowFormatColumns: sheet.protection.allowFormatColumns === true,
          allowFormatRows: sheet.protection.allowFormatRows === true,
          allowInsertColumns: sheet.protection.allowInsertColumns === true,
          allowInsertRows: sheet.protection.allowInsertRows === true,
          allowDeleteColumns: sheet.protection.allowDeleteColumns === true,
          allowDeleteRows: sheet.protection.allowDeleteRows === true,
          allowSort: sheet.protection.allowSort === true,
          allowAutoFilter: sheet.protection.allowAutoFilter === true,
          allowPivotTables: sheet.protection.allowPivotTables === true,
          allowObjects: sheet.protection.allowObjects === true,
          allowScenarios: sheet.protection.allowScenarios === true,
        });
  if (protectionOf(left) !== protectionOf(right)) {
    into.push({
      where: where('protection'),
      detail: `${protectionOf(left)} became ${protectionOf(right)}`,
    });
  }

  const threadedCommentsOf = (sheet: SheetModel): string =>
    JSON.stringify(
      [...(sheet.threadedComments ?? [])]
        .map((tc) => ({
          cell: tc.cell,
          author: tc.author,
          text: tc.text,
          timestamp: tc.timestamp,
          resolved: tc.resolved === true,
          replies: tc.replies.map((r) => ({ author: r.author, text: r.text, timestamp: r.timestamp })),
        }))
        .sort((a, b) => a.cell.localeCompare(b.cell) || a.timestamp.localeCompare(b.timestamp)),
    );
  if (threadedCommentsOf(left) !== threadedCommentsOf(right)) {
    into.push({
      where: where('threadedComments'),
      detail: `${threadedCommentsOf(left)} became ${threadedCommentsOf(right)}`,
    });
  }

  const pivotNameById = (model: WorkbookModel): Map<string, string> => {
    const map = new Map<string, string>();
    for (const s of model.sheets) {
      for (const p of s.pivots ?? []) map.set(p.id, p.name);
    }
    return map;
  };
  const leftPivots = pivotNameById(leftModel);
  const rightPivots = pivotNameById(rightModel);
  const slicersOf = (sheet: SheetModel, lookup: Map<string, string>): string =>
    JSON.stringify(
      (sheet.slicers ?? []).map((s) => ({
        name: s.name,
        pivot: lookup.get(s.pivotId) ?? s.pivotId,
        field: s.field,
        selectedValues: s.selectedValues ?? null,
        anchor: s.anchor,
        columns: s.columns ?? 1,
      })),
    );
  if (slicersOf(left, leftPivots) !== slicersOf(right, rightPivots)) {
    into.push({
      where: where('slicers'),
      detail: `${slicersOf(left, leftPivots)} became ${slicersOf(right, rightPivots)}`,
    });
  }

  // The elements carried verbatim are compared by what their references *mean*,
  // not by the relationship ids they use: those ids are internal names, and a
  // save renames them on purpose so they cannot collide with the writer's own.
  // Comparing the ids would report a difference where the reference still points
  // at exactly the same part.
  const preserved = (sheet: SheetModel): string => {
    const targets = new Map<string, string>();
    for (const entry of sheet.preservedRelationships ?? []) {
      const id = /\bId="([^"]*)"/.exec(entry.element)?.[1];
      if (id !== undefined) targets.set(id, entry.partName ?? 'external');
    }
    const resolve = (xml: string): string =>
      xml.replace(/\br:id="([^"]*)"/g, (_match, id: string) => `r:id="${targets.get(id) ?? id}"`);
    return JSON.stringify(
      [...sheet.preservedElements].map(([name, parts]) => [name, parts.map(resolve).sort()]).sort(),
    );
  };
  if (preserved(left) !== preserved(right)) {
    into.push({ where: where('preservedElements'), detail: 'elements kept verbatim differ' });
  }

  // The worksheet root's namespace declarations. Losses only, like the workbook's
  // and for the same reason: the writer states the namespaces it needs itself, so
  // comparing both ways would report a gain on every file. What matters is that a
  // prefix a preserved element uses is still declared.
  const sheetNamespaces = left.preservedSheetNamespaces ?? {};
  const returnedNamespaces = right.preservedSheetNamespaces ?? {};
  for (const [prefix, uri] of Object.entries(sheetNamespaces)) {
    if (returnedNamespaces[prefix] === uri) continue;
    into.push({
      where: where('preservedSheetNamespaces'),
      detail: `xmlns:${prefix}="${uri}" came back ${returnedNamespaces[prefix] === undefined ? 'absent' : `as "${returnedNamespaces[prefix]}"`}`,
    });
  }

  const relationships = (sheet: SheetModel): string =>
    JSON.stringify((sheet.preservedRelationships ?? []).map((entry) => entry.partName ?? 'external').sort());
  if (relationships(left) !== relationships(right)) {
    into.push({ where: where('preservedRelationships'), detail: 'relationships kept differ' });
  }
}

/**
 * Compares two workbooks.
 *
 * @param left Model read from the file.
 * @param right Model read back after a save.
 * @returns Every difference found, in a stable order.
 */
export function compareWorkbooks(left: WorkbookModel, right: WorkbookModel): Difference[] {
  const into: Difference[] = [];

  if (left.sheets.length !== right.sheets.length) {
    into.push({
      where: 'workbook',
      detail: `${left.sheets.length} sheets became ${right.sheets.length}`,
    });
  }
  if (left.dateSystem !== right.dateSystem) {
    into.push({ where: 'workbook', detail: `date system ${left.dateSystem} became ${right.dateSystem}` });
  }
  if (left.activeSheet !== right.activeSheet) {
    // The sheet a workbook opens on is part of the document, not a view detail:
    // a reader that forgets it opens the wrong tab.
    into.push({ where: 'workbook', detail: `active sheet ${left.activeSheet} became ${right.activeSheet}` });
  }
  // Sorted by field, because the order the fields were filled in says nothing:
  // the library reads three of them and the raw layer the rest, so a model that
  // came back whole can still list them in another order.
  const props = (model: WorkbookModel): string =>
    JSON.stringify(Object.entries(model.props).sort(([first], [second]) => first.localeCompare(second)));
  if (props(left) !== props(right)) {
    into.push({ where: 'workbook (props)', detail: `${props(left)} became ${props(right)}` });
  }
  const names = (model: WorkbookModel): string =>
    JSON.stringify(
      model.definedNames.map((name) => ({
        name: name.name,
        refersTo: name.refersTo,
        hidden: name.hidden ?? false,
        // The scope is compared by sheet *name*, not by identifier: a worksheet
        // gets a fresh identifier every time a file is read, and comparing those
        // would report a difference where the scope is in fact unchanged.
        scope:
          name.sheetId === undefined
            ? null
            : (model.sheets.find((sheet) => sheet.id === name.sheetId)?.name ?? name.sheetId),
      })),
    );
  if (names(left) !== names(right)) into.push({ where: 'workbook (definedNames)', detail: 'defined names differ' });

  // A part carried byte for byte has to come back byte for byte: comparing the
  // names catches one that vanished, and the sizes catch one that was rewritten.
  //
  // Losses only, and deliberately. A model that was built states no carried parts
  // while the file it produces holds the ones the writer copies by itself — the
  // document properties, the theme — so comparing both ways would report a gain as
  // a difference on every workbook, and an excuse broad enough to hide that would
  // hide a part that really went missing.
  const parts = (model: WorkbookModel): Map<string, { size: number; hash: string }> =>
    new Map([...model.preservedParts].map(([name, bytes]) => [name, { size: bytes.length, hash: fingerprint(bytes) }]));
  const carried = parts(left);
  const returned = parts(right);
  for (const [name, before] of carried) {
    const after = returned.get(name);
    if (after === undefined || after.size !== before.size || after.hash !== before.hash) {
      into.push({
        where: 'workbook (preservedParts)',
        detail: `${name} (${before.size} bytes) became ${after === undefined ? 'absent' : after.size === before.size ? `${after.size} bytes (content changed)` : `${after.size} bytes`}`,
      });
    }
  }

  // The elements and relationships the workbook itself carries: `<pivotCaches>`
  // and `<externalReferences>` are why they exist, since they are the only things
  // that name a pivot cache or an external link, and they live in the one part the
  // writer regenerates. Losing them does not change a cell — it loses a part the
  // package still holds, which is the quietest failure this format has.
  const workbookTargets = (model: WorkbookModel): Map<string, string> => {
    const targets = new Map<string, string>();
    for (const entry of model.preservedWorkbookRelationships ?? []) {
      const id = /\bId="([^"]*)"/.exec(entry.element)?.[1];
      if (id !== undefined) targets.set(id, entry.partName ?? 'external');
    }
    return targets;
  };
  const elements = (model: WorkbookModel): Map<string, string[]> => {
    const targets = workbookTargets(model);
    const resolve = (xml: string): string =>
      xml.replace(/\br:id="([^"]*)"/g, (_match, id: string) => `r:id="${targets.get(id) ?? id}"`);
    return new Map([...model.preservedWorkbookElements].map(([name, parts]) => [name, parts.map(resolve)]));
  };
  const beforeElements = elements(left);
  const afterElements = elements(right);
  for (const [name, parts] of beforeElements) {
    const returned = afterElements.get(name) ?? [];
    if (returned.length === 0) {
      into.push({ where: 'workbook (preservedWorkbookElements)', detail: `<${name}> came back absent` });
      continue;
    }
    // `<bookViews>` is the one element here the writer also produces: it states
    // the tab a workbook opens on, which is a field of the model, so the fragment
    // is rewritten around it. Its content is compared by that field; what this
    // requires is that nothing else the file held is missing.
    if (name === 'bookViews') continue;
    for (const part of parts) {
      if (returned.includes(part)) continue;
      into.push({
        where: 'workbook (preservedWorkbookElements)',
        detail: `<${name}> came back without: ${part}`,
      });
    }
  }

  // Losses only, for the same reason as the parts above: the reader collects the
  // relationships of the package it was handed, including the ones the writer
  // states by itself — the theme — so a comparison both ways reports a gain on
  // every workbook, and an excuse wide enough to allow that would allow a lost
  // reference too.
  // Namespace declarations the workbook root carried. Losses only, for the same
  // reason as the relationships above: the writer states the two it needs by
  // itself, so comparing both ways would report a gain on every file. What
  // matters is that a prefix a preserved attribute uses is still declared —
  // without it the document is not valid XML at all.
  const declaredNamespaces = left.preservedWorkbookNamespaces ?? {};
  const returnedNamespaces = right.preservedWorkbookNamespaces ?? {};
  for (const [prefix, uri] of Object.entries(declaredNamespaces)) {
    if (returnedNamespaces[prefix] === uri) continue;
    into.push({
      where: 'workbook (preservedWorkbookNamespaces)',
      detail: `xmlns:${prefix}="${uri}" came back ${returnedNamespaces[prefix] === undefined ? 'absent' : `as "${returnedNamespaces[prefix]}"`}`,
    });
  }

  // Links to other workbooks, compared by what they mean: where they point, which
  // sheets they list and the values they cache. The carried original is not
  // compared — it is a fidelity device, not content.
  const linksOf = (model: WorkbookModel): string =>
    JSON.stringify(
      (model.externalLinks ?? []).map((link) => ({
        target: link.target,
        sheetNames: link.sheetNames,
        cache: link.cache.map((sheet) => ({
          sheet: sheet.sheet,
          refreshError: sheet.refreshError === true,
          cells: [...sheet.cells].sort((a, b) => a.ref.localeCompare(b.ref)),
        })),
        definedNames: link.definedNames ?? [],
      })),
    );
  if (linksOf(left) !== linksOf(right)) {
    into.push({ where: 'workbook (externalLinks)', detail: `${linksOf(left)} became ${linksOf(right)}` });
  }

  // Saved imports, compared by definition: source, steps, destination, and what the
  // last load wrote. Order matters (it is the order they are listed in).
  const queriesOf = (model: WorkbookModel): string => JSON.stringify(model.queries ?? []);
  if (queriesOf(left) !== queriesOf(right)) {
    into.push({ where: 'workbook (queries)', detail: `${queriesOf(left)} became ${queriesOf(right)}` });
  }

  const scriptsOf = (model: WorkbookModel): string =>
    JSON.stringify(
      (model.scripts ?? []).map((s) => ({
        name: s.name,
        code: s.code,
        description: s.description ?? null,
      })),
    );
  if (scriptsOf(left) !== scriptsOf(right)) {
    into.push({ where: 'workbook (scripts)', detail: `${scriptsOf(left)} became ${scriptsOf(right)}` });
  }

  // The theme's colours: a themed colour is stored as a slot number, so a palette
  // that changed between the two reads recolours every cell that uses it without a
  // single style differing. Compared only when the first read found one — the
  // writer states the default theme by itself, so a file that had none would
  // otherwise report a gain.
  if (left.themePalette !== undefined) {
    const returned = right.themePalette ?? [];
    left.themePalette.forEach((color, slot) => {
      if (returned[slot] === color) return;
      into.push({
        where: 'workbook (themePalette)',
        detail: `theme colour ${slot} was ${color} and came back ${returned[slot] ?? 'absent'}`,
      });
    });
  }

  const beforeRelationships = new Set((left.preservedWorkbookRelationships ?? []).map((entry) => entry.partName ?? 'external'));
  const afterRelationships = new Set((right.preservedWorkbookRelationships ?? []).map((entry) => entry.partName ?? 'external'));
  for (const target of beforeRelationships) {
    if (!afterRelationships.has(target)) {
      into.push({
        where: 'workbook (preservedWorkbookRelationships)',
        detail: `relationship to ${target} came back absent`,
      });
    }
  }

  // The declarations a copied part needs to be reachable. They are compared as
  // declarations rather than as text: the written package merges the source's with
  // the ones the writer states, so a whole-string comparison would report a
  // difference on every file — and an excuse broad enough to hide that would hide
  // a part that arrived undeclared.
  const declared = (model: WorkbookModel): Set<string> =>
    new Set(
      (model.preservedContentTypes?.match(/<(?:Override|Default)\b[^>]*>/g) ?? []).map((entry) => {
        // By kind and attributes, not by text: two writers state the same
        // declaration with the attributes in another order and other spacing, and
        // comparing the text would report a difference on every file openpyxl
        // wrote — the kind of false alarm that makes a harness stop being read.
        const kind = /^<(\w+)/.exec(entry)?.[1] ?? 'unknown';
        const attributes = [...entry.matchAll(/(\w+)="([^"]*)"/g)]
          .map(([, name, value]) => `${name}=${value}`)
          .sort();
        return `${kind} ${attributes.join(' ')}`;
      }),
    );
  const declarations = declared(left);
  if (declarations.size > 0) {
    const returned = declared(right);
    for (const entry of declarations) {
      if (!returned.has(entry)) {
        into.push({ where: 'workbook (preservedContentTypes)', detail: `declaration came back absent: ${entry}` });
      }
    }
  }

  const count = Math.min(left.sheets.length, right.sheets.length);
  for (let index = 0; index < count; index += 1) {
    const first = left.sheets[index]!;
    const second = right.sheets[index]!;
    compareStructure(first, second, left, right, into);
    for (const key of new Set([...first.cells.keys(), ...second.cells.keys()])) {
      compareCell(`${first.name}!${key}`, first.cells.get(key), second.cells.get(key), left, right, into);
    }
  }

  return into;
}

/**
 * Hashes bytes (FNV-1a, 32 bits) so two pictures can be compared without keeping both.
 *
 * @param data Bytes to hash.
 * @returns Eight hex digits.
 */
function fingerprint(data: Uint8Array): string {
  let hash = 0x811c9dc5;
  for (const byte of data) {
    hash ^= byte;
    hash = Math.imul(hash, 0x01000193) >>> 0;
  }
  return hash.toString(16).padStart(8, '0');
}
