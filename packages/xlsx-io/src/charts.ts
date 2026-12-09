/**
 * DrawingML charts: read from a package into the model, write back as real Excel
 * chart parts that openpyxl, LibreOffice, and Excel can open.
 *
 * Supported kinds (column, bar, line, pie, doughnut, area, scatter, radar,
 * bubble, surface and the 3D variants of column / bar / line / area / pie /
 * surface) are edited through {@link ChartModel}. Anything else — stock, bar of
 * pie, combo charts mixing several plot elements — keeps its chart part
 * verbatim and is rewritten byte for byte, the same fidelity rule as a
 * preserved entry.
 */

import { strFromU8, strToU8, zipSync } from 'fflate';

import {
  nextChartId,
  type ChartAnchorModel,
  type ChartAnchorPoint,
  type ChartGrouping,
  type ChartLegendPosition,
  type ChartModel,
  type ChartSeriesModel,
  type ChartType,
  type ChartView3DModel,
  type WorkbookModel,
  defaultView3D,
  supportsView3D,
} from '@cellforge/model';

import { ArchiveLimitError, safeUnzip } from './archive.js';
import {
  NS_A,
  NS_R,
  NS_REL,
  NS_XDR,
  addRelationship,
  ensureContentType,
  ensureRootNamespace,
  escapeAttr,
  escapeBody,
  escapeRegExp,
  freeRelationshipId,
  hasStamp,
  insertWorksheetChild,
  isTargeted,
  mainStamp,
  readRelationships,
  relationshipsPartOf,
  removeWorksheetChildren,
  resolveTarget,
  sheetPartPaths,
  stripContentType,
} from './package-parts.js';
import { reportDegradation, type CompatibilityReport } from './report.js';
import {
  assertXmlBudget,
  attributeOf,
  childElement,
  childElements,
  decodeText,
  directChildren,
  findElement,
} from './xml-text.js';

const NS_CHART = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const NS_DRAWING = NS_XDR;
const REL_CHART = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart';
const REL_DRAWING = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing';
const CT_CHART = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml';
const CT_DRAWING = 'application/vnd.openxmlformats-officedocument.drawing+xml';

const VALID_LEGEND_POSITIONS = new Set<ChartLegendPosition>(['t', 'b', 'l', 'r', 'tr']);

/** Plot elements that map to an editable chart kind. */
const PLOT_TO_TYPE: Record<string, { type: ChartType | ((barDir: string | undefined) => ChartType); is3D: boolean }> = {
  barChart: { type: (barDir) => (barDir === 'bar' ? 'bar' : 'col'), is3D: false },
  bar3DChart: { type: (barDir) => (barDir === 'bar' ? 'bar' : 'col'), is3D: true },
  lineChart: { type: 'line', is3D: false },
  line3DChart: { type: 'line', is3D: true },
  pieChart: { type: 'pie', is3D: false },
  pie3DChart: { type: 'pie', is3D: true },
  doughnutChart: { type: 'doughnut', is3D: false },
  areaChart: { type: 'area', is3D: false },
  area3DChart: { type: 'area', is3D: true },
  scatterChart: { type: 'scatter', is3D: false },
  radarChart: { type: 'radar', is3D: false },
  bubbleChart: { type: 'bubble', is3D: false },
  surfaceChart: { type: 'surface', is3D: false },
  surface3DChart: { type: 'surface', is3D: true },
};

/** Plot elements that exist but have no editable form: the chart stays raw. */
const UNSUPPORTED_PLOTS = ['stockChart', 'ofPieChart'];

/**
 * Lifts charts out of preserved archive parts into {@link SheetModel.charts}.
 *
 * Editable chart parts are removed from `preservedParts` (along with their
 * own `.rels` and unshared style/color companions) so the writer regenerates
 * them. Non-editable (`rawXml`) charts keep their `.rels` and companion parts
 * intact; `absoluteAnchor` charts stay verbatim in the drawing so their exact
 * coordinates are never lost.
 *
 * @param model Workbook built from a file.
 */
export function extractCharts(model: WorkbookModel): void {
  for (const sheet of model.sheets) {
    // Only spreadsheet drawings (`drawingN.xml`), never VML leftovers (`vmlDrawingN.vml`).
    const drawingRel = (sheet.preservedRelationships ?? []).find(
      (entry) => entry.partName !== undefined && /\/drawing\d+\.xml$/.test(entry.partName),
    );
    if (drawingRel?.partName === undefined) continue;
    const drawingPartName = drawingRel.partName;
    const drawingPart = model.preservedParts.get(drawingPartName);
    if (drawingPart === undefined) continue;

    const drawingXml = strFromU8(drawingPart);
    assertXmlBudget(drawingXml, drawingPartName);
    const relsName = relationshipsPartOf(drawingPartName);
    const relsPart = model.preservedParts.get(relsName);
    const relById = new Map<string, string>();
    if (relsPart !== undefined) {
      for (const rel of childElements(strFromU8(relsPart), 'Relationship')) {
        const id = attributeOf(rel, 'Id');
        const target = attributeOf(rel, 'Target');
        const external = attributeOf(rel, 'TargetMode')?.toLowerCase() === 'external';
        if (id === undefined || target === undefined || external) continue;
        const resolved = resolveTarget(drawingPartName, decodeText(target));
        if (resolved !== undefined) relById.set(id, resolved);
      }
    }

    const charts: ChartModel[] = [];
    const keptAnchors: string[] = [];
    const consumedChartParts = new Map<string, boolean>(); // part -> editable

    for (const anchor of [
      ...childElements(drawingXml, 'twoCellAnchor'),
      ...childElements(drawingXml, 'oneCellAnchor'),
      ...childElements(drawingXml, 'absoluteAnchor'),
    ]) {
      // `ChartAnchorModel` models only `oneCell` and `twoCell` anchors; leave
      // `absoluteAnchor` charts verbatim in `preservedParts` so coordinates stay intact.
      if (/^<(?:\w+:)?absoluteAnchor(?=[\s/>])/.test(anchor)) {
        keptAnchors.push(anchor);
        continue;
      }
      const chartRef = findChartRelationshipId(anchor);
      if (chartRef === undefined) {
        keptAnchors.push(anchor);
        continue;
      }
      const chartPart = relById.get(chartRef);
      if (chartPart === undefined) {
        keptAnchors.push(anchor);
        continue;
      }
      const chartBytes = model.preservedParts.get(chartPart);
      if (chartBytes === undefined) {
        keptAnchors.push(anchor);
        continue;
      }
      const chartXml = strFromU8(chartBytes);
      assertXmlBudget(chartXml, chartPart);
      const parsed = parseChartPart(chartXml, parseAnchor(anchor));
      charts.push(parsed);
      consumedChartParts.set(chartPart, parsed.editable);
    }

    if (charts.length === 0) continue;
    sheet.charts = [...(sheet.charts ?? []), ...charts];

    // Remove consumed chart parts strictly by exact name (never prefix matching,
    // which used to delete `chart10.xml`..`chart19.xml` when lifting `chart1.xml`).
    for (const [part, editable] of consumedChartParts) {
      model.preservedParts.delete(part);
      stripContentType(model, part);
      // Keep `.rels` and linked style/color/external parts for non-editable (`rawXml`) charts.
      if (!editable) continue;

      const chartRels = relationshipsPartOf(part);
      const chartRelsBytes = model.preservedParts.get(chartRels);
      const companionTargets: string[] = [];
      if (chartRelsBytes !== undefined) {
        for (const rel of childElements(strFromU8(chartRelsBytes), 'Relationship')) {
          const target = attributeOf(rel, 'Target');
          const external = attributeOf(rel, 'TargetMode')?.toLowerCase() === 'external';
          if (target === undefined || external) continue;
          const resolved = resolveTarget(part, decodeText(target));
          if (resolved !== undefined) companionTargets.push(resolved);
        }
        model.preservedParts.delete(chartRels);
        stripContentType(model, chartRels);
      }
      // Also check exact chartStyleN/chartColorN companions matching this chart's index.
      const indexMatch = /^xl\/charts\/chart(\d+)\.xml$/.exec(part);
      if (indexMatch !== null) {
        const idx = indexMatch[1]!;
        companionTargets.push(
          `xl/charts/chartStyle${idx}.xml`,
          `xl/charts/chartColor${idx}.xml`,
          `xl/charts/style${idx}.xml`,
          `xl/charts/colors${idx}.xml`,
        );
      }
      const ignore = new Set([chartRels]);
      for (const companion of new Set(companionTargets)) {
        if (!model.preservedParts.has(companion)) continue;
        if (!isTargeted(model.preservedParts, companion, ignore)) {
          model.preservedParts.delete(companion);
          stripContentType(model, companion);
        }
      }
    }

    if (keptAnchors.length === 0) {
      model.preservedParts.delete(drawingPartName);
      model.preservedParts.delete(relsName);
      stripContentType(model, drawingPartName);
      sheet.preservedRelationships = (sheet.preservedRelationships ?? []).filter(
        (entry) => entry.partName !== drawingPartName,
      );
      if (sheet.preservedRelationships?.length === 0) delete sheet.preservedRelationships;
      const drawings = sheet.preservedElements.get('drawing');
      if (drawings !== undefined) {
        sheet.preservedElements.delete('drawing');
      }
    } else {
      const body = keptAnchors.join('');
      model.preservedParts.set(
        drawingPartName,
        strToU8(
          `<xdr:wsDr xmlns:xdr="${NS_DRAWING}" xmlns:a="${NS_A}" xmlns:c="${NS_CHART}" xmlns:r="${NS_R}">${body}</xdr:wsDr>`,
        ),
      );
      if (relsPart !== undefined) {
        // Keep external relationships (e.g. shape hyperlinks) and internal targets still carried.
        const keptRels = childElements(strFromU8(relsPart), 'Relationship').filter((rel) => {
          if (attributeOf(rel, 'TargetMode')?.toLowerCase() === 'external') return true;
          const target = attributeOf(rel, 'Target');
          if (target === undefined) return false;
          const resolved = resolveTarget(drawingPartName, decodeText(target));
          return resolved !== undefined && model.preservedParts.has(resolved);
        });
        if (keptRels.length === 0) {
          model.preservedParts.delete(relsName);
        } else {
          model.preservedParts.set(
            relsName,
            strToU8(`<Relationships xmlns="${NS_REL}">${keptRels.join('')}</Relationships>`),
          );
        }
      }
    }
  }
}

/**
 * Applies modelled charts directly onto an already-decompressed archive map.
 *
 * @param archive Package entries, edited in place.
 * @param model Workbook that may hold charts.
 * @returns `true` when at least one chart was written.
 */
export function applyChartsArchive(
  archive: Record<string, Uint8Array>,
  model: WorkbookModel,
): boolean {
  const sheetsWithCharts = model.sheets.filter((sheet) => (sheet.charts?.length ?? 0) > 0);
  if (sheetsWithCharts.length === 0) return false;

  const partPaths = sheetPartPaths(archive);
  let chartIndex = nextChartPartIndex(archive, model);
  let drawingIndex = nextDrawingPartIndex(archive, model);
  let changed = false;

  for (let sheetIndex = 0; sheetIndex < model.sheets.length; sheetIndex += 1) {
    const sheet = model.sheets[sheetIndex]!;
    const charts = sheet.charts;
    if (charts === undefined || charts.length === 0) continue;
    const sheetPart = partPaths[sheetIndex];
    if (sheetPart === undefined) continue;

    const chartRels: string[] = [];
    const chartAnchors: string[] = [];
    const keptAnchors: string[] = [];
    const keptRels: string[] = [];

    const existingDrawing = findSheetDrawing(archive, sheetPart);
    let drawingPartName: string;
    if (existingDrawing !== undefined) {
      drawingPartName = existingDrawing.part;
      const carriedXml = strFromU8(archive[existingDrawing.part]!);
      const carriedRelsBytes = archive[relationshipsPartOf(existingDrawing.part)];
      const existingChartTargets = new Map<string, string>();
      if (carriedRelsBytes !== undefined) {
        for (const rel of childElements(strFromU8(carriedRelsBytes), 'Relationship')) {
          const id = attributeOf(rel, 'Id');
          const target = attributeOf(rel, 'Target');
          const external = attributeOf(rel, 'TargetMode')?.toLowerCase() === 'external';
          const resolved =
            external || target === undefined ? undefined : resolveTarget(existingDrawing.part, decodeText(target));
          if (id !== undefined && resolved !== undefined) existingChartTargets.set(id, resolved);
          // Keep external rels, non-chart rels, and chart rels pointing at preserved parts (e.g. absoluteAnchor).
          const type = attributeOf(rel, 'Type') ?? '';
          if (external || !type.includes('/chart') || (resolved !== undefined && archive[resolved] !== undefined)) {
            keptRels.push(rel);
          }
        }
      }
      for (const anchor of [
        ...childElements(carriedXml, 'twoCellAnchor'),
        ...childElements(carriedXml, 'oneCellAnchor'),
        ...childElements(carriedXml, 'absoluteAnchor'),
      ]) {
        const refId = findChartRelationshipId(anchor);
        if (refId === undefined) {
          keptAnchors.push(anchor);
        } else {
          const resolved = existingChartTargets.get(refId);
          if (resolved !== undefined && archive[resolved] !== undefined) keptAnchors.push(anchor);
        }
      }
      delete archive[existingDrawing.part];
      delete archive[relationshipsPartOf(existingDrawing.part)];
    } else {
      drawingPartName = `xl/drawings/drawing${drawingIndex}.xml`;
      drawingIndex += 1;
    }
    const drawingRelsName = relationshipsPartOf(drawingPartName);

    // Avoid collisions with any existing rId or `<cNvPr id="...">` in carried anchors.
    const usedRelIds = new Set(
      keptRels
        .map((rel) => attributeOf(rel, 'Id'))
        .filter((id): id is string => id !== undefined),
    );
    let nextRelNum = 1;
    const allocRelId = (): string => {
      while (usedRelIds.has(`rId${nextRelNum}`)) nextRelNum += 1;
      const id = `rId${nextRelNum}`;
      usedRelIds.add(id);
      nextRelNum += 1;
      return id;
    };

    const carried = model.preservedParts.get(drawingPartName);
    const carriedText = carried === undefined ? keptAnchors.join('') : strFromU8(carried);
    let nextShapeId = maxCNvPrId(carriedText) + 1;

    for (const chart of charts) {
      const chartPart = `xl/charts/chart${chartIndex}.xml`;
      chartIndex += 1;
      const relId = allocRelId();
      const shapeId = nextShapeId;
      nextShapeId += 1;
      archive[chartPart] = strToU8(
        chart.editable ? serializeChartPart(chart) : (chart.rawXml ?? serializeChartPart(chart)),
      );
      const chartFile = chartPart.slice(chartPart.lastIndexOf('/') + 1);
      chartRels.push(
        `<Relationship Id="${relId}" Type="${REL_CHART}" Target="../charts/${escapeAttr(chartFile)}"/>`,
      );
      chartAnchors.push(serializeAnchor(chart.anchor, relId, shapeId));
    }

    const carriedRoot = carried === undefined ? undefined : findElement(strFromU8(carried), 'wsDr');
    if (carried !== undefined && carriedRoot !== undefined) {
      const carriedXml = strFromU8(carried);
      const attributes = ensureDrawingNamespaces(carriedRoot.attributes);
      archive[drawingPartName] = strToU8(
        `${carriedXml.slice(0, carriedRoot.start)}` +
          `<xdr:wsDr${attributes}>${carriedRoot.body}${chartAnchors.join('')}</xdr:wsDr>` +
          `${carriedXml.slice(carriedRoot.end)}`,
      );
    } else {
      archive[drawingPartName] = strToU8(
        `<xdr:wsDr xmlns:xdr="${NS_DRAWING}" xmlns:a="${NS_A}" xmlns:c="${NS_CHART}" xmlns:r="${NS_R}">` +
          `${[...keptAnchors, ...chartAnchors].join('')}</xdr:wsDr>`,
      );
    }
    archive[drawingRelsName] = strToU8(
      `<Relationships xmlns="${NS_REL}">${[...keptRels, ...chartRels].join('')}</Relationships>`,
    );

    // Drop previous drawing relationships on this sheet before adding a collision-free one.
    const sheetRelsName = relationshipsPartOf(sheetPart);
    const existingSheetRels = archive[sheetRelsName];
    if (existingSheetRels !== undefined) {
      const cleaned = strFromU8(existingSheetRels).replace(
        new RegExp(`<Relationship[^>]*Type="${escapeRegExp(REL_DRAWING)}"[^>]*/>`, 'g'),
        '',
      );
      archive[sheetRelsName] = strToU8(cleaned);
    }
    const drawingRelId = freeRelationshipId(readRelationships(archive, sheetPart), 'cfc');
    const drawingFile = drawingPartName.slice(drawingPartName.lastIndexOf('/') + 1);
    addRelationship(archive, sheetPart, {
      id: drawingRelId,
      type: REL_DRAWING,
      target: `../drawings/${drawingFile}`,
    });

    let sheetXml = removeWorksheetChildren(strFromU8(archive[sheetPart]!), 'drawing');
    sheetXml = ensureRootNamespace(sheetXml, 'r', NS_R);
    sheetXml = insertWorksheetChild(sheetXml, 'drawing', `<drawing r:id="${drawingRelId}"/>`);
    archive[sheetPart] = strToU8(sheetXml);

    ensureContentType(archive, drawingPartName, CT_DRAWING);
    changed = true;
  }

  for (const name of Object.keys(archive)) {
    if (/^xl\/charts\/chart\d+\.xml$/.test(name)) ensureContentType(archive, name, CT_CHART);
  }

  return changed;
}

/**
 * Writes modelled charts into an archive the library just produced.
 *
 * @param bytes Archive from the writer (already patched for styles and parts).
 * @param model Workbook that may hold charts.
 * @param report Optional compatibility report for surfacing failures.
 * @returns Patched bytes, or the input when there is nothing to write.
 */
export function applyCharts(
  bytes: Uint8Array,
  model: WorkbookModel,
  report?: CompatibilityReport,
): Uint8Array {
  if (!workbookHasCharts(model)) return bytes;

  let archive: Record<string, Uint8Array>;
  try {
    archive = safeUnzip(bytes);
  } catch (error) {
    if (error instanceof ArchiveLimitError) throw error;
    if (report !== undefined) reportDegradation(report, 'charts');
    return bytes;
  }

  if (!applyChartsArchive(archive, model)) return bytes;
  return zipSync(archive, { level: 6 });
}

/** Scans a drawing XML string for the highest numeric `<cNvPr id="..."/>` attribute. */
function maxCNvPrId(xml: string): number {
  let max = 0;
  for (const match of xml.matchAll(/<(?:\w+:)?cNvPr\b[^>]*>/g)) {
    const id = Number(attributeOf(match[0], 'id'));
    if (Number.isFinite(id) && id > max) max = id;
  }
  return max;
}

/**
 * Finds the drawing part a sheet already names, if any.
 */
function findSheetDrawing(
  archive: Record<string, Uint8Array>,
  sheetPart: string,
): { part: string; id: string } | undefined {
  for (const rel of readRelationships(archive, sheetPart)) {
    if (!rel.type.endsWith('/drawing')) continue;
    if (rel.part !== undefined && archive[rel.part] !== undefined) return { part: rel.part, id: rel.id };
  }
  return undefined;
}

/**
 * Reports whether the workbook holds at least one modelled chart.
 *
 * @param model Workbook to inspect.
 * @returns True when a sheet carries charts.
 */
export function workbookHasCharts(model: WorkbookModel): boolean {
  return model.sheets.some((sheet) => (sheet.charts?.length ?? 0) > 0);
}

/**
 * Inspects `<c:dLbls>` across the plot:
 * - `'none'`: no visible data labels (or LibreOffice/Excel all-zero blocks).
 * - `'showVal'`: simple value-only data labels representable via `ChartModel.showDataLabels`.
 * - `'complex'`: custom text or extra label flags (`showCatName`, `showPercent`, etc.) that stay `rawXml`.
 */
function inspectDataLabels(plotXml: string): 'none' | 'showVal' | 'complex' {
  let showVal = false;
  for (const dLbls of childElements(plotXml, 'dLbls')) {
    if (countElements(dLbls, 'tx') > 0) return 'complex';
    for (const flag of ['showCatName', 'showSerName', 'showPercent', 'showLegendKey', 'showBubbleSize']) {
      for (const el of childElements(dLbls, flag)) {
        const val = attributeOf(el, 'val');
        if (val !== '0' && val !== 'false') return 'complex';
      }
    }
    for (const el of childElements(dLbls, 'showVal')) {
      const val = attributeOf(el, 'val');
      if (val !== '0' && val !== 'false') showVal = true;
    }
  }
  return showVal ? 'showVal' : 'none';
}

/**
 * Inspects `<c:trendline>` elements across the plot:
 * - `'none'`: no trendlines.
 * - `'linear'`: simple linear trendlines representable via `ChartModel.trendline`.
 * - `'complex'`: non-linear trendlines or trendlines with equation/R²/order/intercept options.
 */
function inspectTrendlines(plotXml: string): 'none' | 'linear' | 'complex' {
  const trendlines = childElements(plotXml, 'trendline');
  if (trendlines.length === 0) return 'none';
  for (const tl of trendlines) {
    const kind = valOf(tl, 'trendlineType') ?? 'linear';
    if (kind !== 'linear') return 'complex';
    for (const extra of ['order', 'period', 'forward', 'backward', 'intercept', 'dispRSqr', 'dispEq', 'trendlineLbl']) {
      if (countElements(tl, extra) > 0) return 'complex';
    }
  }
  return 'linear';
}

function parseChartGrouping(plotXml: string, type: ChartType): { value?: ChartGrouping; unsupported: boolean } {
  const raw = valOf(plotXml, 'grouping');
  if (raw === undefined) return { unsupported: false };
  const supportsGrouping = type === 'col' || type === 'bar' || type === 'line' || type === 'area';
  if (!supportsGrouping) return { unsupported: raw !== 'standard' };
  if (raw === 'clustered' || raw === 'standard') return { unsupported: false };
  if (raw === 'stacked' || raw === 'percentStacked') return { value: raw, unsupported: false };
  return { unsupported: true };
}

/**
 * Detects chart features that `ChartModel` does not represent, so those charts
 * stay `editable: false` with `rawXml` instead of silently losing formatting or data.
 */
function hasUnmodeledChartFeatures(
  plotXml: string,
  plotAreaBody: string,
  type: ChartType,
  seriesList: readonly ChartSeriesModel[],
): boolean {
  if (parseChartGrouping(plotXml, type).unsupported) return true;
  // Scatter style other than default `lineMarker`.
  if (type === 'scatter') {
    const style = valOf(plotXml, 'scatterStyle');
    if (style !== undefined && style !== 'lineMarker') return true;
  }
  // Date axis or secondary axes.
  if (countElements(plotAreaBody, 'dateAx') > 0) return true;
  const maxValAx = type === 'scatter' || type === 'bubble' ? 2 : 1;
  if (countElements(plotAreaBody, 'valAx') > maxValAx) return true;
  if (countElements(plotAreaBody, 'catAx') > 1) return true;
  // Complex data labels, complex trendlines, or error bars on the plot or series.
  if (
    inspectDataLabels(plotXml) === 'complex' ||
    inspectTrendlines(plotXml) === 'complex' ||
    countElements(plotXml, 'errBars') > 0
  ) {
    return true;
  }
  // Literal series data (`numLit`/`strLit`) or series with no formula reference.
  if (countElements(plotXml, 'numLit') > 0 || countElements(plotXml, 'strLit') > 0) return true;
  if (seriesList.some((entry) => entry.values === '')) return true;
  return false;
}

function readAxisTitle(axisXml: string | undefined): string | undefined {
  if (axisXml === undefined) return undefined;
  const titleEl = findElement(axisXml, 'title');
  if (titleEl === undefined) return undefined;
  const runs = childElements(titleEl.body, 't').map((entry) => {
    const el = findElement(entry, 't');
    return el === undefined ? '' : decodeText(el.body);
  });
  const text = runs.join('');
  return text === '' ? undefined : text;
}

function readValueAxisScale(axisXml: string | undefined): { min?: number; max?: number; log?: boolean } {
  if (axisXml === undefined) return {};
  const scaling = findElement(axisXml, 'scaling');
  if (scaling === undefined) return {};
  const minRaw = valOf(scaling.body, 'min');
  const maxRaw = valOf(scaling.body, 'max');
  const logRaw = valOf(scaling.body, 'logBase');
  const min = minRaw === undefined ? undefined : Number(minRaw);
  const max = maxRaw === undefined ? undefined : Number(maxRaw);
  const log = logRaw !== undefined && Number(logRaw) >= 2;
  return {
    ...(min !== undefined && Number.isFinite(min) ? { min } : {}),
    ...(max !== undefined && Number.isFinite(max) ? { max } : {}),
    ...(log ? { log: true } : {}),
  };
}

function axisTitleXml(title: string | undefined): string {
  if (title === undefined || title === '') return '';
  return `<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:pPr><a:defRPr/></a:pPr><a:r><a:t>${escapeBody(title)}</a:t></a:r></a:p></c:rich></c:tx></c:title>`;
}

function parseChartPart(xml: string, anchor: ChartAnchorModel): ChartModel {
  const plot = findElement(xml, 'plotArea');
  const body = plot?.body ?? '';
  let type: ChartType | undefined;
  let plotTag: string | undefined;
  let is3D = false;
  let comboSecondaryType: 'line' | 'col' | undefined;
  const plotCount = [...Object.keys(PLOT_TO_TYPE), ...UNSUPPORTED_PLOTS].reduce(
    (sum, tag) => sum + countElements(body, tag),
    0,
  );
  if (plotCount === 1) {
    for (const [tag, mapped] of Object.entries(PLOT_TO_TYPE)) {
      if (findElement(body, tag) !== undefined) {
        plotTag = tag;
        is3D = mapped.is3D;
        type =
          typeof mapped.type === 'function'
            ? mapped.type(valOf(childElement(body, tag) ?? '', 'barDir'))
            : mapped.type;
        break;
      }
    }
  } else if (plotCount === 2 && hasStamp(xml)) {
    // CellForge-authored combo chart (primary col + secondary line, or primary line + secondary col).
    const barEl = childElement(body, 'barChart');
    const lineEl = childElement(body, 'lineChart');
    if (barEl !== undefined && lineEl !== undefined) {
      const barPos = body.indexOf(barEl);
      const linePos = body.indexOf(lineEl);
      if (barPos <= linePos) {
        plotTag = 'barChart';
        type = valOf(barEl, 'barDir') === 'bar' ? 'bar' : 'col';
        comboSecondaryType = 'line';
      } else {
        plotTag = 'lineChart';
        type = 'line';
        comboSecondaryType = 'col';
      }
    }
  }

  const title = readTitle(xml);
  const legend = findElement(xml, 'legend');
  const rawLegendPos = legend === undefined ? undefined : valOf(legend.body, 'legendPos');
  const legendPos =
    rawLegendPos !== undefined && VALID_LEGEND_POSITIONS.has(rawLegendPos as ChartLegendPosition)
      ? (rawLegendPos as ChartLegendPosition)
      : undefined;
  let series =
    plotTag === undefined ? [] : readSeries(body, plotTag, type === 'scatter' || type === 'bubble');
  if (comboSecondaryType !== undefined) {
    const secTag = comboSecondaryType === 'line' ? 'lineChart' : 'barChart';
    const secSeries = readSeries(body, secTag, false).map((s) => ({ ...s, secondaryAxis: true }));
    series = [...series, ...secSeries];
  }

  const plotElement = plotTag === undefined ? undefined : childElement(body, plotTag);

  if (
    type === undefined ||
    plotElement === undefined ||
    (comboSecondaryType === undefined && hasUnmodeledChartFeatures(plotElement, body, type, series))
  ) {
    return {
      id: nextChartId(),
      ...(type === undefined ? {} : { type }),
      showLegend: legend !== undefined,
      ...(legendPos === undefined ? {} : { legendPosition: legendPos }),
      ...(title === undefined ? {} : { title }),
      series,
      anchor,
      editable: false,
      rawXml: xml,
    };
  }

  const view3D = is3D && supportsView3D(type) ? readView3D(xml, type) : undefined;
  const radarFilled =
    type === 'radar' && valOf(childElement(body, 'radarChart') ?? '', 'radarStyle') === 'filled';
  const grouping = parseChartGrouping(plotElement, type).value;
  const showDataLabels = inspectDataLabels(plotElement) === 'showVal';
  const trendline = inspectTrendlines(plotElement) === 'linear';
  const catAx = childElement(body, 'catAx');
  const valAxes = childElements(body, 'valAx');
  const primaryValAx = type === 'scatter' || type === 'bubble' ? valAxes[1] : valAxes[0];
  const xAxisTitle = readAxisTitle(type === 'scatter' || type === 'bubble' ? valAxes[0] : catAx);
  const yAxisTitle = readAxisTitle(primaryValAx);
  const scale = readValueAxisScale(primaryValAx);

  return {
    id: nextChartId(),
    type,
    ...(grouping === undefined ? {} : { grouping }),
    ...(showDataLabels ? { showDataLabels: true } : {}),
    ...(trendline ? { trendline: true } : {}),
    ...(comboSecondaryType === undefined ? {} : { comboSecondaryType }),
    ...(xAxisTitle === undefined ? {} : { xAxisTitle }),
    ...(yAxisTitle === undefined ? {} : { yAxisTitle }),
    ...(scale.min === undefined ? {} : { yAxisMin: scale.min }),
    ...(scale.max === undefined ? {} : { yAxisMax: scale.max }),
    ...(scale.log === true ? { yAxisLog: true } : {}),
    showLegend: legend !== undefined,
    ...(legendPos === undefined ? {} : { legendPosition: legendPos }),
    ...(title === undefined ? {} : { title }),
    series,
    ...(view3D === undefined ? {} : { view3D }),
    ...(radarFilled ? { radarFilled: true } : {}),
    anchor,
    editable: true,
  };
}

function countElements(xml: string, tag: string): number {
  return xml.match(new RegExp(`<(?:\\w+:)?${tag}[\\s/>]`, 'g'))?.length ?? 0;
}

function readView3D(xml: string, type: ChartType): ChartView3DModel {
  const element = findElement(xml, 'view3D');
  const fallback = defaultView3D(type);
  if (element === undefined) return fallback;
  const num = (tag: string): number | undefined => {
    const raw = valOf(element.body, tag);
    const value = raw === undefined ? NaN : Number(raw);
    return Number.isFinite(value) ? value : undefined;
  };
  const rAngAx = valOf(element.body, 'rAngAx');
  const rotX = num('rotX');
  const rotY = num('rotY');
  const heightPercent = num('hPercent');
  const depthPercent = num('depthPercent');
  const perspective = num('perspective');
  return {
    ...(rotX === undefined ? {} : { rotX }),
    ...(rotY === undefined ? {} : { rotY }),
    ...(heightPercent === undefined ? {} : { heightPercent }),
    ...(depthPercent === undefined ? {} : { depthPercent }),
    ...(rAngAx === undefined ? {} : { rightAngleAxes: rAngAx === '1' || rAngAx === 'true' }),
    ...(perspective === undefined ? {} : { perspective }),
  };
}

/**
 * Reads the chart title from the direct `<c:title>` child of `<c:chart>`
 * (never an axis title inside `<c:catAx>`/`<c:valAx>`), concatenating all
 * `<a:t>` runs or falling back to `<c:strRef>`.
 */
function readTitle(xml: string): string | undefined {
  const chartEl = findElement(xml, 'chart');
  if (chartEl === undefined) return undefined;
  const chartXml = xml.slice(chartEl.start, chartEl.end);
  const titleChild = directChildren(chartXml).find((child) => child.name === 'title');
  if (titleChild === undefined) return undefined;
  const titleXml = chartXml.slice(titleChild.start, titleChild.end);
  const runs = childElements(titleXml, 't').map((entry) => {
    const el = findElement(entry, 't');
    return el === undefined ? '' : decodeText(el.body);
  });
  if (runs.length > 0) return runs.join('');
  const strRef = findElement(titleXml, 'strRef');
  if (strRef !== undefined) {
    const cached = findElement(strRef.body, 'v');
    if (cached !== undefined) return decodeText(cached.body);
    const formula = findElement(strRef.body, 'f');
    if (formula !== undefined) return decodeText(formula.body);
  }
  return undefined;
}

function readSeries(plotBody: string, plotTag: string, xy: boolean): ChartSeriesModel[] {
  const plot = findElement(plotBody, plotTag);
  if (plot === undefined) return [];
  return childElements(plot.body, 'ser').map((ser) => {
    const tx = findElement(ser, 'tx');
    const titleRef = tx === undefined ? undefined : formulaOf(tx.body, 'strRef');
    const titleLitEl = tx === undefined ? undefined : findElement(tx.body, 'v');
    const title =
      titleRef !== undefined
        ? titleRef
        : titleLitEl !== undefined
          ? decodeText(titleLitEl.body)
          : undefined;
    const categories = formulaOf(ser, 'cat') ?? formulaOf(ser, 'xVal');
    const values = formulaOf(ser, 'val') ?? formulaOf(ser, 'yVal') ?? '';
    const xValues = xy ? formulaOf(ser, 'xVal') : undefined;
    const sizes = xy ? formulaOf(ser, 'bubbleSize') : undefined;
    return {
      ...(title === undefined ? {} : { title }),
      ...(categories === undefined || xy ? {} : { categories }),
      ...(xValues === undefined ? {} : { xValues }),
      ...(sizes === undefined ? {} : { sizes }),
      values,
    };
  });
}

function formulaOf(xml: string, tag: string): string | undefined {
  const element = findElement(xml, tag);
  if (element === undefined) return undefined;
  const f = findElement(element.body, 'f');
  return f === undefined ? undefined : decodeText(f.body);
}

function valOf(xml: string, tag: string): string | undefined {
  const element = childElement(xml, tag);
  if (element === undefined) return undefined;
  return attributeOf(element, 'val');
}

function parseAnchor(xml: string): ChartAnchorModel {
  const from = readAnchorPoint(childElement(xml, 'from') ?? '');
  if (/^<(?:\w+:)?twoCellAnchor(?=[\s/>])/.test(xml)) {
    const to = readAnchorPoint(childElement(xml, 'to') ?? '');
    return { kind: 'twoCell', from, to };
  }
  const ext = childElement(xml, 'ext');
  const cx = Number(attributeOf(ext ?? '', 'cx') ?? 5_400_000);
  const cy = Number(attributeOf(ext ?? '', 'cy') ?? 2_743_200);
  return {
    kind: 'oneCell',
    from,
    ext: { cx: Number.isFinite(cx) ? cx : 5_400_000, cy: Number.isFinite(cy) ? cy : 2_743_200 },
  };
}

function readAnchorPoint(xml: string): ChartAnchorPoint {
  const num = (tag: string): number => {
    const el = findElement(xml, tag);
    const value = Number(el?.body ?? 0);
    return Number.isFinite(value) ? value : 0;
  };
  return { col: num('col'), row: num('row'), colOff: num('colOff'), rowOff: num('rowOff') };
}

function findChartRelationshipId(anchor: string): string | undefined {
  const chart = childElement(anchor, 'chart');
  return chart === undefined ? undefined : attributeOf(chart, 'r:id');
}

function serializeChartPart(chart: ChartModel): string {
  const type = chart.type ?? 'col';
  const title =
    chart.title === undefined || chart.title === ''
      ? ''
      : `<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:pPr><a:defRPr/></a:pPr><a:r><a:t>${escapeBody(chart.title)}</a:t></a:r></a:p></c:rich></c:tx></c:title>`;
  const legendPos =
    chart.legendPosition !== undefined && VALID_LEGEND_POSITIONS.has(chart.legendPosition)
      ? chart.legendPosition
      : 'r';
  const legend = chart.showLegend
    ? `<c:legend><c:legendPos val="${legendPos}"/></c:legend>`
    : '';
  const supportsTrendline =
    type === 'col' || type === 'bar' || type === 'line' || type === 'area' || type === 'scatter';
  const isCombo =
    chart.comboSecondaryType !== undefined &&
    (type === 'col' || type === 'line') &&
    chart.series.length >= 2;
  const primarySeriesList = isCombo
    ? chart.series.filter((entry, idx) =>
        chart.series.some((s) => s.secondaryAxis === true)
          ? entry.secondaryAxis !== true
          : idx < chart.series.length - 1,
      )
    : chart.series;
  const secondarySeriesList = isCombo
    ? chart.series.filter((entry) => !primarySeriesList.includes(entry))
    : [];

  const series = primarySeriesList
    .map((entry, index) => serializeSeries(entry, index, type, chart.trendline === true && supportsTrendline))
    .join('');
  const secondarySeries = secondarySeriesList
    .map((entry, idx) =>
      serializeSeries(
        entry,
        primarySeriesList.length + idx,
        chart.comboSecondaryType === 'line' ? 'line' : 'col',
        false,
      ),
    )
    .join('');
  const view3D = !isCombo && chart.view3D !== undefined && supportsView3D(type) ? chart.view3D : undefined;
  const plot = plotAreaXml(
    type,
    series,
    view3D !== undefined,
    chart.radarFilled === true,
    chart.grouping,
    chart.showDataLabels === true,
    {
      ...(chart.xAxisTitle === undefined ? {} : { xAxisTitle: chart.xAxisTitle }),
      ...(chart.yAxisTitle === undefined ? {} : { yAxisTitle: chart.yAxisTitle }),
      ...(chart.yAxisMin === undefined ? {} : { yAxisMin: chart.yAxisMin }),
      ...(chart.yAxisMax === undefined ? {} : { yAxisMax: chart.yAxisMax }),
      ...(chart.yAxisLog === true ? { yAxisLog: true } : {}),
      ...(isCombo && chart.comboSecondaryType !== undefined
        ? { comboSecondaryType: chart.comboSecondaryType, secondarySeries }
        : {}),
    },
  );
  const camera = view3D === undefined ? '' : view3DXml(view3D);
  const stamp = isCombo ? mainStamp() : '';
  return (
    `<c:chartSpace xmlns:c="${NS_CHART}" xmlns:a="${NS_A}" xmlns:r="${NS_R}">` +
    `<c:chart>${title}${camera}<c:plotArea>${plot}</c:plotArea>${legend}` +
    `<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>${stamp}</c:chartSpace>`
  );
}

function serializeSeries(series: ChartSeriesModel, index: number, type: ChartType, trendline: boolean): string {
  const title = seriesTitleXml(series.title);
  const tl = trendline ? '<c:trendline><c:trendlineType val="linear"/></c:trendline>' : '';
  if (type === 'bubble') {
    return (
      `<c:ser><c:idx val="${index}"/><c:order val="${index}"/>${title}<c:invertIfNegative val="0"/>` +
      `<c:xVal><c:numRef><c:f>${escapeBody(series.xValues ?? series.categories ?? series.values)}</c:f></c:numRef></c:xVal>` +
      `<c:yVal><c:numRef><c:f>${escapeBody(series.values)}</c:f></c:numRef></c:yVal>` +
      `<c:bubbleSize><c:numRef><c:f>${escapeBody(series.sizes ?? series.values)}</c:f></c:numRef></c:bubbleSize>` +
      `<c:bubble3D val="0"/></c:ser>`
    );
  }
  if (type === 'scatter') {
    return (
      `<c:ser><c:idx val="${index}"/><c:order val="${index}"/>${title}${tl}` +
      `<c:xVal><c:numRef><c:f>${escapeBody(series.xValues ?? series.categories ?? series.values)}</c:f></c:numRef></c:xVal>` +
      `<c:yVal><c:numRef><c:f>${escapeBody(series.values)}</c:f></c:numRef></c:yVal></c:ser>`
    );
  }
  const cat =
    series.categories === undefined
      ? ''
      : `<c:cat><c:strRef><c:f>${escapeBody(series.categories)}</c:f></c:strRef></c:cat>`;
  return (
    `<c:ser><c:idx val="${index}"/><c:order val="${index}"/>${title}${tl}${cat}` +
    `<c:val><c:numRef><c:f>${escapeBody(series.values)}</c:f></c:numRef></c:val></c:ser>`
  );
}

/** Matches a genuine qualified sheet!cell/range reference or an explicit A1:B2 range, never literals like `"S1"` or `"Q1: Ventes"`. */
const QUALIFIED_OR_RANGE_REF =
  /^(?:(?:'(?:[^']|'')+'|[\p{L}_][\p{L}\p{N}_.]*)!\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?|\$?[A-Za-z]{1,3}\$?\d+:\$?[A-Za-z]{1,3}\$?\d+)$/u;

function seriesTitleXml(title: string | undefined): string {
  if (title === undefined || title === '') return '';
  if (QUALIFIED_OR_RANGE_REF.test(title)) {
    return `<c:tx><c:strRef><c:f>${escapeBody(title)}</c:f></c:strRef></c:tx>`;
  }
  return `<c:tx><c:v>${escapeBody(title)}</c:v></c:tx>`;
}

function view3DXml(view: ChartView3DModel): string {
  const part = (tag: string, value: number | boolean | undefined): string =>
    value === undefined ? '' : `<c:${tag} val="${typeof value === 'boolean' ? (value ? 1 : 0) : Math.round(value)}"/>`;
  return (
    `<c:view3D>${part('rotX', view.rotX)}${part('hPercent', view.heightPercent)}${part('rotY', view.rotY)}` +
    `${part('depthPercent', view.depthPercent)}${part('rAngAx', view.rightAngleAxes)}` +
    `${part('perspective', view.perspective)}</c:view3D>`
  );
}

function plotAreaXml(
  type: ChartType,
  series: string,
  is3D: boolean,
  radarFilled: boolean,
  grouping?: ChartGrouping,
  showDataLabels = false,
  extras: {
    xAxisTitle?: string;
    yAxisTitle?: string;
    yAxisMin?: number;
    yAxisMax?: number;
    yAxisLog?: boolean;
    comboSecondaryType?: 'line' | 'col';
    secondarySeries?: string;
  } = {},
): string {
  const catPos = type === 'bar' ? 'l' : 'b';
  const valPos = type === 'bar' ? 'b' : 'l';
  const dLbls = showDataLabels ? '<c:dLbls><c:showVal val="1"/></c:dLbls>' : '';
  const barGrouping = grouping === 'stacked' || grouping === 'percentStacked' ? grouping : 'clustered';
  const lineGrouping = grouping === 'stacked' || grouping === 'percentStacked' ? grouping : 'standard';
  const valScaling =
    `<c:scaling>` +
    `${extras.yAxisLog === true ? '<c:logBase val="10"/>' : ''}` +
    `<c:orientation val="minMax"/>` +
    `${extras.yAxisMax !== undefined && Number.isFinite(extras.yAxisMax) ? `<c:max val="${extras.yAxisMax}"/>` : ''}` +
    `${extras.yAxisMin !== undefined && Number.isFinite(extras.yAxisMin) ? `<c:min val="${extras.yAxisMin}"/>` : ''}` +
    `</c:scaling>`;
  const xTitle = axisTitleXml(extras.xAxisTitle);
  const yTitle = axisTitleXml(extras.yAxisTitle);
  const axes =
    `<c:catAx><c:axId val="10"/><c:scaling><c:orientation val="minMax"/></c:scaling>` +
    `<c:axPos val="${catPos}"/>${xTitle}<c:crossAx val="100"/></c:catAx>` +
    `<c:valAx><c:axId val="100"/>${valScaling}` +
    `<c:axPos val="${valPos}"/><c:majorGridlines/>${yTitle}<c:crossAx val="10"/></c:valAx>`;
  const secondaryValAxis =
    `<c:valAx><c:axId val="200"/><c:scaling><c:orientation val="minMax"/></c:scaling>` +
    `<c:axPos val="r"/><c:crossAx val="10"/><c:crosses val="max"/></c:valAx>`;
  const seriesAxis =
    `<c:serAx><c:axId val="1000"/><c:scaling><c:orientation val="minMax"/></c:scaling>` +
    `<c:axPos val="b"/><c:crossAx val="100"/></c:serAx>`;
  const scatterAxes =
    `<c:valAx><c:axId val="10"/><c:scaling><c:orientation val="minMax"/></c:scaling>` +
    `<c:axPos val="b"/>${xTitle}<c:crossAx val="20"/></c:valAx>` +
    `<c:valAx><c:axId val="20"/>${valScaling}` +
    `<c:axPos val="l"/><c:majorGridlines/>${yTitle}<c:crossAx val="10"/></c:valAx>`;

  if (extras.comboSecondaryType !== undefined && extras.secondarySeries !== undefined && extras.secondarySeries !== '') {
    const primaryPlot =
      type === 'line'
        ? `<c:lineChart><c:grouping val="${lineGrouping}"/>${series}${dLbls}<c:axId val="10"/><c:axId val="100"/></c:lineChart>`
        : `<c:barChart><c:barDir val="col"/><c:grouping val="${barGrouping}"/>${series}${dLbls}<c:axId val="10"/><c:axId val="100"/></c:barChart>`;
    const secondaryPlot =
      extras.comboSecondaryType === 'line'
        ? `<c:lineChart><c:grouping val="standard"/>${extras.secondarySeries}<c:axId val="10"/><c:axId val="200"/></c:lineChart>`
        : `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>${extras.secondarySeries}<c:axId val="10"/><c:axId val="200"/></c:barChart>`;
    return `${primaryPlot}${secondaryPlot}${axes}${secondaryValAxis}`;
  }

  switch (type) {
    case 'col':
    case 'bar': {
      const barDir = `<c:barDir val="${type}"/>`;
      const overlap = barGrouping === 'clustered' ? '' : '<c:overlap val="100"/>';
      if (is3D) {
        return `<c:bar3DChart>${barDir}<c:grouping val="${barGrouping}"/><c:varyColors val="0"/>${series}${dLbls}<c:gapWidth val="150"/><c:shape val="box"/><c:axId val="10"/><c:axId val="100"/></c:bar3DChart>${axes}`;
      }
      return `<c:barChart>${barDir}<c:grouping val="${barGrouping}"/>${series}${dLbls}${overlap}<c:axId val="10"/><c:axId val="100"/></c:barChart>${axes}`;
    }
    case 'line':
      return is3D
        ? `<c:line3DChart><c:grouping val="${lineGrouping}"/><c:varyColors val="0"/>${series}${dLbls}<c:axId val="10"/><c:axId val="100"/><c:axId val="1000"/></c:line3DChart>${axes}${seriesAxis}`
        : `<c:lineChart><c:grouping val="${lineGrouping}"/>${series}${dLbls}<c:axId val="10"/><c:axId val="100"/></c:lineChart>${axes}`;
    case 'area':
      return is3D
        ? `<c:area3DChart><c:grouping val="${lineGrouping}"/><c:varyColors val="0"/>${series}${dLbls}<c:axId val="10"/><c:axId val="100"/><c:axId val="1000"/></c:area3DChart>${axes}${seriesAxis}`
        : `<c:areaChart><c:grouping val="${lineGrouping}"/>${series}${dLbls}<c:axId val="10"/><c:axId val="100"/></c:areaChart>${axes}`;
    case 'pie':
      return is3D
        ? `<c:pie3DChart><c:varyColors val="1"/>${series}${dLbls}</c:pie3DChart>`
        : `<c:pieChart><c:varyColors val="1"/>${series}${dLbls}</c:pieChart>`;
    case 'doughnut':
      return `<c:doughnutChart><c:varyColors val="1"/>${series}${dLbls}<c:holeSize val="50"/></c:doughnutChart>`;
    case 'scatter':
      return `<c:scatterChart><c:scatterStyle val="lineMarker"/>${series}${dLbls}<c:axId val="10"/><c:axId val="20"/></c:scatterChart>${scatterAxes}`;
    case 'radar':
      return `<c:radarChart><c:radarStyle val="${radarFilled ? 'filled' : 'marker'}"/><c:varyColors val="0"/>${series}${dLbls}<c:axId val="10"/><c:axId val="100"/></c:radarChart>${axes}`;
    case 'bubble':
      return `<c:bubbleChart><c:varyColors val="0"/>${series}${dLbls}<c:bubbleScale val="100"/><c:showNegBubbles val="0"/><c:axId val="10"/><c:axId val="20"/></c:bubbleChart>${scatterAxes}`;
    case 'surface':
      return is3D
        ? `<c:surface3DChart><c:wireframe val="0"/>${series}<c:axId val="10"/><c:axId val="100"/><c:axId val="1000"/></c:surface3DChart>${axes}${seriesAxis}`
        : `<c:surfaceChart><c:wireframe val="0"/>${series}<c:axId val="10"/><c:axId val="100"/><c:axId val="1000"/></c:surfaceChart>${axes}${seriesAxis}`;
  }
}

function serializeAnchor(anchor: ChartAnchorModel, relId: string, nameIndex: number): string {
  const frame =
    `<xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="${nameIndex}" name="Chart ${nameIndex}"/>` +
    `<xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm/><a:graphic><a:graphicData uri="${NS_CHART}">` +
    `<c:chart xmlns:c="${NS_CHART}" r:id="${relId}"/></a:graphicData></a:graphic></xdr:graphicFrame>`;
  const from = serializeAnchorPoint(anchor.from);
  if (anchor.kind === 'twoCell' && anchor.to !== undefined) {
    return `<xdr:twoCellAnchor><xdr:from>${from}</xdr:from><xdr:to>${serializeAnchorPoint(anchor.to)}</xdr:to>${frame}<xdr:clientData/></xdr:twoCellAnchor>`;
  }
  const cx = anchor.ext?.cx ?? 5_400_000;
  const cy = anchor.ext?.cy ?? 2_743_200;
  return (
    `<xdr:oneCellAnchor><xdr:from>${from}</xdr:from><xdr:ext cx="${cx}" cy="${cy}"/>${frame}` +
    `<xdr:clientData/></xdr:oneCellAnchor>`
  );
}

function serializeAnchorPoint(point: ChartAnchorPoint): string {
  return (
    `<xdr:col>${point.col}</xdr:col><xdr:colOff>${point.colOff}</xdr:colOff>` +
    `<xdr:row>${point.row}</xdr:row><xdr:rowOff>${point.rowOff}</xdr:rowOff>`
  );
}

function nextChartPartIndex(archive: Record<string, Uint8Array>, model: WorkbookModel): number {
  let max = 0;
  for (const name of [...Object.keys(archive), ...model.preservedParts.keys()]) {
    const match = /^xl\/charts\/chart(\d+)\.xml$/.exec(name);
    if (match !== null) max = Math.max(max, Number(match[1]));
  }
  return max + 1;
}

function nextDrawingPartIndex(archive: Record<string, Uint8Array>, model: WorkbookModel): number {
  let max = 0;
  for (const name of [...Object.keys(archive), ...model.preservedParts.keys()]) {
    const match = /^xl\/drawings\/drawing(\d+)\.xml$/.exec(name);
    if (match !== null) max = Math.max(max, Number(match[1]));
  }
  return max + 1;
}

/**
 * Ensures a `<wsDr>` attribute list declares the prefixes chart anchors use.
 */
function ensureDrawingNamespaces(attributes: string): string {
  let result = attributes;
  for (const [name, uri] of [
    ['xmlns:xdr', NS_DRAWING],
    ['xmlns:a', NS_A],
    ['xmlns:c', NS_CHART],
    ['xmlns:r', NS_R],
  ] as const) {
    if (!result.includes(`${name}=`)) result += ` ${name}="${uri}"`;
  }
  return result;
}
