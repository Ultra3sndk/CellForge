/**
 * DrawingML charts: read from a package into the model, write back as real Excel
 * chart parts that openpyxl, LibreOffice, and Excel can open.
 *
 * Supported kinds (column, bar, line, pie, doughnut, area, scatter) are edited
 * through {@link ChartModel}. Unsupported kinds keep their chart part verbatim
 * and are rewritten byte for byte — the same fidelity rule as a preserved entry.
 */

import { strFromU8, strToU8, zipSync } from 'fflate';

import {
  nextChartId,
  type ChartAnchorModel,
  type ChartAnchorPoint,
  type ChartLegendPosition,
  type ChartModel,
  type ChartSeriesModel,
  type ChartType,
  type WorkbookModel,
} from '@cellforge/model';

import { safeUnzip } from './archive.js';
import {
  attributeOf,
  childElement,
  childElements,
  decodeText,
  escapeText,
  findElement,
} from './xml-text.js';

const NS_CHART = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const NS_DRAWING = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NS_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const REL_CHART = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart';
const REL_DRAWING = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing';
const CT_CHART = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml';
const CT_DRAWING = 'application/vnd.openxmlformats-officedocument.drawing+xml';

/** Plot elements that map to an editable chart kind. */
const PLOT_TO_TYPE: Record<string, ChartType | ((barDir: string | undefined) => ChartType)> = {
  barChart: (barDir) => (barDir === 'bar' ? 'bar' : 'col'),
  lineChart: 'line',
  pieChart: 'pie',
  doughnutChart: 'doughnut',
  areaChart: 'area',
  scatterChart: 'scatter',
};

/**
 * Lifts charts out of preserved archive parts into {@link SheetModel.charts}.
 *
 * Chart parts that were modelled are removed from `preservedParts` so the writer
 * regenerates them; non-chart drawing content stays carried as before.
 *
 * @param model Workbook built from a file.
 */
export function extractCharts(model: WorkbookModel): void {
  for (const sheet of model.sheets) {
    // Only spreadsheet drawings (`drawingN.xml`), never VML leftovers
    // (`vmlDrawingN.vml`) that also live under `xl/drawings/`.
    const drawingRel = (sheet.preservedRelationships ?? []).find(
      (entry) => entry.partName !== undefined && /\/drawing\d+\.xml$/.test(entry.partName),
    );
    if (drawingRel?.partName === undefined) continue;
    const drawingPartName = drawingRel.partName;
    const drawingPart = model.preservedParts.get(drawingPartName);
    if (drawingPart === undefined) continue;

    const drawingXml = strFromU8(drawingPart);
    const relsName = relationshipsPartOf(drawingPartName);
    const relsPart = model.preservedParts.get(relsName);
    const relById = new Map<string, string>();
    if (relsPart !== undefined) {
      for (const rel of childElements(strFromU8(relsPart), 'Relationship')) {
        const id = attributeOf(rel, 'Id');
        const target = attributeOf(rel, 'Target');
        if (id === undefined || target === undefined) continue;
        const resolved = resolveRelationshipTarget(drawingPartName, target);
        if (resolved !== undefined) relById.set(id, resolved);
      }
    }

    const charts: ChartModel[] = [];
    const keptAnchors: string[] = [];
    const consumedChartParts = new Set<string>();

    for (const anchor of [
      ...childElements(drawingXml, 'twoCellAnchor'),
      ...childElements(drawingXml, 'oneCellAnchor'),
      ...childElements(drawingXml, 'absoluteAnchor'),
    ]) {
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
      const parsed = parseChartPart(chartXml, parseAnchor(anchor));
      charts.push(parsed);
      consumedChartParts.add(chartPart);
    }

    if (charts.length === 0) continue;
    sheet.charts = [...(sheet.charts ?? []), ...charts];

    for (const part of consumedChartParts) {
      model.preservedParts.delete(part);
      stripContentType(model, part);
      // Chart style / colors companions, when present, travel with the chart.
      for (const name of [...model.preservedParts.keys()]) {
        if (name.startsWith(part.replace(/\.xml$/, '')) && name !== part) {
          model.preservedParts.delete(name);
          stripContentType(model, name);
        }
      }
      const chartRels = `xl/charts/_rels/${part.slice(part.lastIndexOf('/') + 1)}.rels`;
      if (model.preservedParts.has(chartRels)) {
        model.preservedParts.delete(chartRels);
        stripContentType(model, chartRels);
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
      // Drop the sheet-level <drawing/> element that named the part we removed.
      const drawings = sheet.preservedElements.get('drawing');
      if (drawings !== undefined) {
        sheet.preservedElements.delete('drawing');
      }
    } else {
      // Canonical namespaces (including `c` for chart anchors on the next save)
      // so the stripped media-only part stays byte-stable across round trips.
      const body = keptAnchors.join('');
      model.preservedParts.set(
        drawingPartName,
        strToU8(
          `<xdr:wsDr xmlns:xdr="${NS_DRAWING}" xmlns:a="${NS_A}" xmlns:c="${NS_CHART}" xmlns:r="${NS_R}">${body}</xdr:wsDr>`,
        ),
      );
      // Keep only relationships that still point at a carried part.
      if (relsPart !== undefined) {
        const keptRels = childElements(strFromU8(relsPart), 'Relationship').filter((rel) => {
          const target = attributeOf(rel, 'Target');
          if (target === undefined) return false;
          const resolved = resolveRelationshipTarget(drawingPartName, target);
          return resolved !== undefined && model.preservedParts.has(resolved);
        });
        if (keptRels.length === 0) {
          model.preservedParts.delete(relsName);
        } else {
          model.preservedParts.set(
            relsName,
            strToU8(
              `<Relationships xmlns="${NS_REL}">${keptRels.join('')}</Relationships>`,
            ),
          );
        }
      }
    }
  }
}

/**
 * Writes modelled charts into an archive the library just produced.
 *
 * @param bytes Archive from the writer (already patched for styles and parts).
 * @param model Workbook that may hold charts.
 * @returns Patched bytes, or the input when there is nothing to write.
 */
export function applyCharts(bytes: Uint8Array, model: WorkbookModel): Uint8Array {
  const sheetsWithCharts = model.sheets.filter((sheet) => (sheet.charts?.length ?? 0) > 0);
  if (sheetsWithCharts.length === 0) return bytes;

  let archive: Record<string, Uint8Array>;
  try {
    archive = safeUnzip(bytes);
  } catch {
    return bytes;
  }

  const partPaths = sheetPartPaths(archive);
  let chartIndex = nextChartPartIndex(archive, model);
  let drawingIndex = nextDrawingPartIndex(archive, model);

  for (let sheetIndex = 0; sheetIndex < model.sheets.length; sheetIndex += 1) {
    const sheet = model.sheets[sheetIndex]!;
    const charts = sheet.charts;
    if (charts === undefined || charts.length === 0) continue;
    const sheetPart = partPaths[sheetIndex];
    if (sheetPart === undefined) continue;

    const chartRels: string[] = [];
    const chartAnchors: string[] = [];
    const mediaAnchors: string[] = [];
    const mediaRels: string[] = [];

    // Non-chart anchors (images, shapes) may already sit in a carried drawing
    // that the hybrid patch copied into this archive — keep them. Reuse that
    // part's name so Content_Types does not keep a declaration for a part we
    // deleted (the corpus audit caught drawing1.xml left declared after a rename).
    const existingDrawing = findSheetDrawing(archive, sheetPart);
    let drawingPartName: string;
    if (existingDrawing !== undefined) {
      drawingPartName = existingDrawing.part;
      const carriedXml = strFromU8(archive[existingDrawing.part]!);
      for (const anchor of [
        ...childElements(carriedXml, 'twoCellAnchor'),
        ...childElements(carriedXml, 'oneCellAnchor'),
        ...childElements(carriedXml, 'absoluteAnchor'),
      ]) {
        if (findChartRelationshipId(anchor) === undefined) mediaAnchors.push(anchor);
      }
      const carriedRels = archive[relationshipsPartOf(existingDrawing.part)];
      if (carriedRels !== undefined) {
        for (const rel of childElements(strFromU8(carriedRels), 'Relationship')) {
          const type = attributeOf(rel, 'Type') ?? '';
          if (type.includes('/chart')) continue;
          mediaRels.push(rel);
        }
      }
      delete archive[existingDrawing.part];
      delete archive[relationshipsPartOf(existingDrawing.part)];
    } else {
      drawingPartName = `xl/drawings/drawing${drawingIndex}.xml`;
      drawingIndex += 1;
    }
    const drawingRelsName = relationshipsPartOf(drawingPartName);

    // Keep media relationship ids and anchors byte-stable: rewriting them made
    // the stripped drawing in preservedParts drift in size every round trip, which
    // the corpus harness correctly reported as a silent loss. Chart ids continue
    // after the highest media rId so they cannot collide.
    let maxMediaId = 0;
    for (const rel of mediaRels) {
      const id = attributeOf(rel, 'Id');
      const match = id === undefined ? null : /^rId(\d+)$/.exec(id);
      if (match !== null) maxMediaId = Math.max(maxMediaId, Number(match[1]));
    }
    charts.forEach((chart, index) => {
      const chartPart = `xl/charts/chart${chartIndex}.xml`;
      chartIndex += 1;
      const relId = `rId${maxMediaId + index + 1}`;
      archive[chartPart] = strToU8(
        chart.editable ? serializeChartPart(chart) : (chart.rawXml ?? serializeChartPart(chart)),
      );
      const chartFile = chartPart.slice(chartPart.lastIndexOf('/') + 1);
      chartRels.push(
        `<Relationship Id="${relId}" Type="${REL_CHART}" Target="../charts/${chartFile}"/>`,
      );
      chartAnchors.push(serializeAnchor(chart.anchor, relId, maxMediaId + index + 1));
    });

    // Splice chart anchors into the carried drawing when the model still holds
    // the stripped remainder: that keeps non-chart XML byte-identical across
    // round trips. Rebuild only when there was no remainder to preserve.
    const carried = model.preservedParts.get(drawingPartName);
    const carriedRoot = carried === undefined ? undefined : findElement(strFromU8(carried), 'wsDr');
    if (carried !== undefined && carriedRoot !== undefined) {
      // Chart anchors are serialized with the `xdr:` / `c:` / `r:` prefixes; a
      // carried root that only declared the default spreadsheetDrawing namespace
      // would then be invalid XML (openpyxl: "unbound prefix").
      const attributes = ensureDrawingNamespaces(carriedRoot.attributes);
      archive[drawingPartName] = strToU8(
        `${strFromU8(carried).slice(0, carriedRoot.start)}` +
          `<xdr:wsDr${attributes}>${carriedRoot.body}${chartAnchors.join('')}</xdr:wsDr>` +
          `${strFromU8(carried).slice(carriedRoot.end)}`,
      );
    } else {
      archive[drawingPartName] = strToU8(
        `<xdr:wsDr xmlns:xdr="${NS_DRAWING}" xmlns:a="${NS_A}" xmlns:c="${NS_CHART}" xmlns:r="${NS_R}">` +
          `${[...mediaAnchors, ...chartAnchors].join('')}</xdr:wsDr>`,
      );
    }
    archive[drawingRelsName] = strToU8(
      `<Relationships xmlns="${NS_REL}">${[...mediaRels, ...chartRels].join('')}</Relationships>`,
    );

    // Point the sheet at the drawing; drop any previous drawing element first.
    let sheetXml = strFromU8(archive[sheetPart]!);
    sheetXml = sheetXml
      .replace(/<(?:\w+:)?drawing\b[^>]*\/>/g, '')
      .replace(/<(?:\w+:)?drawing\b[^>]*>[\s\S]*?<\/(?:\w+:)?drawing\s*>/g, '');
    if (!/\bxmlns:r=/.test(sheetXml)) {
      sheetXml = sheetXml.replace(/<(\w+:)?worksheet\b/, `<$1worksheet xmlns:r="${NS_R}"`);
    }
    const drawingElement = `<drawing r:id="cfc${sheetIndex + 1}"/>`;
    const closing = sheetXml.lastIndexOf('</');
    archive[sheetPart] = strToU8(
      closing < 0 ? `${sheetXml}${drawingElement}` : `${sheetXml.slice(0, closing)}${drawingElement}${sheetXml.slice(closing)}`,
    );

    const sheetRelsName = relationshipsPartOf(sheetPart);
    const drawingFile = drawingPartName.slice(drawingPartName.lastIndexOf('/') + 1);
    const drawingRelationship =
      `<Relationship Id="cfc${sheetIndex + 1}" Type="${REL_DRAWING}" Target="../drawings/${drawingFile}"/>`;
    const existingRels = archive[sheetRelsName];
    if (existingRels === undefined) {
      archive[sheetRelsName] = strToU8(
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
          `<Relationships xmlns="${NS_REL}">${drawingRelationship}</Relationships>`,
      );
    } else {
      let relsXml = strFromU8(existingRels);
      // Drop previous drawing relationships for this sheet (ours or restored).
      // Keep VML (`vmlDrawing`) relationships — they use a different Type.
      relsXml = relsXml.replace(
        new RegExp(`<Relationship[^>]*Type="${REL_DRAWING.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}"[^>]*/>`, 'g'),
        '',
      );
      const end = relsXml.lastIndexOf('</Relationships>');
      archive[sheetRelsName] = strToU8(
        end < 0 ? relsXml : `${relsXml.slice(0, end)}${drawingRelationship}${relsXml.slice(end)}`,
      );
    }

    ensureContentType(archive, drawingPartName, CT_DRAWING);
  }

  for (const name of Object.keys(archive)) {
    if (/^xl\/charts\/chart\d+\.xml$/.test(name)) ensureContentType(archive, name, CT_CHART);
  }

  return zipSync(archive, { level: 6 });
}

/**
 * Finds the drawing part a sheet already names, if any.
 *
 * @param archive Package being written.
 * @param sheetPart Worksheet part path.
 * @returns The drawing part name and the relationship id, when present.
 */
function findSheetDrawing(
  archive: Record<string, Uint8Array>,
  sheetPart: string,
): { part: string; id: string } | undefined {
  const rels = archive[relationshipsPartOf(sheetPart)];
  if (rels === undefined) return undefined;
  for (const rel of childElements(strFromU8(rels), 'Relationship')) {
    const type = attributeOf(rel, 'Type') ?? '';
    if (!type.endsWith('/drawing')) continue;
    const target = attributeOf(rel, 'Target');
    const id = attributeOf(rel, 'Id');
    if (target === undefined || id === undefined) continue;
    const part = resolveRelationshipTarget(sheetPart, target);
    if (part !== undefined && archive[part] !== undefined) return { part, id };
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

function parseChartPart(xml: string, anchor: ChartAnchorModel): ChartModel {
  const plot = findElement(xml, 'plotArea');
  const body = plot?.body ?? '';
  let type: ChartType | undefined;
  let plotTag: string | undefined;
  for (const [tag, mapped] of Object.entries(PLOT_TO_TYPE)) {
    if (findElement(body, tag) !== undefined) {
      plotTag = tag;
      type = typeof mapped === 'function' ? mapped(valOf(childElement(body, tag) ?? '', 'barDir')) : mapped;
      break;
    }
  }

  const title = readTitle(xml);
  const legend = findElement(xml, 'legend');
  const legendPos = legend === undefined ? undefined : (valOf(legend.body, 'legendPos') as ChartLegendPosition | undefined);
  const series = plotTag === undefined ? [] : readSeries(body, plotTag, type === 'scatter');

  if (type === undefined) {
    return {
      id: nextChartId(),
      showLegend: legend !== undefined,
      ...(legendPos === undefined ? {} : { legendPosition: legendPos }),
      ...(title === undefined ? {} : { title }),
      series,
      anchor,
      editable: false,
      rawXml: xml,
    };
  }

  return {
    id: nextChartId(),
    type,
    showLegend: legend !== undefined,
    ...(legendPos === undefined ? {} : { legendPosition: legendPos }),
    ...(title === undefined ? {} : { title }),
    series,
    anchor,
    editable: true,
  };
}

function readTitle(xml: string): string | undefined {
  const title = findElement(xml, 'title');
  if (title === undefined) return undefined;
  const text = title.body.match(/<(?:\w+:)?t\b[^>]*>([^<]*)<\/(?:\w+:)?t\s*>/);
  return text?.[1] === undefined ? undefined : decodeText(text[1]);
}

function readSeries(plotBody: string, plotTag: string, scatter: boolean): ChartSeriesModel[] {
  const plot = findElement(plotBody, plotTag);
  if (plot === undefined) return [];
  return childElements(plot.body, 'ser').map((ser) => {
    const titleRef = formulaOf(ser, 'tx');
    const titleLit = ser.match(/<(?:\w+:)?tx\b[^>]*>[\s\S]*?<(?:\w+:)?v\b[^>]*>([^<]*)<\/(?:\w+:)?v\s*>/);
    const categories = formulaOf(ser, 'cat') ?? formulaOf(ser, 'xVal');
    const values = formulaOf(ser, 'val') ?? formulaOf(ser, 'yVal') ?? '';
    const xValues = scatter ? formulaOf(ser, 'xVal') : undefined;
    return {
      ...(titleLit?.[1] !== undefined
        ? { title: decodeText(titleLit[1]) }
        : titleRef === undefined
          ? {}
          : { title: titleRef }),
      ...(categories === undefined || scatter ? {} : { categories }),
      ...(xValues === undefined ? {} : { xValues }),
      values,
    };
  });
}

function formulaOf(xml: string, tag: string): string | undefined {
  const element = findElement(xml, tag);
  if (element === undefined) return undefined;
  const f = element.body.match(/<(?:\w+:)?f\b[^>]*>([^<]*)<\/(?:\w+:)?f\s*>/);
  return f?.[1] === undefined ? undefined : decodeText(f[1]);
}

function valOf(xml: string, tag: string): string | undefined {
  const element = childElement(xml, tag);
  if (element === undefined) return undefined;
  return attributeOf(element, 'val');
}

function parseAnchor(xml: string): ChartAnchorModel {
  const from = readAnchorPoint(childElement(xml, 'from') ?? '');
  if (xml.includes('twoCellAnchor')) {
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
    const match = xml.match(new RegExp(`<(?:\\w+:)?${tag}\\b[^>]*>([^<]*)</(?:\\w+:)?${tag}\\s*>`));
    const value = Number(match?.[1] ?? 0);
    return Number.isFinite(value) ? value : 0;
  };
  return { col: num('col'), row: num('row'), colOff: num('colOff'), rowOff: num('rowOff') };
}

function findChartRelationshipId(anchor: string): string | undefined {
  const match = anchor.match(/<(?:\w+:)?chart\b[^>]*\br:id="([^"]+)"/);
  return match?.[1];
}

function serializeChartPart(chart: ChartModel): string {
  const type = chart.type ?? 'col';
  const title = chart.title === undefined || chart.title === ''
    ? ''
    : `<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:pPr><a:defRPr/></a:pPr><a:r><a:t>${escapeText(chart.title)}</a:t></a:r></a:p></c:rich></c:tx></c:title>`;
  const legend = chart.showLegend
    ? `<c:legend><c:legendPos val="${chart.legendPosition ?? 'r'}"/></c:legend>`
    : '';
  const series = chart.series.map((entry, index) => serializeSeries(entry, index, type)).join('');
  const plot = plotAreaXml(type, series);
  return (
    `<c:chartSpace xmlns:c="${NS_CHART}" xmlns:a="${NS_A}" xmlns:r="${NS_R}">` +
    `<c:chart>${title}<c:plotArea>${plot}</c:plotArea>${legend}` +
    `<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart></c:chartSpace>`
  );
}

function serializeSeries(series: ChartSeriesModel, index: number, type: ChartType): string {
  const title = seriesTitleXml(series.title);
  if (type === 'scatter') {
    return (
      `<c:ser><c:idx val="${index}"/><c:order val="${index}"/>${title}` +
      `<c:xVal><c:numRef><c:f>${escapeText(series.xValues ?? series.categories ?? series.values)}</c:f></c:numRef></c:xVal>` +
      `<c:yVal><c:numRef><c:f>${escapeText(series.values)}</c:f></c:numRef></c:yVal></c:ser>`
    );
  }
  const cat =
    series.categories === undefined
      ? ''
      : `<c:cat><c:strRef><c:f>${escapeText(series.categories)}</c:f></c:strRef></c:cat>`;
  return (
    `<c:ser><c:idx val="${index}"/><c:order val="${index}"/>${title}${cat}` +
    `<c:val><c:numRef><c:f>${escapeText(series.values)}</c:f></c:numRef></c:val></c:ser>`
  );
}

function seriesTitleXml(title: string | undefined): string {
  if (title === undefined || title === '') return '';
  // A formula reference (contains `!` or looks like a range) vs a literal.
  if (/[!$:]|^[A-Za-z]+\$?\d/.test(title) && /[A-Za-z]\$?\d/.test(title)) {
    return `<c:tx><c:strRef><c:f>${escapeText(title)}</c:f></c:strRef></c:tx>`;
  }
  return `<c:tx><c:v>${escapeText(title)}</c:v></c:tx>`;
}

function plotAreaXml(type: ChartType, series: string): string {
  const axes =
    `<c:catAx><c:axId val="10"/><c:scaling><c:orientation val="minMax"/></c:scaling>` +
    `<c:axPos val="b"/><c:crossAx val="100"/></c:catAx>` +
    `<c:valAx><c:axId val="100"/><c:scaling><c:orientation val="minMax"/></c:scaling>` +
    `<c:axPos val="l"/><c:majorGridlines/><c:crossAx val="10"/></c:valAx>`;
  const scatterAxes =
    `<c:valAx><c:axId val="10"/><c:scaling><c:orientation val="minMax"/></c:scaling>` +
    `<c:axPos val="b"/><c:crossAx val="20"/></c:valAx>` +
    `<c:valAx><c:axId val="20"/><c:scaling><c:orientation val="minMax"/></c:scaling>` +
    `<c:axPos val="l"/><c:majorGridlines/><c:crossAx val="10"/></c:valAx>`;

  switch (type) {
    case 'col':
      return `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>${series}<c:axId val="10"/><c:axId val="100"/></c:barChart>${axes}`;
    case 'bar':
      return `<c:barChart><c:barDir val="bar"/><c:grouping val="clustered"/>${series}<c:axId val="10"/><c:axId val="100"/></c:barChart>${axes}`;
    case 'line':
      return `<c:lineChart><c:grouping val="standard"/>${series}<c:axId val="10"/><c:axId val="100"/></c:lineChart>${axes}`;
    case 'area':
      return `<c:areaChart><c:grouping val="standard"/>${series}<c:axId val="10"/><c:axId val="100"/></c:areaChart>${axes}`;
    case 'pie':
      return `<c:pieChart><c:varyColors val="1"/>${series}</c:pieChart>`;
    case 'doughnut':
      return `<c:doughnutChart><c:varyColors val="1"/>${series}<c:holeSize val="50"/></c:doughnutChart>`;
    case 'scatter':
      return `<c:scatterChart><c:scatterStyle val="lineMarker"/>${series}<c:axId val="10"/><c:axId val="20"/></c:scatterChart>${scatterAxes}`;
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

function ensureContentType(archive: Record<string, Uint8Array>, partName: string, contentType: string): void {
  const typesName = '[Content_Types].xml';
  const types = archive[typesName];
  if (types === undefined) return;
  let xml = strFromU8(types);
  const partPath = `/${partName}`;
  if (xml.includes(`PartName="${partPath}"`)) return;
  const override = `<Override PartName="${partPath}" ContentType="${contentType}"/>`;
  const closing = xml.lastIndexOf('</Types>');
  if (closing < 0) return;
  archive[typesName] = strToU8(`${xml.slice(0, closing)}${override}${xml.slice(closing)}`);
}

function relationshipsPartOf(partName: string): string {
  const slash = partName.lastIndexOf('/');
  return `${partName.slice(0, slash)}/_rels/${partName.slice(slash + 1)}.rels`;
}

function resolveRelationshipTarget(fromPart: string, target: string): string | undefined {
  if (/^[a-zA-Z][a-zA-Z0-9+.-]*:/.test(target)) return undefined;
  if (target.startsWith('/')) return target.replace(/^\/+/, '');
  const folder = fromPart.slice(0, fromPart.lastIndexOf('/'));
  const resolved: string[] = [];
  for (const segment of `${folder}/${target}`.split('/')) {
    if (segment === '' || segment === '.') continue;
    if (segment === '..') resolved.pop();
    else resolved.push(segment);
  }
  return resolved.join('/');
}

function sheetPartPaths(archive: Record<string, Uint8Array>): (string | undefined)[] {
  const workbookRels = archive['xl/_rels/workbook.xml.rels'];
  if (workbookRels === undefined) return [];
  const paths: (string | undefined)[] = [];
  for (const rel of childElements(strFromU8(workbookRels), 'Relationship')) {
    const type = attributeOf(rel, 'Type') ?? '';
    if (!type.endsWith('/worksheet')) continue;
    const target = attributeOf(rel, 'Target');
    paths.push(target === undefined ? undefined : resolveRelationshipTarget('xl/workbook.xml', target));
  }
  return paths;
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
 * Drops a content-type Override for a part that is no longer carried.
 *
 * Leaving the declaration behind made the corpus harness report a silent loss
 * the moment the part was lifted into {@link SheetModel.charts}.
 *
 * @param model Workbook whose preserved content types are edited.
 * @param partName Package path of the removed part.
 */
function stripContentType(model: WorkbookModel, partName: string): void {
  const types = model.preservedContentTypes;
  if (types === undefined) return;
  const partPath = `/${partName.replace(/^\/+/, '')}`;
  const next = types.replace(
    new RegExp(`<Override\\b[^>]*PartName="${partPath.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}"[^>]*/>`, 'g'),
    '',
  );
  if (next !== types) model.preservedContentTypes = next;
}

/**
 * Ensures a `<wsDr>` attribute list declares the prefixes chart anchors use.
 *
 * @param attributes Existing attribute text of the root.
 * @returns Attributes with any missing namespace declarations appended.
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
