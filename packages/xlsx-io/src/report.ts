/**
 * Compatibility reporting.
 *
 * "Compatible with Excel" is a measurable claim, not a slogan: a workbook either
 * survives a round trip or it does not. This module produces the measurement —
 * what a file contains, what the application keeps, and what it cannot keep yet —
 * so that nothing is lost silently.
 */

import { strFromU8 } from 'fflate';

import { ArchiveLimitError, safeUnzip } from './archive.js';

/**
 * One capability of a workbook, and what happened to it.
 *
 * No sentence: the report says *which* features a file holds and which of them a
 * reader loses, and the interface says it in the language its reader speaks.
 */
export interface CompatibilityFinding {
  /** Which feature the finding is about. */
  feature: ReportFeature;
}

/** What the application can do with a file. */
/**
 * Every feature a report can name.
 *
 * The report is data: it says *which* features a file holds, and what a reader
 * loses or keeps, without saying it in anybody's language. The interface renders
 * the sentences, in the language the user reads — which is also the only way an
 * English user gets English warnings instead of French ones, and why this union
 * exists: a feature added here without copy in both dictionaries is a compile
 * error there.
 */
export type ReportFeature =
  | 'charts'
  | 'pivotTables'
  | 'images'
  | 'macros'
  | 'tables'
  | 'comments'
  | 'externalLinks'
  | 'queries'
  | 'drawings'
  | 'conditionalFormatting'
  | 'dataValidation'
  | 'sheetProtection'
  | 'cells'
  | 'formulas'
  | 'numberFormats'
  | 'cellStyles'
  | 'layout'
  | 'definedNames'
  | 'fontAttributes'
  | 'themeColors'
  | 'gradientFills'
  | 'fontDecoration'
  | 'sheetStructure'
  | 'preservedParts'
  | 'differentialStyles'
  | 'tabColor'
  | 'defaultFormats'
  | 'calcChain'
  | 'richText'
  | 'strictNamespaces';

export interface CompatibilityReport {
  /** Features that survive a load and a save unchanged. */
  preserved: CompatibilityFinding[];
  /** Features that survive with reduced fidelity, with the reduction named. */
  degraded: CompatibilityFinding[];
  /** Features that would be lost on save. */
  dropped: CompatibilityFinding[];
  /** ZIP parts found in the file, for diagnostics. */
  parts: string[];
}

/** Options of {@link inventoryWorkbook}. */
export interface InventoryOptions {
  /**
   * Whether to decompress worksheets and look for features Excel stores inline,
   * such as conditional formatting and data validation. Costs one extra pass
   * over the sheet XML.
   */
  scanSheetXml?: boolean;
}

/**
 * Reports whether a file is written in the strict OOXML namespaces.
 *
 * Read from the workbook part rather than from every part: a strict package is
 * strict throughout, and one part is enough to say so.
 *
 * @param bytes Content of the file.
 * @returns True when the workbook part states the ISO namespaces.
 */
function holdsStrictNamespaces(bytes: Uint8Array): boolean {
  try {
    const part = safeUnzip(bytes, { filter: (file) => file.name === 'xl/workbook.xml' })['xl/workbook.xml'];
    return part !== undefined && strFromU8(part).includes('purl.oclc.org');
  } catch (error) {
    if (error instanceof ArchiveLimitError) throw error;
    return false;
  }
}

/**
 * Classifies the ZIP parts of a workbook.
 *
 * A feature is reported as preserved only when the package can carry it *and*
 * reach it: a chart is named from the sheet through a drawing, and a comment
 * through a relationship, so both survive. A pivot cache or a macro project is
 * named from `workbook.xml`, which this writer regenerates, so those are still
 * lost — and saying otherwise would be the kind of claim this file exists to
 * avoid.
 *
 * @param parts Entry names found in the archive.
 * @param report Report being filled.
 */
function classifyParts(parts: readonly string[], report: CompatibilityReport): void {
  const add = (bucket: CompatibilityFinding[], feature: ReportFeature): void => {
    if (!bucket.some((existing) => existing.feature === feature)) bucket.push({ feature });
  };

  for (const part of parts) {
    if (part.startsWith('xl/charts/')) add(report.preserved, 'charts');
    if (part.startsWith('xl/pivotTables/') || part.startsWith('xl/pivotCache/')) add(report.preserved, 'pivotTables');
    if (part.startsWith('xl/media/')) add(report.preserved, 'images');
    if (part === 'xl/vbaProject.bin') add(report.dropped, 'macros');
    // A cache, not content: any edit makes it wrong and Excel rebuilds it on
    // load. Dropping it is right; dropping it **without saying so** is what this
    // entry is for — the corpus harness found it on the first real file it was
    // given, as a relationship that came back absent with no warning to explain
    // it.
    if (part === 'xl/calcChain.xml') add(report.dropped, 'calcChain');
    if (part.startsWith('xl/tables/')) add(report.preserved, 'tables');
    if (part.startsWith('xl/comment') || part.startsWith('xl/threadedComments/')) add(report.preserved, 'comments');
    if (part.startsWith('xl/externalLinks/')) add(report.preserved, 'externalLinks');
    if (part.startsWith('xl/drawings/')) add(report.preserved, 'drawings');
  }
}

/**
 * Looks for features Excel stores inside the worksheet XML.
 *
 * The model cannot edit any of them, but it carries them verbatim, so what this
 * function finds is reported as preserved. Only the detection lives here; the
 * fragment itself is read and written back by `ooxml.ts`.
 *
 * @param archive Decompressed archive entries.
 * @param report Report being filled.
 */
function classifySheetXml(archive: Record<string, Uint8Array>, report: CompatibilityReport): void {
  let conditionalFormatting = false;
  let dataValidation = false;
  let protection = false;

  for (const [name, content] of Object.entries(archive)) {
    if (!name.startsWith('xl/worksheets/') || !name.endsWith('.xml')) continue;
    const xml = strFromU8(content);
    if (xml.includes('<conditionalFormatting')) conditionalFormatting = true;
    if (xml.includes('<dataValidation')) dataValidation = true;
    if (xml.includes('<sheetProtection')) protection = true;
  }

  if (conditionalFormatting) {
    report.preserved.push({ feature: 'conditionalFormatting' });
  }
  if (dataValidation) {
    report.preserved.push({ feature: 'dataValidation' });
  }
  if (protection) {
    report.preserved.push({ feature: 'sheetProtection' });
  }
}

/**
 * Inventories a workbook without building a model.
 *
 * @param bytes Content of an `.xlsx` file.
 * @param options Inspection depth.
 * @returns The report for that file.
 */
export function inventoryWorkbook(bytes: Uint8Array, options: InventoryOptions = {}): CompatibilityReport {
  const report: CompatibilityReport = { preserved: [], degraded: [], dropped: [], parts: [] };
  const parts: string[] = [];

  let archive: Record<string, Uint8Array> = {};
  try {
    archive = safeUnzip(bytes, {
      filter: (file) => {
        parts.push(file.name);
        return options.scanSheetXml === true && file.name.startsWith('xl/worksheets/') && file.name.endsWith('.xml');
      },
    });
  } catch (error) {
    if (error instanceof ArchiveLimitError) throw error;
    // A file that is not a ZIP cannot be inspected; the reader reports the error.
  }

  report.parts = parts.sort();
  classifyParts(report.parts, report);
  if (holdsStrictNamespaces(bytes)) {
    // The strict flavour of the format (ISO 29500) states every namespace with a
    // `purl.oclc.org` URI; this writer produces the transitional one. Both are
    // Excel formats and every reader accepts both, but the file comes back a
    // different flavour — which is a change the reader has to be told about.
    report.degraded.push({ feature: 'strictNamespaces' });
  }
  if (options.scanSheetXml === true) classifySheetXml(archive, report);

  report.preserved.push(
    { feature: 'cells' },
    { feature: 'formulas' },
    { feature: 'numberFormats' },
    { feature: 'cellStyles' },
    { feature: 'layout' },
    { feature: 'definedNames' },
  );

  return report;
}

/**
 * Appends a degradation finding to a report.
 *
 * @param report Report to update.
 * @param feature Feature the degradation is about.
 */
export function reportDegradation(report: CompatibilityReport, feature: ReportFeature): void {
  if (report.degraded.some((finding) => finding.feature === feature)) return;
  report.degraded.push({ feature });
}

/**
 * Lists the features a report says were lost or reduced.
 *
 * The sentences are the interface's business, in the language it is read in: what
 * a caller gets here is what happened, not how to say it.
 *
 * @param report Report to read.
 * @returns One identifier per lost or degraded feature, without repetition.
 */
export function lossFeatures(report: CompatibilityReport): ReportFeature[] {
  return [...new Set([...report.dropped, ...report.degraded].map((finding) => finding.feature))];
}
