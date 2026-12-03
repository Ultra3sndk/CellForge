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

/** Namespace URI used to identify CellForge query definitions in `customXml`. */
const QUERIES_XML_MARKER = 'urn:cellforge:queries:1';

/** Parts carrying VBA macro code or signatures, dropped because `.xlsx` is macro-free. */
const MACRO_PARTS = new Set(['xl/vbaProject.bin', 'xl/vbaData.xml', 'xl/vbaProjectSignature.bin']);

/** Patterns detecting worksheet-inline features with or without namespace prefixes. */
const CONDITIONAL_FORMATTING_TAG = /<(?:\w+:)?conditionalFormatting(?=[\s/>])/;
const DATA_VALIDATION_TAG = /<(?:\w+:)?dataValidation(?=[\s/>])/;
const SHEET_PROTECTION_TAG = /<(?:\w+:)?sheetProtection(?=[\s/>])/;

/**
 * Reports whether a workbook part uses strict OOXML namespaces (`purl.oclc.org`).
 *
 * @param workbookXml Bytes of `xl/workbook.xml`, when present.
 * @returns True when the workbook part states the ISO strict namespaces.
 */
function holdsStrictNamespaces(workbookXml: Uint8Array | undefined): boolean {
  return workbookXml !== undefined && strFromU8(workbookXml).includes('purl.oclc.org');
}

/**
 * Classifies the ZIP parts of a workbook.
 *
 * @param parts Entry names found in the archive.
 * @param archive Decompressed parts (at least `xl/workbook.xml` and `customXml/item*.xml`).
 * @param report Report being filled.
 */
function classifyParts(
  parts: readonly string[],
  archive: Readonly<Record<string, Uint8Array>>,
  report: CompatibilityReport,
): void {
  const add = (bucket: CompatibilityFinding[], feature: ReportFeature): void => {
    if (!bucket.some((existing) => existing.feature === feature)) bucket.push({ feature });
  };

  for (const part of parts) {
    if (part.startsWith('xl/charts/')) add(report.preserved, 'charts');
    if (part.startsWith('xl/pivotTables/') || part.startsWith('xl/pivotCache/')) add(report.preserved, 'pivotTables');
    if (part.startsWith('xl/media/')) add(report.preserved, 'images');
    if (MACRO_PARTS.has(part)) add(report.dropped, 'macros');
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
    if (/^customXml\/item\d+\.xml$/i.test(part)) {
      const content = archive[part];
      if (content !== undefined && strFromU8(content).includes(QUERIES_XML_MARKER)) {
        add(report.preserved, 'queries');
      }
    }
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
function classifySheetXml(archive: Readonly<Record<string, Uint8Array>>, report: CompatibilityReport): void {
  let conditionalFormatting = false;
  let dataValidation = false;
  let protection = false;

  for (const [name, content] of Object.entries(archive)) {
    if (!name.startsWith('xl/worksheets/') || !name.endsWith('.xml')) continue;
    const xml = strFromU8(content);
    if (CONDITIONAL_FORMATTING_TAG.test(xml)) conditionalFormatting = true;
    if (DATA_VALIDATION_TAG.test(xml)) dataValidation = true;
    if (SHEET_PROTECTION_TAG.test(xml)) protection = true;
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
 * Inventories an already-decompressed archive (internal fast path used by `readWorkbook`
 * to avoid decompressing the ZIP multiple times).
 *
 * @param archive Decompressed archive entries.
 * @param options Inspection depth.
 * @returns The report for that archive.
 */
export function inventoryArchive(
  archive: Readonly<Record<string, Uint8Array>>,
  options: InventoryOptions = {},
): CompatibilityReport {
  const report: CompatibilityReport = { preserved: [], degraded: [], dropped: [], parts: [] };
  report.parts = Object.keys(archive).sort();
  classifyParts(report.parts, archive, report);
  if (holdsStrictNamespaces(archive['xl/workbook.xml'])) {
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
 * Inventories a workbook without building a model.
 *
 * @param bytes Content of an `.xlsx` file.
 * @param options Inspection depth.
 * @returns The report for that file.
 */
export function inventoryWorkbook(bytes: Uint8Array, options: InventoryOptions = {}): CompatibilityReport {
  const report: CompatibilityReport = { preserved: [], degraded: [], dropped: [], parts: [] };
  const parts: string[] = [];

  let archive: Record<string, Uint8Array>;
  try {
    archive = safeUnzip(bytes, {
      filter: (file) => {
        parts.push(file.name);
        if (file.name === 'xl/workbook.xml') return true;
        if (/^customXml\/item\d+\.xml$/i.test(file.name)) return true;
        return options.scanSheetXml === true && file.name.startsWith('xl/worksheets/') && file.name.endsWith('.xml');
      },
    });
  } catch (error) {
    if (error instanceof ArchiveLimitError) throw error;
    // A file that is not a valid ZIP carries no preserved features.
    return report;
  }

  report.parts = parts.sort();
  classifyParts(report.parts, archive, report);
  if (holdsStrictNamespaces(archive['xl/workbook.xml'])) {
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
