/**
 * Compatibility reporting.
 *
 * "Compatible with Excel" is a measurable claim, not a slogan: a workbook either
 * survives a round trip or it does not. This module produces the measurement —
 * what a file contains, what the application keeps, and what it cannot keep yet —
 * so that nothing is lost silently.
 */

import { strFromU8, unzipSync } from 'fflate';

/** One capability of a workbook, and what happened to it. */
export interface CompatibilityFinding {
  /** Short identifier of the feature, for example `pivotTables`. */
  feature: string;
  /** User-facing explanation. */
  detail: string;
}

/** What the application can do with a file. */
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
 * Classifies the ZIP parts of a workbook.
 *
 * @param parts Entry names found in the archive.
 * @param report Report being filled.
 */
function classifyParts(parts: readonly string[], report: CompatibilityReport): void {
  const add = (bucket: CompatibilityFinding[], finding: CompatibilityFinding): void => {
    if (!bucket.some((existing) => existing.feature === finding.feature)) bucket.push(finding);
  };

  for (const part of parts) {
    if (part.startsWith('xl/charts/')) {
      add(report.dropped, {
        feature: 'charts',
        detail: 'Les graphiques sont lus mais ne sont pas réécrits par cette version.',
      });
    }
    if (part.startsWith('xl/pivotTables/') || part.startsWith('xl/pivotCache/')) {
      add(report.dropped, {
        feature: 'pivotTables',
        detail: 'Les tableaux croisés dynamiques ne sont pas pris en charge.',
      });
    }
    if (part.startsWith('xl/media/')) {
      add(report.dropped, { feature: 'images', detail: 'Les images ne sont pas réécrites.' });
    }
    if (part === 'xl/vbaProject.bin') {
      add(report.dropped, {
        feature: 'macros',
        detail: 'Les macros VBA ne sont ni lues ni réécrites ; le fichier perd ses macros.',
      });
    }
    if (part.startsWith('xl/tables/')) {
      add(report.dropped, {
        feature: 'tables',
        detail: 'Les tableaux structurés ne sont pas réécrits comme tels.',
      });
    }
    if (part.startsWith('xl/comment') || part.startsWith('xl/threadedComments/')) {
      add(report.dropped, { feature: 'comments', detail: 'Les commentaires ne sont pas réécrits.' });
    }
    if (part === 'xl/externalLinks/externalLink1.xml' || part.startsWith('xl/externalLinks/')) {
      add(report.dropped, {
        feature: 'externalLinks',
        detail: 'Les liaisons vers d’autres classeurs ne sont pas conservées.',
      });
    }
    if (part.startsWith('xl/drawings/')) {
      add(report.dropped, {
        feature: 'drawings',
        detail: 'Les formes et zones de texte ne sont pas réécrites.',
      });
    }
  }
}

/**
 * Looks for features Excel stores inside the worksheet XML.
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
    report.dropped.push({
      feature: 'conditionalFormatting',
      detail: 'La mise en forme conditionnelle n’est pas réécrite par cette version.',
    });
  }
  if (dataValidation) {
    report.dropped.push({
      feature: 'dataValidation',
      detail: 'Les listes déroulantes et règles de saisie ne sont pas réécrites.',
    });
  }
  if (protection) {
    report.dropped.push({
      feature: 'sheetProtection',
      detail: 'La protection de feuille n’est pas réécrite.',
    });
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
    archive = unzipSync(bytes, {
      filter: (file) => {
        parts.push(file.name);
        return options.scanSheetXml === true && file.name.startsWith('xl/worksheets/') && file.name.endsWith('.xml');
      },
    });
  } catch {
    // A file that is not a ZIP cannot be inspected; the reader reports the error.
  }

  report.parts = parts.sort();
  classifyParts(report.parts, report);
  if (options.scanSheetXml === true) classifySheetXml(archive, report);

  report.preserved.push(
    { feature: 'cells', detail: 'Valeurs, textes, booléens et erreurs.' },
    { feature: 'formulas', detail: 'Formules et formules matricielles.' },
    { feature: 'numberFormats', detail: 'Formats numériques standards et personnalisés.' },
    { feature: 'cellStyles', detail: 'Polices, gras, italique, souligné, barré, remplissages unis et alignements courants.' },
    { feature: 'layout', detail: 'Fusions, largeurs, hauteurs, lignes et colonnes masquées, volets figés.' },
    { feature: 'definedNames', detail: 'Noms définis et visibilité des feuilles.' },
  );

  return report;
}

/**
 * Appends a degradation finding to a report.
 *
 * @param report Report to update.
 * @param feature Feature identifier.
 * @param detail User-facing explanation.
 */
export function reportDegradation(report: CompatibilityReport, feature: string, detail: string): void {
  if (report.degraded.some((finding) => finding.feature === feature)) return;
  report.degraded.push({ feature, detail });
}

/**
 * Renders a report as a short list of sentences, for a warning dialog.
 *
 * @param report Report to summarize.
 * @returns One line per lost or degraded feature.
 */
export function summarizeLosses(report: CompatibilityReport): string[] {
  return [...report.dropped, ...report.degraded].map((finding) => finding.detail);
}
