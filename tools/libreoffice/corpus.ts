/**
 * LibreOffice differential pass over the private corpus and the matrix.
 *
 * For each workbook: CellForge reads and rewrites, LibreOffice re-saves headless,
 * then cell values are compared (float 1e-9). A second comparison asks LibreOffice
 * to recalculate the *original* bytes and the CellForge round-trip — when those
 * two LO results diverge, the write path changed something LO can see (likely a
 * CellForge bug). When only the in-memory vs LO-after-write comparison diverges,
 * LibreOffice is rewriting or recalculating relative to cached values.
 *
 * Private corpus content is never printed: only file names and counted classes
 * of differences leave this module's reporting helpers.
 */

import { readdirSync, readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import path from 'node:path';

import type { WorkbookModel } from '@cellforge/model';
import { readWorkbook, writeWorkbook } from '@cellforge/xlsx-io';

import { compareCellValues, type ValueDifference } from './compare.js';
import { findSoffice } from './find-soffice.js';
import { recalcWithLibreOffice } from './recalc.js';
import { referenceWorkbooks } from '../corpus/matrix.js';

/** Directory holding the private corpus (gitignored). */
export const privateCorpusDirectory = fileURLToPath(
  new URL('../../fixtures/private/', import.meta.url),
);

/** One classified value difference (no payload from private files). */
export type DiffClass =
  | 'empty_missing'
  | 'number_drift'
  | 'type_change'
  | 'value_change'
  | 'sheet_count'
  | 'other';

/** Per-file differential result. */
export interface CorpusFileResult {
  /** Relative file name or matrix axis name. */
  name: string;
  /** `private` corpus or synthetic `matrix`. */
  source: 'private' | 'matrix';
  /** Cells compared (union of keys on both sides after CF write). */
  cellsCompared: number;
  /** Diffs between CF-written model and LO re-read of that write. */
  writeVsLo: ClassifiedDiff[];
  /**
   * Diffs between LO(original) and LO(CF round-trip). Empty for matrix entries
   * that have no original foreign bytes.
   */
  loOriginalVsLoRoundtrip: ClassifiedDiff[];
  /** Error message when soffice or IO failed for this file. */
  error?: string;
}

/** A difference stripped of private cell payloads. */
export interface ClassifiedDiff {
  where: string;
  class: DiffClass;
  /** Safe one-line label (no private values). */
  label: string;
}

/** Aggregate counters for a run. */
export interface CorpusRunSummary {
  soffice: string;
  files: CorpusFileResult[];
  workbooks: number;
  cellsCompared: number;
  writeVsLoTotal: number;
  loRoundtripTotal: number;
  errors: number;
}

/**
 * Lists `.xlsx` files under the private corpus directory.
 *
 * @returns Relative paths, sorted; empty when the directory is absent.
 */
export function listPrivateCorpus(): string[] {
  try {
    return readdirSync(privateCorpusDirectory, { recursive: true, encoding: 'utf8' })
      .filter((name) => name.toLowerCase().endsWith('.xlsx'))
      .sort();
  } catch {
    return [];
  }
}

/**
 * Whether a compare detail describes only an empty/blank cell appearing or
 * disappearing — LibreOffice routinely drops those.
 *
 * @param detail Raw compare detail.
 * @returns True when both sides are empty or one side is absent and the other empty.
 */
function isEmptyChurn(detail: string): boolean {
  // describe() yields `${t} ${JSON.stringify(v)}`, e.g. `z null`, `s ""`.
  const emptyToken = /^(?:z\b|s ""|s ''|n null|n undefined)/;
  if (detail.startsWith('missing → ')) {
    return emptyToken.test(detail.slice('missing → '.length));
  }
  if (detail.endsWith(' → missing')) {
    return emptyToken.test(detail.slice(0, -' → missing'.length));
  }
  return false;
}

/**
 * Classifies a value difference without retaining private payloads.
 *
 * @param diff Raw comparison row.
 * @returns Classified row safe to log.
 */
export function classifyDiff(diff: ValueDifference): ClassifiedDiff {
  const detail = diff.detail;
  if (detail.includes('sheet count')) {
    return { where: diff.where, class: 'sheet_count', label: 'sheet count changed' };
  }
  if (isEmptyChurn(detail)) {
    return { where: diff.where, class: 'empty_missing', label: 'empty cell added or dropped' };
  }
  if (detail.startsWith('type ')) {
    const left = detail.slice('type '.length).split(' → ')[0] ?? '?';
    return { where: diff.where, class: 'type_change', label: `type ${left} → …` };
  }
  if (detail.startsWith('number ')) {
    return { where: diff.where, class: 'number_drift', label: 'number drift beyond 1e-9' };
  }
  if (detail.startsWith('value ') || detail.startsWith('bool ') || detail.startsWith('error ')) {
    return { where: diff.where, class: 'value_change', label: `${detail.split(' ')[0]!} mismatch` };
  }
  if (detail.includes('missing')) {
    return { where: diff.where, class: 'other', label: 'cell present on one side only' };
  }
  return { where: diff.where, class: 'other', label: 'value mismatch' };
}

/**
 * Counts cells present on either side of a workbook pair.
 *
 * @param left First model.
 * @param right Second model.
 * @returns Union cell count.
 */
function countCells(left: WorkbookModel, right: WorkbookModel): number {
  let total = 0;
  const sheets = Math.max(left.sheets.length, right.sheets.length);
  for (let i = 0; i < sheets; i += 1) {
    const a = left.sheets[i];
    const b = right.sheets[i];
    if (a === undefined || b === undefined) continue;
    total += new Set([...a.cells.keys(), ...b.cells.keys()]).size;
  }
  return total;
}

/**
 * Drops empty-cell churn that LibreOffice routinely introduces.
 *
 * @param diffs Raw diffs.
 * @returns Diffs that are not empty absences.
 */
export function materialDiffs(diffs: ValueDifference[]): ValueDifference[] {
  return diffs.filter((diff) => {
    const c = classifyDiff(diff);
    return c.class !== 'empty_missing';
  });
}

/**
 * Runs the differential on one package of bytes.
 *
 * @param name Display name.
 * @param source Corpus kind.
 * @param originalBytes Source package (foreign or CF-written).
 * @param compareOriginalLo When true, also compare LO(original) vs LO(round-trip).
 * @returns Per-file result.
 */
export async function runOneWorkbook(
  name: string,
  source: 'private' | 'matrix',
  originalBytes: Uint8Array,
  compareOriginalLo: boolean,
): Promise<CorpusFileResult> {
  try {
    const { model: loaded } = await readWorkbook(originalBytes, { id: 'lo-corpus' });
    const written = await writeWorkbook(loaded);
    const { model: afterWrite } = await readWorkbook(written, { id: 'lo-corpus' });

    const { bytes: loWrittenBytes } = recalcWithLibreOffice(written);
    const { model: afterLo } = await readWorkbook(loWrittenBytes, { id: 'lo-corpus' });

    const writeVsLoRaw = materialDiffs(compareCellValues(afterWrite, afterLo));
    const result: CorpusFileResult = {
      name,
      source,
      cellsCompared: countCells(afterWrite, afterLo),
      writeVsLo: writeVsLoRaw.map(classifyDiff),
      loOriginalVsLoRoundtrip: [],
    };

    if (compareOriginalLo) {
      const { bytes: loOriginalBytes } = recalcWithLibreOffice(originalBytes);
      const { model: loOriginal } = await readWorkbook(loOriginalBytes, { id: 'lo-corpus' });
      const roundtripDiffs = materialDiffs(compareCellValues(loOriginal, afterLo));
      result.loOriginalVsLoRoundtrip = roundtripDiffs.map(classifyDiff);
      result.cellsCompared = Math.max(result.cellsCompared, countCells(loOriginal, afterLo));
    }

    return result;
  } catch (error) {
    return {
      name,
      source,
      cellsCompared: 0,
      writeVsLo: [],
      loOriginalVsLoRoundtrip: [],
      error: error instanceof Error ? error.message : String(error),
    };
  }
}

/**
 * Runs the differential on the matrix and every private corpus workbook.
 *
 * @returns Aggregate summary (safe to print).
 */
export async function runLibreOfficeCorpus(): Promise<CorpusRunSummary> {
  const soffice = findSoffice();
  if (soffice === undefined) {
    throw new Error('LibreOffice (soffice) not found');
  }

  const files: CorpusFileResult[] = [];

  for (const entry of referenceWorkbooks()) {
    const bytes = await writeWorkbook(entry.workbook);
    files.push(await runOneWorkbook(`matrix/${entry.name}`, 'matrix', bytes, false));
  }

  for (const relative of listPrivateCorpus()) {
    const absolute = path.join(privateCorpusDirectory, relative);
    const bytes = new Uint8Array(readFileSync(absolute));
    files.push(await runOneWorkbook(relative, 'private', bytes, true));
  }

  return summarise(soffice, files);
}

/**
 * @param soffice Binary path used.
 * @param files Per-file results.
 * @returns Aggregate summary.
 */
export function summarise(soffice: string, files: CorpusFileResult[]): CorpusRunSummary {
  return {
    soffice,
    files,
    workbooks: files.length,
    cellsCompared: files.reduce((sum, file) => sum + file.cellsCompared, 0),
    writeVsLoTotal: files.reduce((sum, file) => sum + file.writeVsLo.length, 0),
    loRoundtripTotal: files.reduce((sum, file) => sum + file.loOriginalVsLoRoundtrip.length, 0),
    errors: files.filter((file) => file.error !== undefined).length,
  };
}

/**
 * Formats a redacted human-readable report (names + counts only).
 *
 * @param summary Run summary.
 * @returns Markdown-ish text safe for AUDITS.
 */
export function formatCorpusReport(summary: CorpusRunSummary): string {
  const lines: string[] = [
    `soffice: ${summary.soffice}`,
    `classeurs: ${String(summary.workbooks)}`,
    `cellules comparées (max par fichier): ${String(summary.cellsCompared)}`,
    `écarts CF-écrit vs LO: ${String(summary.writeVsLoTotal)}`,
    `écarts LO(original) vs LO(CF): ${String(summary.loRoundtripTotal)}`,
    `erreurs: ${String(summary.errors)}`,
    '',
  ];

  for (const file of summary.files) {
    const w = file.writeVsLo.length;
    const r = file.loOriginalVsLoRoundtrip.length;
    const err = file.error !== undefined ? ` ERROR: ${file.error}` : '';
    lines.push(
      `- ${file.name} [${file.source}] cells=${String(file.cellsCompared)} writeVsLo=${String(w)} loRoundtrip=${String(r)}${err}`,
    );
    const byClass = (diffs: ClassifiedDiff[]): string => {
      const counts = new Map<DiffClass, number>();
      for (const d of diffs) counts.set(d.class, (counts.get(d.class) ?? 0) + 1);
      return [...counts.entries()].map(([k, n]) => `${k}:${String(n)}`).join(', ');
    };
    if (w > 0) lines.push(`  writeVsLo classes: ${byClass(file.writeVsLo)}`);
    if (r > 0) lines.push(`  loRoundtrip classes: ${byClass(file.loOriginalVsLoRoundtrip)}`);
  }

  return lines.join('\n');
}
