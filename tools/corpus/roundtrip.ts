/**
 * The corpus harness: three round trips, and one question.
 *
 * "Compatible" is not a claim here but a measurement, and the honest way to
 * measure it is to take a file, save it back three times, and ask what changed.
 * What makes the answer meaningful is the rule applied to it:
 *
 * > A file whose compatibility report predicted nothing may not change at all.
 *
 * A file that comes with warnings is allowed to differ — that is what a warning
 * is for — and the differences are reported so a human can judge whether the
 * warning described them. A file that comes with no warning and still changes is
 * a loss that happened in silence, which is the one outcome this project refuses.
 *
 * Three rounds rather than one: a single round hides a drift that cancels itself
 * out, and the format's own rules — interned styles, merged ranges, shared
 * strings — give a writer plenty of chances to oscillate.
 */

import type { WorkbookModel } from '@cellforge/model';
import {
  readWorkbook,
  writeWorkbook,
  type CompatibilityReport,
  type ReportFeature,
} from '@cellforge/xlsx-io';

import { compareWorkbooks, type Difference } from './compare.js';

/** What three round trips did to a file. */
export interface RoundTripOutcome {
  /** Differences between the file as read and the model after the last round. */
  differences: Difference[];
  /** Differences found at each step, so a drift that corrects itself is visible. */
  perRound: Difference[][];
  /** Features the reports flagged as reduced or lost, in the order they appeared. */
  predicted: string[];
  /** Report of the file as it was first read. */
  report: CompatibilityReport;
  /** Models after each round. */
  models: WorkbookModel[];
}

/**
 * Lists the features a report flags as reduced or lost.
 *
 * @param report Report to read.
 * @returns One identifier per finding, degraded before dropped.
 */
function flagged(report: CompatibilityReport): string[] {
  return [...report.degraded, ...report.dropped].map((finding) => finding.feature);
}

/**
 * Runs a file through several save-and-read cycles.
 *
 * @param bytes Content of the file.
 * @param rounds How many times to save and read it back.
 * @returns What changed, and what the reports warned about.
 */
export async function roundTrip(bytes: Uint8Array, rounds = 3): Promise<RoundTripOutcome> {
  const first = await readWorkbook(bytes, { id: 'corpus' });
  const predicted = new Set(flagged(first.report));

  const models: WorkbookModel[] = [first.model];
  const perRound: Difference[][] = [];
  let current = first.model;

  for (let round = 0; round < rounds; round += 1) {
    const writeReport: CompatibilityReport = { preserved: [], degraded: [], dropped: [], parts: [] };
    const written = await writeWorkbook(current, { report: writeReport });
    for (const feature of flagged(writeReport)) predicted.add(feature);

    const next = (await readWorkbook(written, { id: 'corpus' })).model;
    perRound.push(compareWorkbooks(current, next));
    models.push(next);
    current = next;
  }

  return {
    differences: compareWorkbooks(first.model, current),
    perRound,
    predicted: [...predicted],
    report: first.report,
    models,
  };
}

/**
 * Feature warnings that can excuse a difference in a style.
 *
 * The model carries what the file held; when a fill or a font attribute cannot
 * be expressed, the style a cell ends up with legitimately differs, and the
 * warning is what makes that acceptable.
 */
const STYLE_WARNINGS = ['gradientFills', 'fontAttributes', 'fillPatterns', 'borderStyles', 'alignment'];

/**
 * Warnings that explain a change in each slot of {@link styleKey}'s 5-tuple:
 * `[font, fill, border, alignment, numFmt]`.
 */
const STYLE_SLOT_WARNINGS: readonly (readonly string[])[] = [
  ['fontAttributes', 'themeColors'],
  ['gradientFills', 'fillPatterns', 'themeColors'],
  ['borderStyles', 'themeColors'],
  ['alignment'],
  [],
];

/**
 * Reports whether the flagged warnings explain the specific style slot(s) that
 * differed in `detail`. Prevents a fill warning from hiding a lost font or border.
 */
function explainsStyle(detail: string, predicted: ReadonlySet<string>): boolean {
  const match = /^style (.+) became (.+)$/.exec(detail);
  if (match !== null) {
    try {
      const left = JSON.parse(match[1]!) as unknown;
      const right = JSON.parse(match[2]!) as unknown;
      if (Array.isArray(left) && Array.isArray(right) && left.length === 5 && right.length === 5) {
        let changed = false;
        for (let slot = 0; slot < 5; slot += 1) {
          if (JSON.stringify(left[slot]) === JSON.stringify(right[slot])) continue;
          changed = true;
          const allowed = STYLE_SLOT_WARNINGS[slot] ?? [];
          if (!allowed.some((feature) => predicted.has(feature))) return false;
        }
        return changed;
      }
    } catch {
      // Fall through for synthetic test strings.
    }
  }
  return STYLE_WARNINGS.some((feature) => predicted.has(feature));
}

/**
 * The features that explain a part the writer does not carry, keyed by the part.
 *
 * A part the file holds and the writer drops on purpose has to be announced in
 * the report — `calcChain` for the formula cache Excel rebuilds, `macros` for the
 * VBA project a plain `.xlsx` cannot declare — and the relationship that names it
 * goes with it. This table is what lets the harness tell one from the other: the
 * part named in the difference must be the one the warned feature drops.
 *
 * It used to be a flat list of features — "a part went missing and macros were
 * warned about, so that will do" — which would have excused a lost chart on any
 * workbook carrying a macro. A warning cannot be allowed to cover a loss it does
 * not describe; that judgement is the whole reason this file exists.
 */
const DROPPED_PART_FEATURES: ReadonlyArray<readonly [string, ReportFeature]> = [
  ['xl/calcChain.xml', 'calcChain'],
  ['xl/vbaProject.bin', 'macros'],
];

/**
 * Returns the part a difference names, when it names one.
 *
 * Two shapes name a part: a carried part that did not come back —
 * `xl/charts/chart1.xml (1204 bytes) became absent` — and the relationship that
 * pointed at it, `relationship to xl/calcChain.xml came back absent`.
 *
 * @param difference Difference to read.
 * @returns The part name, or `undefined` when the difference names none.
 */
function namedPart(difference: Difference): string | undefined {
  const named =
    /^relationship to (\S+) came back absent$/.exec(difference.detail)?.[1] ??
    /^(\S+) \(\d+ bytes\) became /.exec(difference.detail)?.[1] ??
    // A declaration that went with the part it named: the content types are
    // compared as declarations, and dropping the calculation chain drops its
    // `Override` too — otherwise the package would announce a part it does not
    // hold, which is what the independent audit checks.
    /PartName=(\S+)/.exec(difference.detail)?.[1];
  return named?.startsWith('/') === true ? named.slice(1) : named;
}

/**
 * Reports whether a warning explains the part a difference names.
 *
 * @param difference Difference found.
 * @param predicted Features the reports flagged.
 * @returns `true` when the warned feature is the one that drops that part.
 */
function explainsPart(difference: Difference, predicted: ReadonlySet<string>): boolean {
  const part = namedPart(difference);
  if (part === undefined) return false;
  const feature = DROPPED_PART_FEATURES.find(([known]) => part.endsWith(known))?.[1];
  return feature !== undefined && predicted.has(feature);
}

/**
 * Reports whether a warning covers a difference.
 *
 * @param difference Difference found.
 * @param predicted Features the reports flagged.
 * @returns `true` when a warning describes it.
 */
function isExcusable(difference: Difference, predicted: ReadonlySet<string>): boolean {
  if (difference.detail.startsWith('style ')) {
    return explainsStyle(difference.detail, predicted);
  }
  // The number format needs no excuse of its own any more: it is compared on the
  // cell, where the format's own default is read as no statement, so a format the
  // model held in its style and the file wrote on the cell compares equal.
  // A strict workbook comes back transitional: every namespace URI differs, and
  // the report says the flavour changed. No other difference is excused by it.
  if (
    (difference.where.includes('(preservedWorkbookNamespaces)')
      || difference.where.includes('(preservedSheetNamespaces)'))
    && predicted.has('strictNamespaces')
  ) {
    return true;
  }
  if (
    difference.where.includes('(preservedParts)') ||
    difference.where.includes('(preservedWorkbookRelationships)') ||
    difference.where.includes('(preservedContentTypes)')
  ) {
    return explainsPart(difference, predicted);
  }
  return false;
}

/**
 * Selects the differences nothing warned about.
 *
 * Data that changed is never excused: no warning this application can raise
 * covers a value, a formula, a merge, or a column width. A style or a missing
 * part is excused only by the warning that describes it, which is what keeps a
 * warned-about loss from hiding a silent one.
 *
 * @param outcome Result of {@link roundTrip}.
 * @returns The differences that happened in silence.
 */
export function silentLosses(outcome: RoundTripOutcome): Difference[] {
  const predicted = new Set(outcome.predicted);
  return outcome.perRound.flat().filter((difference) => !isExcusable(difference, predicted));
}
