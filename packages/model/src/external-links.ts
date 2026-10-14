/**
 * Links to other workbooks, independent of OOXML.
 *
 * A formula reaches another workbook as `[1]Sheet1!A1`: `1` is the position of
 * the link in {@link WorkbookModel.externalLinks}, and Excel shows the value it
 * cached the last time the other file was open. This module owns that contract —
 * finding the references in a formula, keeping the link list consistent when one
 * is removed, and refreshing the cache from a workbook that is available — so
 * the file layer and the interface share one definition.
 */

import {
  forEachCellInRange,
  normalizeRange,
  parseCellKey,
  parseRange,
  quoteSheetName,
  rangeContains,
  toCellKey,
  type CellRange,
} from './address.js';
import type {
  CellModel,
  ExternalCellModel,
  ExternalLinkModel,
  ExternalSheetCacheModel,
  WorkbookModel,
} from './types.js';

let externalLinkIdCounter = 0;

/** Most cells one range reference can ask the cache to track. */
const MAX_TRACKED_RANGE_CELLS = 100_000;

/**
 * Allocates an external link identifier unique for this process.
 *
 * @returns A fresh id.
 */
export function nextExternalLinkId(): string {
  externalLinkIdCounter += 1;
  return `extlink-${externalLinkIdCounter.toString(36)}-${Math.random().toString(36).slice(2, 8)}`;
}

/**
 * Copies a link so later edits cannot reach the original.
 *
 * @param link Link to copy.
 * @returns An independent copy.
 */
export function cloneExternalLink(link: ExternalLinkModel): ExternalLinkModel {
  return {
    ...link,
    sheetNames: [...link.sheetNames],
    cache: link.cache.map((sheet) => ({ ...sheet, cells: sheet.cells.map((cell) => ({ ...cell })) })),
    ...(link.definedNames === undefined ? {} : { definedNames: link.definedNames.map((name) => ({ ...name })) }),
    ...(link.source === undefined ? {} : { source: { ...link.source } }),
  };
}

/**
 * Summarizes everything about a link that the file states, apart from the
 * carried original.
 *
 * A link that still matches the fingerprint taken when it was read is written
 * back as the file held it; a link that no longer does is regenerated.
 *
 * @param link Link to summarize.
 * @returns A stable text.
 */
export function externalLinkFingerprint(link: ExternalLinkModel): string {
  return JSON.stringify({
    target: link.target,
    sheetNames: link.sheetNames,
    cache: link.cache.map((sheet) => ({
      sheet: sheet.sheet,
      refreshError: sheet.refreshError === true,
      cells: sheet.cells.map((cell) => [cell.ref, cell.t, cell.v]),
    })),
    definedNames: link.definedNames ?? [],
  });
}

/**
 * Builds a link to add to a workbook.
 *
 * @param options Path or URL of the other workbook, and its sheet names when known.
 * @returns The new link.
 * @throws Error when the target is empty.
 */
export function createExternalLink(options: { target: string; sheetNames?: readonly string[] }): ExternalLinkModel {
  const target = options.target.trim();
  if (target === '') throw new Error('An external link needs the path or URL of the other workbook');
  return { id: nextExternalLinkId(), target, sheetNames: [...(options.sheetNames ?? [])], cache: [] };
}

/**
 * Appends a link to a workbook.
 *
 * @param workbook Workbook to edit.
 * @param link Link to add.
 * @returns The 1-based number formulas use to name it (`[n]`).
 */
export function addExternalLink(workbook: WorkbookModel, link: ExternalLinkModel): number {
  workbook.externalLinks = [...(workbook.externalLinks ?? []), link];
  return workbook.externalLinks.length;
}

/**
 * Lists the links of a workbook.
 *
 * @param workbook Workbook to read.
 * @returns The links in `[n]` order.
 */
export function listExternalLinks(workbook: WorkbookModel): readonly ExternalLinkModel[] {
  return workbook.externalLinks ?? [];
}

/**
 * Finds a link by its identity, its `[n]` number or its target.
 *
 * @param workbook Workbook to search.
 * @param key Link id, 1-based number, or target text.
 * @returns The link, or `undefined`.
 */
export function getExternalLink(workbook: WorkbookModel, key: string | number): ExternalLinkModel | undefined {
  const links = workbook.externalLinks ?? [];
  if (typeof key === 'number') return links[key - 1];
  return links.find((link) => link.id === key) ?? links.find((link) => link.target === key);
}

/**
 * Points a link at another file.
 *
 * The cached values are left as they are: they describe the previous file until
 * the link is refreshed, which is also what Excel does after "Change source".
 *
 * @param workbook Workbook owning the link.
 * @param key Link id, number or target.
 * @param target New path or URL.
 * @returns The updated link.
 * @throws Error when the link does not exist or the target is empty.
 */
export function setExternalLinkTarget(workbook: WorkbookModel, key: string | number, target: string): ExternalLinkModel {
  const link = getExternalLink(workbook, key);
  if (link === undefined) throw new Error(`No external link ${String(key)}`);
  const next = target.trim();
  if (next === '') throw new Error('An external link needs the path or URL of the other workbook');
  link.target = next;
  return link;
}

/** A reference to another workbook found in formula text. */
export interface ExternalReference {
  /** 1-based link number, the `n` of `[n]`. */
  link: number;
  /** Sheet name in the other workbook; `undefined` for a defined name (`[1]!Name`). */
  sheet?: string;
  /** Cell or range as written, with its `$` signs; or the defined name. */
  text: string;
  /** Cell or range without `$`, upper case; `undefined` for a defined name. */
  ref?: string;
  /** Offset of the whole reference in the formula. */
  start: number;
  /** Offset just after the reference. */
  end: number;
}

const EXTERNAL_REFERENCE =
  /(?<![\w.$\]])(?:'\[(\d+)\]((?:[^']|'')+)'|\[(\d+)\]([A-Za-z_][\w.]*)?)!(\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?|[A-Za-z_\\][\w.]*)/g;

/**
 * Hides string literals so that a `[1]` inside quotes is not mistaken for a link.
 *
 * @param formula Formula text.
 * @returns The same text, same length, with literals blanked.
 */
function maskLiterals(formula: string): string {
  return formula.replace(/"(?:[^"]|"")*"/g, (literal) => `"${' '.repeat(literal.length - 2)}"`);
}

/**
 * Finds the references to other workbooks in a formula.
 *
 * @param formula Formula text, without its leading `=`.
 * @returns Every `[n]Sheet!A1`, `'[n]Sheet name'!A1:B2` and `[n]!Name`, in order.
 */
export function findExternalReferences(formula: string): ExternalReference[] {
  const found: ExternalReference[] = [];
  for (const match of maskLiterals(formula).matchAll(EXTERNAL_REFERENCE)) {
    const quoted = match[1] !== undefined;
    const link = Number(quoted ? match[1] : match[3]);
    const sheetRaw = quoted ? match[2]!.replace(/''/g, "'") : match[4];
    const text = match[5]!;
    const isCell = /^\$?[A-Za-z]{1,3}\$?\d+(?::|$)/.test(text);
    if (sheetRaw === undefined && isCell) continue;
    if (sheetRaw !== undefined && !isCell) continue;
    const start = match.index!;
    found.push({
      link,
      ...(sheetRaw === undefined ? {} : { sheet: sheetRaw }),
      text,
      ...(isCell ? { ref: text.replace(/\$/g, '').toUpperCase() } : {}),
      start,
      end: start + match[0].length,
    });
  }
  return found;
}

/**
 * Renders a reference the way a formula states it.
 *
 * @param link 1-based link number.
 * @param sheet Sheet of the other workbook.
 * @param ref Cell or range.
 * @returns For example `[1]Sheet1!A1` or `'[2]Q1 2026'!B2:C3`.
 */
export function externalReferenceText(link: number, sheet: string, ref: string): string {
  const quoted = quoteSheetName(sheet);
  const sheetPart = quoted.startsWith("'") ? `'[${link}]${quoted.slice(1)}` : `[${link}]${quoted}`;
  return `${sheetPart}!${ref}`;
}

/**
 * Rewrites the references to other workbooks in a formula.
 *
 * @param formula Formula text.
 * @param rewrite Receives each reference; returns its replacement text.
 * @returns The new formula.
 */
export function rewriteExternalReferences(formula: string, rewrite: (reference: ExternalReference) => string): string {
  let output = formula;
  for (const reference of [...findExternalReferences(formula)].reverse()) {
    output = output.slice(0, reference.start) + rewrite(reference) + output.slice(reference.end);
  }
  return output;
}

/**
 * Removes a link and keeps the formulas that named it honest.
 *
 * References to the removed link become `#REF!`, as Excel's "Break link" does not
 * (it keeps values) and "delete" does; references to the links after it are
 * renumbered so `[3]` still means the same file.
 *
 * @param workbook Workbook owning the link.
 * @param key Link id, number or target.
 * @returns The removed link and how many formulas were rewritten.
 * @throws Error when the link does not exist.
 */
export function removeExternalLink(
  workbook: WorkbookModel,
  key: string | number,
): { removed: ExternalLinkModel; formulasRewritten: number } {
  const links = workbook.externalLinks ?? [];
  const removed = getExternalLink(workbook, key);
  if (removed === undefined) throw new Error(`No external link ${String(key)}`);
  const number = links.indexOf(removed) + 1;
  const rewrite = (reference: ExternalReference): string => {
    if (reference.link === number) return '#REF!';
    if (reference.link < number) return renumbered(reference, reference.link);
    return renumbered(reference, reference.link - 1);
  };
  let formulasRewritten = 0;
  const update = (formula: string): string => {
    const next = rewriteExternalReferences(formula, rewrite);
    if (next !== formula) formulasRewritten += 1;
    return next;
  };
  for (const sheet of workbook.sheets) {
    for (const cell of sheet.cells.values()) {
      if (cell.f !== undefined) cell.f = update(cell.f);
    }
  }
  for (const name of workbook.definedNames) name.refersTo = update(name.refersTo);
  const remaining = links.filter((link) => link !== removed);
  workbook.externalLinks = remaining.length === 0 ? undefined : remaining;
  return { removed, formulasRewritten };
}

/**
 * Renders a reference under another link number, keeping what was written.
 *
 * @param reference Reference found in a formula.
 * @param link New link number.
 * @returns The reference text.
 */
function renumbered(reference: ExternalReference, link: number): string {
  if (reference.sheet === undefined) return `[${link}]!${reference.text}`;
  return externalReferenceText(link, reference.sheet, reference.text);
}

/**
 * Looks up a cached value.
 *
 * @param link Link to read.
 * @param sheet Sheet of the other workbook (case-insensitive, as sheet names are).
 * @param ref Cell address.
 * @returns The cached cell, or `undefined` when nothing is cached for it.
 */
export function getExternalCell(link: ExternalLinkModel, sheet: string, ref: string): ExternalCellModel | undefined {
  const key = canonicalKey(ref);
  return findSheetCache(link, sheet)?.cells.find((cell) => cell.ref === key);
}

/**
 * Caches a value, or forgets it.
 *
 * @param link Link to edit.
 * @param sheet Sheet of the other workbook.
 * @param ref Cell address.
 * @param value New value; `undefined` removes the cached cell.
 * @throws Error when the address is invalid.
 */
export function setExternalCell(
  link: ExternalLinkModel,
  sheet: string,
  ref: string,
  value: number | string | boolean | { error: string } | undefined,
): void {
  const key = canonicalKey(ref);
  let cache = findSheetCache(link, sheet);
  if (value === undefined) {
    if (cache !== undefined) cache.cells = cache.cells.filter((cell) => cell.ref !== key);
    return;
  }
  if (cache === undefined) {
    cache = { sheet, cells: [] };
    link.cache.push(cache);
  }
  if (!link.sheetNames.some((name) => sameSheetName(name, sheet))) link.sheetNames.push(sheet);
  const cell = typeof value === 'object' ? ({ ref: key, t: 'e', v: value.error } as const) : cachedCellOf(key, value);
  const existing = cache.cells.findIndex((entry) => entry.ref === key);
  if (existing >= 0) cache.cells[existing] = cell;
  else cache.cells.push(cell);
  cache.cells.sort(compareCachedCells);
}

/**
 * Builds a cached cell from a plain value.
 *
 * @param ref Canonical address.
 * @param value Value to cache.
 * @returns The cached cell.
 */
function cachedCellOf(ref: string, value: number | string | boolean): ExternalCellModel {
  if (typeof value === 'number') return { ref, t: 'n', v: value };
  if (typeof value === 'boolean') return { ref, t: 'b', v: value };
  return { ref, t: 's', v: value };
}

/**
 * Normalizes a cell address.
 *
 * @param ref Address, with or without `$`.
 * @returns The canonical key.
 * @throws Error when it is not a cell address.
 */
function canonicalKey(ref: string): string {
  const parsed = parseCellKey(ref);
  if (parsed === undefined) throw new Error(`Invalid cell address: ${ref}`);
  return toCellKey(parsed);
}

/**
 * Compares sheet names the way Excel does.
 *
 * @param left First name.
 * @param right Second name.
 * @returns `true` when they name the same sheet.
 */
function sameSheetName(left: string, right: string): boolean {
  return left.toLowerCase() === right.toLowerCase();
}

/**
 * Finds the cache of a sheet.
 *
 * @param link Link to search.
 * @param sheet Sheet name.
 * @returns The cache, if any.
 */
function findSheetCache(link: ExternalLinkModel, sheet: string): ExternalSheetCacheModel | undefined {
  return link.cache.find((entry) => sameSheetName(entry.sheet, sheet));
}

/** What a refresh did. */
export interface ExternalRefreshResult {
  /** Cached cells whose value or presence changed. */
  changedCells: number;
  /** Cached cells after the refresh. */
  cachedCells: number;
  /** Sheets the formulas name that the other workbook does not have. */
  missingSheets: string[];
  /** Formulas that were exactly one reference and received the new value. */
  updatedFormulas: number;
  /** Other formulas that read this link: their stored result is the cache's, not recomputed. */
  staleFormulas: number;
}

/**
 * Converts a cell of the other workbook into a cached value.
 *
 * @param cell Cell of the other workbook.
 * @returns The cached form, or `undefined` for an empty cell.
 */
function cachedValueOf(cell: CellModel | undefined, ref: string): ExternalCellModel | undefined {
  if (cell === undefined || cell.v === undefined) return undefined;
  switch (cell.t) {
    case 'n':
    case 'd':
      return typeof cell.v === 'number' ? { ref, t: 'n', v: cell.v } : undefined;
    case 's':
      return { ref, t: 's', v: String(cell.v) };
    case 'b':
      return { ref, t: 'b', v: Boolean(cell.v) };
    case 'e':
      return { ref, t: 'e', v: String(cell.v) };
    default:
      return undefined;
  }
}

/**
 * Collects the cells of the other workbook that the formulas of this one read.
 *
 * @param workbook Workbook holding the formulas.
 * @param number 1-based link number.
 * @returns The ranges asked for, by sheet name (lower case), and the formulas that read the link.
 */
function collectReads(
  workbook: WorkbookModel,
  number: number,
): { ranges: Map<string, { sheet: string; ranges: CellRange[] }>; cells: CellModel[] } {
  const ranges = new Map<string, { sheet: string; ranges: CellRange[] }>();
  const cells: CellModel[] = [];
  const note = (formula: string): boolean => {
    let reads = false;
    for (const reference of findExternalReferences(formula)) {
      if (reference.link !== number) continue;
      reads = true;
      if (reference.sheet === undefined || reference.ref === undefined) continue;
      const range = parseRange(reference.ref);
      if (range === undefined) continue;
      const key = reference.sheet.toLowerCase();
      const entry = ranges.get(key) ?? { sheet: reference.sheet, ranges: [] };
      entry.ranges.push(range);
      ranges.set(key, entry);
    }
    return reads;
  };
  for (const sheet of workbook.sheets) {
    for (const cell of sheet.cells.values()) {
      if (cell.f !== undefined && note(cell.f)) cells.push(cell);
    }
  }
  for (const name of workbook.definedNames) note(name.refersTo);
  return { ranges, cells };
}

/**
 * Refreshes the cached values of a link from the workbook it points at.
 *
 * Excel caches only the cells the formulas read, so that is what is refreshed:
 * the cells named by the formulas of this workbook plus the ones already cached.
 * A formula that is nothing but one reference (`=[1]Sheet1!A1`) receives the new
 * value; anything more complex keeps its stored result and is counted as stale —
 * the file asks the reader to recalculate on open, and the cache it reads from is
 * now the fresh one.
 *
 * @param workbook Workbook owning the link.
 * @param key Link id, number or target.
 * @param source The workbook the link points at, read by the caller.
 * @returns What changed.
 * @throws Error when the link does not exist.
 */
export function refreshExternalLink(
  workbook: WorkbookModel,
  key: string | number,
  source: WorkbookModel,
): ExternalRefreshResult {
  const link = getExternalLink(workbook, key);
  if (link === undefined) throw new Error(`No external link ${String(key)}`);
  const number = (workbook.externalLinks ?? []).indexOf(link) + 1;
  const { ranges, cells: readers } = collectReads(workbook, number);

  // Every cached sheet and every sheet a formula reads is refreshed.
  const wanted = new Map<string, { sheet: string; ranges: CellRange[] }>(ranges);
  for (const cached of link.cache) {
    const id = cached.sheet.toLowerCase();
    const entry = wanted.get(id) ?? { sheet: cached.sheet, ranges: [] };
    for (const cell of cached.cells) {
      const ref = parseCellKey(cell.ref);
      if (ref !== undefined) entry.ranges.push({ start: ref, end: { ...ref } });
    }
    wanted.set(id, entry);
  }

  const missingSheets: string[] = [];
  let changedCells = 0;
  let cachedCells = 0;
  const nextCache: ExternalSheetCacheModel[] = [];

  for (const [, entry] of wanted) {
    const target = source.sheets.find((sheet) => sameSheetName(sheet.name, entry.sheet));
    const before = findSheetCache(link, entry.sheet);
    if (target === undefined) {
      missingSheets.push(entry.sheet);
      // The old values stay, flagged: they describe a sheet that is gone.
      nextCache.push({ sheet: before?.sheet ?? entry.sheet, cells: before?.cells ?? [], refreshError: true });
      cachedCells += before?.cells.length ?? 0;
      continue;
    }
    const fresh = new Map<string, ExternalCellModel>();
    for (const range of entry.ranges.map(normalizeRange)) {
      const area = (range.end.row - range.start.row + 1) * (range.end.col - range.start.col + 1);
      const visit = (ref: { row: number; col: number }): void => {
        const key = toCellKey(ref);
        const value = cachedValueOf(target.cells.get(key), key);
        if (value !== undefined) fresh.set(key, value);
      };
      if (area <= MAX_TRACKED_RANGE_CELLS && area <= target.cells.size * 4) {
        forEachCellInRange(range, (ref) => visit(ref));
      } else {
        for (const key of target.cells.keys()) {
          const ref = parseCellKey(key);
          if (ref !== undefined && rangeContains(range, ref)) visit(ref);
        }
      }
    }
    const cellsNow = [...fresh.values()].sort(compareCachedCells);
    const old = new Map((before?.cells ?? []).map((cell) => [cell.ref, cell]));
    for (const cell of cellsNow) {
      const previous = old.get(cell.ref);
      if (previous === undefined || previous.t !== cell.t || previous.v !== cell.v) changedCells += 1;
    }
    for (const ref of old.keys()) if (!fresh.has(ref)) changedCells += 1;
    cachedCells += cellsNow.length;
    nextCache.push({ sheet: target.name, cells: cellsNow });
  }

  link.cache = nextCache;
  link.sheetNames = source.sheets.map((sheet) => sheet.name);

  let updatedFormulas = 0;
  let staleFormulas = 0;
  for (const cell of readers) {
    const formula = cell.f!.trim();
    const references = findExternalReferences(formula);
    const single = references.length === 1 ? references[0]! : undefined;
    if (
      single !== undefined &&
      single.link === number &&
      single.sheet !== undefined &&
      single.ref !== undefined &&
      !single.ref.includes(':') &&
      single.start === 0 &&
      single.end === formula.length
    ) {
      const cached = getExternalCell(link, single.sheet, single.ref);
      if (cached === undefined) {
        // Excel shows an empty cell as 0.
        cell.t = 'n';
        cell.v = 0;
      } else {
        cell.t = cached.t;
        cell.v = cached.v;
      }
      delete cell.w;
      updatedFormulas += 1;
    } else {
      staleFormulas += 1;
    }
  }

  return { changedCells, cachedCells, missingSheets, updatedFormulas, staleFormulas };
}

/**
 * Orders cached cells by row then column, as a sheet's data is written.
 *
 * @param left First cell.
 * @param right Second cell.
 * @returns Sort order.
 */
export function compareCachedCells(left: ExternalCellModel, right: ExternalCellModel): number {
  const a = parseCellKey(left.ref);
  const b = parseCellKey(right.ref);
  if (a === undefined || b === undefined) return left.ref.localeCompare(right.ref);
  return a.row - b.row || a.col - b.col;
}
