/**
 * Conditional formatting and data validation rules: CRUD, evaluation, and list resolution.
 *
 * Pure domain module (zero DOM / Node imports) shared by the grid overlay,
 * OOXML reader/writer, and tests.
 */

import {
  forEachCellInRange,
  formatRangeA1,
  normalizeRange,
  parseCellKey,
  parseRange,
  rangeContains,
  toCellKey,
  type CellKey,
  type CellRange,
} from './address.js';
import type {
  CellModel,
  ConditionalFormatIconSet,
  ConditionalFormatOperator,
  ConditionalFormatRuleKind,
  ConditionalFormatRuleModel,
  ConditionalFormatStyleModel,
  DataValidationModel,
  DataValidationOperator,
  DataValidationType,
  SheetModel,
  WorkbookModel,
} from './types.js';
import { cellDisplayText, cellNumericValue } from './values.js';
import { sheetByName } from './workbook.js';

let ruleCounter = 0;

/** Allocates a unique rule identifier. */
export function nextRuleId(prefix: 'cf' | 'dv'): string {
  ruleCounter += 1;
  return `${prefix}-${ruleCounter.toString(36)}-${Math.random().toString(36).slice(2, 6)}`;
}

/** Normalizes a hex color to 6-digit uppercase RGB (or `undefined` if invalid). */
export function normalizeRgbHex(raw: string | undefined): string | undefined {
  if (raw === undefined) return undefined;
  const cleaned = raw.trim().replace(/^#/, '').toUpperCase();
  if (/^[0-9A-F]{6}$/.test(cleaned)) return cleaned;
  if (/^[0-9A-F]{8}$/.test(cleaned)) return cleaned.slice(2);
  if (/^[0-9A-F]{3}$/.test(cleaned)) {
    return `${cleaned[0]}${cleaned[0]}${cleaned[1]}${cleaned[1]}${cleaned[2]}${cleaned[2]}`;
  }
  return undefined;
}

/** Parses space-separated A1 ranges in an `sqref` attribute. */
export function parseSqrefRanges(sqref: string): CellRange[] {
  const ranges: CellRange[] = [];
  for (const token of sqref.trim().split(/\s+/)) {
    if (token === '') continue;
    const range = parseRange(token);
    if (range !== undefined) {
      ranges.push(normalizeRange(range));
      continue;
    }
    const ref = parseCellKey(token);
    if (ref !== undefined) {
      ranges.push({ start: ref, end: ref });
    }
  }
  return ranges;
}

/** Reports whether `cellKey` falls inside any range listed in `sqref`. */
export function sqrefContainsCell(sqref: string, cellKey: CellKey): boolean {
  const ref = parseCellKey(cellKey);
  if (ref === undefined) return false;
  return parseSqrefRanges(sqref).some((range) => rangeContains(range, ref));
}

/** Deep-clones a conditional formatting rule. */
export function cloneConditionalFormat(rule: ConditionalFormatRuleModel): ConditionalFormatRuleModel {
  return {
    ...rule,
    ...(rule.style === undefined ? {} : { style: { ...rule.style } }),
    ...(rule.colorScaleColors === undefined ? {} : { colorScaleColors: [...rule.colorScaleColors] }),
  };
}

/** Deep-clones a data validation rule. */
export function cloneDataValidation(rule: DataValidationModel): DataValidationModel {
  return { ...rule };
}

/** Options to create a conditional formatting rule. */
export interface CreateConditionalFormatInput {
  sqref: string;
  kind: ConditionalFormatRuleKind;
  operator?: ConditionalFormatOperator;
  formula1?: string;
  formula2?: string;
  text?: string;
  rank?: number;
  percent?: boolean;
  bottom?: boolean;
  aboveAverage?: boolean;
  stopIfTrue?: boolean;
  style?: ConditionalFormatStyleModel;
  dataBarColor?: string;
  colorScaleColors?: string[];
  iconSet?: ConditionalFormatIconSet;
  iconReverse?: boolean;
  iconShowValue?: boolean;
}

/** Returns the number of icon buckets for an icon set preset. */
export function iconSetCount(iconSet: ConditionalFormatIconSet): number {
  if (iconSet === '4Arrows') return 4;
  if (iconSet === '5Rating') return 5;
  return 3;
}

/** Builds a normalized conditional formatting rule. */
export function createConditionalFormatRule(
  sheet: SheetModel,
  input: CreateConditionalFormatInput,
): ConditionalFormatRuleModel {
  const ranges = parseSqrefRanges(input.sqref);
  if (ranges.length === 0) throw new Error(`Invalid conditional formatting range: ${input.sqref}`);
  const normalizedSqref = ranges.map((r) => formatRangeA1(r)).join(' ');
  const maxPriority = (sheet.conditionalFormats ?? []).reduce((max, r) => Math.max(max, r.priority), 0);
  const style = normalizeCfStyle(input.style);
  const rule: ConditionalFormatRuleModel = {
    id: nextRuleId('cf'),
    sqref: normalizedSqref,
    kind: input.kind,
    priority: maxPriority + 1,
  };
  if (input.stopIfTrue === true) rule.stopIfTrue = true;
  if (input.operator !== undefined) rule.operator = input.operator;
  if (input.formula1 !== undefined && input.formula1.trim() !== '') rule.formula1 = input.formula1.trim();
  if (input.formula2 !== undefined && input.formula2.trim() !== '') rule.formula2 = input.formula2.trim();
  if (input.text !== undefined && input.text !== '') rule.text = input.text;
  if (input.rank !== undefined && Number.isFinite(input.rank) && input.rank > 0) rule.rank = Math.round(input.rank);
  if (input.percent === true) rule.percent = true;
  if (input.bottom === true) rule.bottom = true;
  if (input.aboveAverage !== undefined) rule.aboveAverage = input.aboveAverage;
  if (style !== undefined) rule.style = style;
  const barColor = normalizeRgbHex(input.dataBarColor);
  if (barColor !== undefined) rule.dataBarColor = barColor;
  if (input.colorScaleColors !== undefined && input.colorScaleColors.length >= 2) {
    const cleaned = input.colorScaleColors
      .map((c) => normalizeRgbHex(c))
      .filter((c): c is string => c !== undefined);
    if (cleaned.length >= 2) rule.colorScaleColors = cleaned.slice(0, 3);
  }
  if (input.kind === 'iconSet') {
    rule.iconSet = input.iconSet ?? '3TrafficLights1';
    if (input.iconReverse === true) rule.iconReverse = true;
    if (input.iconShowValue === false) rule.iconShowValue = false;
  }
  return rule;
}

function normalizeCfStyle(style: ConditionalFormatStyleModel | undefined): ConditionalFormatStyleModel | undefined {
  if (style === undefined) return undefined;
  const fillColor = normalizeRgbHex(style.fillColor);
  const fontColor = normalizeRgbHex(style.fontColor);
  const next: ConditionalFormatStyleModel = {};
  if (fillColor !== undefined) next.fillColor = fillColor;
  if (fontColor !== undefined) next.fontColor = fontColor;
  if (style.bold === true) next.bold = true;
  if (style.italic === true) next.italic = true;
  if (style.underline === true) next.underline = true;
  return Object.keys(next).length > 0 ? next : undefined;
}

/** Adds a conditional formatting rule to a worksheet. */
export function addConditionalFormat(sheet: SheetModel, rule: ConditionalFormatRuleModel): ConditionalFormatRuleModel {
  const list = sheet.conditionalFormats ?? [];
  const copy = cloneConditionalFormat(rule);
  sheet.conditionalFormats = [...list, copy];
  return copy;
}

/** Removes a conditional formatting rule by id. */
export function removeConditionalFormat(sheet: SheetModel, id: string): boolean {
  const list = sheet.conditionalFormats ?? [];
  const next = list.filter((entry) => entry.id !== id);
  if (next.length === list.length) return false;
  sheet.conditionalFormats = next.length === 0 ? undefined : next;
  return true;
}

/** Computed visual effect of conditional formatting on a single cell. */
export interface EvaluatedCellFormat {
  fillColor?: string;
  fontColor?: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  /** Data bar fill fraction in `0..1`, when a `dataBar` rule applies. */
  dataBarRatio?: number;
  dataBarColor?: string;
  /** Icon set preset when an `iconSet` rule applies. */
  iconSet?: ConditionalFormatIconSet;
  /** Zero-based icon index (`0` = lowest, `count - 1` = highest). */
  iconIndex?: number;
  /** Whether to show cell text alongside the icon (`true` by default). */
  iconShowValue?: boolean;
}

/**
 * Evaluates all conditional formatting rules on `sheet` and returns a map of
 * visual effects keyed by A1 cell key.
 */
export function evaluateConditionalFormats(
  sheet: SheetModel,
  extraRules: readonly ConditionalFormatRuleModel[] = [],
): Map<CellKey, EvaluatedCellFormat> {
  const rules = [...(sheet.conditionalFormats ?? []), ...extraRules].sort((a, b) => a.priority - b.priority);
  const effects = new Map<CellKey, EvaluatedCellFormat>();
  if (rules.length === 0) return effects;
  const stopped = new Set<CellKey>();

  for (const rule of rules) {
    const ranges = parseSqrefRanges(rule.sqref);
    if (ranges.length === 0) continue;

    // Collect cell entries in all target ranges once for aggregate rules (duplicates, top10, dataBar, colorScale).
    const keys: CellKey[] = [];
    const keySet = new Set<CellKey>();
    for (const range of ranges) {
      forEachCellInRange(range, (ref) => {
        const key = toCellKey(ref);
        if (!keySet.has(key)) {
          keySet.add(key);
          keys.push(key);
        }
      });
    }

    const numericEntries: { key: CellKey; value: number }[] = [];
    const valueCounts = new Map<string, number>();
    for (const key of keys) {
      const cell = sheet.cells.get(key);
      if (cell === undefined || cell.t === 'z') continue;
      const num = cellNumericValue(cell);
      if (num !== undefined && Number.isFinite(num)) numericEntries.push({ key, value: num });
      const textKey = cellDisplayText(cell).toLocaleLowerCase();
      if (textKey !== '') valueCounts.set(textKey, (valueCounts.get(textKey) ?? 0) + 1);
    }

    if (rule.kind === 'dataBar') {
      if (numericEntries.length === 0) continue;
      let min = Infinity;
      let max = -Infinity;
      for (const entry of numericEntries) {
        if (entry.value < min) min = entry.value;
        if (entry.value > max) max = entry.value;
      }
      const floor = Math.min(0, min);
      const span = max - floor;
      const barColor = rule.dataBarColor ?? '0B6E4F';
      for (const entry of numericEntries) {
        if (stopped.has(entry.key)) continue;
        const ratio = span === 0 ? 1 : Math.max(0, Math.min(1, (entry.value - floor) / span));
        const current = effects.get(entry.key) ?? {};
        effects.set(entry.key, { ...current, dataBarRatio: ratio, dataBarColor: barColor });
      }
      continue;
    }

    if (rule.kind === 'colorScale') {
      if (numericEntries.length === 0) continue;
      const colors = rule.colorScaleColors ?? ['F8696B', 'FFEB84', '63BE7B'];
      let min = Infinity;
      let max = -Infinity;
      for (const entry of numericEntries) {
        if (entry.value < min) min = entry.value;
        if (entry.value > max) max = entry.value;
      }
      const span = max - min;
      for (const entry of numericEntries) {
        if (stopped.has(entry.key)) continue;
        const t = span === 0 ? 0.5 : (entry.value - min) / span;
        const fill = interpolateColorScale(colors, t);
        const current = effects.get(entry.key) ?? {};
        effects.set(entry.key, { ...current, fillColor: fill });
      }
      continue;
    }

    if (rule.kind === 'iconSet') {
      if (numericEntries.length === 0) continue;
      const preset: ConditionalFormatIconSet = rule.iconSet ?? '3TrafficLights1';
      const count = iconSetCount(preset);
      let min = Infinity;
      let max = -Infinity;
      for (const entry of numericEntries) {
        if (entry.value < min) min = entry.value;
        if (entry.value > max) max = entry.value;
      }
      const span = max - min;
      for (const entry of numericEntries) {
        if (stopped.has(entry.key)) continue;
        const t = span === 0 ? 1 : (entry.value - min) / span;
        let idx = Math.min(count - 1, Math.max(0, Math.floor(t * count)));
        if (rule.iconReverse === true) idx = count - 1 - idx;
        const current = effects.get(entry.key) ?? {};
        effects.set(entry.key, {
          ...current,
          iconSet: preset,
          iconIndex: idx,
          iconShowValue: rule.iconShowValue !== false,
        });
      }
      continue;
    }

    let topThreshold: number | undefined;
    let avgValue: number | undefined;
    if (rule.kind === 'top10' && numericEntries.length > 0) {
      const sorted = numericEntries.map((e) => e.value).sort((a, b) => (rule.bottom === true ? a - b : b - a));
      const rank = rule.rank ?? 10;
      const count =
        rule.percent === true
          ? Math.max(1, Math.floor((sorted.length * Math.min(100, Math.max(1, rank))) / 100))
          : Math.min(sorted.length, Math.max(1, rank));
      topThreshold = sorted[count - 1];
    }
    if (rule.kind === 'aboveAverage' && numericEntries.length > 0) {
      avgValue = numericEntries.reduce((sum, e) => sum + e.value, 0) / numericEntries.length;
    }

    for (const key of keys) {
      if (stopped.has(key)) continue;
      const cell = sheet.cells.get(key);
      if (cell === undefined || cell.t === 'z') continue;
      const matched = matchesConditionalRule(cell, rule, valueCounts, topThreshold, avgValue);
      if (!matched) continue;
      if (rule.style !== undefined) {
        const prev = effects.get(key) ?? {};
        effects.set(key, {
          ...prev,
          ...(rule.style.fillColor === undefined ? {} : { fillColor: rule.style.fillColor }),
          ...(rule.style.fontColor === undefined ? {} : { fontColor: rule.style.fontColor }),
          ...(rule.style.bold === true ? { bold: true } : {}),
          ...(rule.style.italic === true ? { italic: true } : {}),
          ...(rule.style.underline === true ? { underline: true } : {}),
        });
      }
      if (rule.stopIfTrue === true) stopped.add(key);
    }
  }
  return effects;
}

function matchesConditionalRule(
  cell: CellModel,
  rule: ConditionalFormatRuleModel,
  valueCounts: ReadonlyMap<string, number>,
  topThreshold: number | undefined,
  avgValue: number | undefined,
): boolean {
  const num = cellNumericValue(cell);
  const text = cellDisplayText(cell);
  const lower = text.toLocaleLowerCase();

  switch (rule.kind) {
    case 'cellIs': {
      const op = rule.operator ?? 'equal';
      const f1 = parseLiteralOperand(rule.formula1);
      const f2 = parseLiteralOperand(rule.formula2);
      if (num !== undefined && typeof f1 === 'number') {
        const lo = typeof f2 === 'number' ? Math.min(f1, f2) : f1;
        const hi = typeof f2 === 'number' ? Math.max(f1, f2) : f1;
        switch (op) {
          case 'greaterThan':
            return num > f1;
          case 'lessThan':
            return num < f1;
          case 'greaterThanOrEqual':
            return num >= f1;
          case 'lessThanOrEqual':
            return num <= f1;
          case 'equal':
            return num === f1;
          case 'notEqual':
            return num !== f1;
          case 'between':
            return num >= lo && num <= hi;
          case 'notBetween':
            return num < lo || num > hi;
        }
      }
      const s1 = String(f1 ?? '').toLocaleLowerCase();
      if (op === 'equal') return lower === s1;
      if (op === 'notEqual') return lower !== s1;
      return false;
    }
    case 'containsText': {
      const needle = (rule.text ?? rule.formula1 ?? '').toLocaleLowerCase();
      return needle !== '' && lower.includes(needle);
    }
    case 'notContainsText': {
      const needle = (rule.text ?? rule.formula1 ?? '').toLocaleLowerCase();
      return needle !== '' && !lower.includes(needle);
    }
    case 'beginsWith': {
      const needle = (rule.text ?? rule.formula1 ?? '').toLocaleLowerCase();
      return needle !== '' && lower.startsWith(needle);
    }
    case 'endsWith': {
      const needle = (rule.text ?? rule.formula1 ?? '').toLocaleLowerCase();
      return needle !== '' && lower.endsWith(needle);
    }
    case 'duplicateValues':
      return lower !== '' && (valueCounts.get(lower) ?? 0) > 1;
    case 'uniqueValues':
      return lower !== '' && (valueCounts.get(lower) ?? 0) === 1;
    case 'top10': {
      if (num === undefined || topThreshold === undefined) return false;
      return rule.bottom === true ? num <= topThreshold : num >= topThreshold;
    }
    case 'aboveAverage': {
      if (num === undefined || avgValue === undefined) return false;
      return rule.aboveAverage === false ? num < avgValue : num > avgValue;
    }
    case 'expression':
    case 'dataBar':
    case 'colorScale':
    case 'iconSet':
      return false;
  }
}

function parseLiteralOperand(raw: string | undefined): number | string | undefined {
  if (raw === undefined) return undefined;
  const trimmed = raw.trim().replace(/^=/, '');
  if (trimmed === '') return undefined;
  if (trimmed.startsWith('"') && trimmed.endsWith('"') && trimmed.length >= 2) {
    return trimmed.slice(1, -1).replace(/""/g, '"');
  }
  const parsed = Number(trimmed);
  return Number.isFinite(parsed) ? parsed : trimmed;
}

function interpolateColorScale(colors: readonly string[], t: number): string {
  const clamped = Math.max(0, Math.min(1, t));
  if (colors.length >= 3) {
    if (clamped <= 0.5) return blendHex(colors[0]!, colors[1]!, clamped * 2);
    return blendHex(colors[1]!, colors[2]!, (clamped - 0.5) * 2);
  }
  return blendHex(colors[0]!, colors[1] ?? colors[0]!, clamped);
}

function blendHex(a: string, b: string, t: number): string {
  const ar = Number.parseInt(a.slice(0, 2), 16);
  const ag = Number.parseInt(a.slice(2, 4), 16);
  const ab = Number.parseInt(a.slice(4, 6), 16);
  const br = Number.parseInt(b.slice(0, 2), 16);
  const bg = Number.parseInt(b.slice(2, 4), 16);
  const bb = Number.parseInt(b.slice(4, 6), 16);
  const hex = (v: number): string => Math.round(v).toString(16).padStart(2, '0').toUpperCase();
  return `${hex(ar + (br - ar) * t)}${hex(ag + (bg - ag) * t)}${hex(ab + (bb - ab) * t)}`;
}

// ---------------------------------------------------------------------------
// Data Validation
// ---------------------------------------------------------------------------

/** Options to create a data validation rule. */
export interface CreateDataValidationInput {
  sqref: string;
  type: DataValidationType;
  operator?: DataValidationOperator;
  formula1: string;
  formula2?: string;
  allowBlank?: boolean;
  showDropDown?: boolean;
  promptTitle?: string;
  prompt?: string;
  errorTitle?: string;
  error?: string;
  errorStyle?: 'stop' | 'warning' | 'information';
}

/** Builds a normalized data validation rule. */
export function createDataValidation(input: CreateDataValidationInput): DataValidationModel {
  const ranges = parseSqrefRanges(input.sqref);
  if (ranges.length === 0) throw new Error(`Invalid validation range: ${input.sqref}`);
  const formula1 = input.formula1.trim();
  if (formula1 === '') throw new Error('Validation formula1 cannot be empty');
  const rule: DataValidationModel = {
    id: nextRuleId('dv'),
    sqref: ranges.map((r) => formatRangeA1(r)).join(' '),
    type: input.type,
    formula1,
    allowBlank: input.allowBlank ?? true,
  };
  if (input.operator !== undefined) rule.operator = input.operator;
  if (input.formula2 !== undefined && input.formula2.trim() !== '') rule.formula2 = input.formula2.trim();
  if (input.type === 'list') rule.showDropDown = input.showDropDown ?? true;
  if (input.promptTitle !== undefined && input.promptTitle.trim() !== '') rule.promptTitle = input.promptTitle.trim();
  if (input.prompt !== undefined && input.prompt.trim() !== '') rule.prompt = input.prompt.trim();
  if (input.errorTitle !== undefined && input.errorTitle.trim() !== '') rule.errorTitle = input.errorTitle.trim();
  if (input.error !== undefined && input.error.trim() !== '') rule.error = input.error.trim();
  if (input.errorStyle !== undefined) rule.errorStyle = input.errorStyle;
  return rule;
}

/** Adds a data validation rule to a worksheet. */
export function addDataValidation(sheet: SheetModel, rule: DataValidationModel): DataValidationModel {
  const list = sheet.dataValidations ?? [];
  const copy = cloneDataValidation(rule);
  sheet.dataValidations = [...list, copy];
  return copy;
}

/** Removes a data validation rule by id. */
export function removeDataValidation(sheet: SheetModel, id: string): boolean {
  const list = sheet.dataValidations ?? [];
  const next = list.filter((entry) => entry.id !== id);
  if (next.length === list.length) return false;
  sheet.dataValidations = next.length === 0 ? undefined : next;
  return true;
}

/** Finds the active data validation rule applying to `cellKey`, if any. */
export function validationForCell(
  sheet: SheetModel,
  cellKey: CellKey,
  extraRules: readonly DataValidationModel[] = [],
): DataValidationModel | undefined {
  const all = [...(sheet.dataValidations ?? []), ...extraRules];
  return all.find((rule) => sqrefContainsCell(rule.sqref, cellKey));
}

/**
 * Resolves dropdown options for a `'list'` data validation rule.
 *
 * Supports both inline comma/semicolon lists (`"Yes,No,Pending"` or `Yes,No`)
 * and sheet cell ranges (`=A1:A5`, `=Sheet2!$B$1:$B$10`).
 */
export function resolveValidationList(
  workbook: WorkbookModel,
  sheet: SheetModel,
  rule: DataValidationModel,
): string[] {
  if (rule.type !== 'list') return [];
  const raw = rule.formula1.trim();
  if (raw === '') return [];
  if (raw.startsWith('"') && raw.endsWith('"') && raw.length >= 2) {
    return raw
      .slice(1, -1)
      .split(/[,;]/)
      .map((item) => item.trim())
      .filter((item) => item !== '');
  }
  const refExpr = raw.startsWith('=') ? raw.slice(1).trim() : raw;
  const bang = refExpr.lastIndexOf('!');
  let targetSheet: SheetModel | undefined = sheet;
  let rangeText = refExpr;
  if (bang >= 0) {
    let sheetName = refExpr.slice(0, bang).trim();
    if (sheetName.startsWith("'") && sheetName.endsWith("'") && sheetName.length >= 2) {
      sheetName = sheetName.slice(1, -1).replace(/''/g, "'");
    }
    targetSheet = sheetByName(workbook, sheetName);
    rangeText = refExpr.slice(bang + 1).trim();
  }
  const range = parseRange(rangeText.replace(/\$/g, ''));
  if (targetSheet !== undefined && range !== undefined) {
    const options: string[] = [];
    const seen = new Set<string>();
    forEachCellInRange(normalizeRange(range), (ref) => {
      const cell = targetSheet!.cells.get(toCellKey(ref));
      if (cell === undefined || cell.t === 'z') return;
      const text = cellDisplayText(cell).trim();
      if (text !== '' && !seen.has(text)) {
        seen.add(text);
        options.push(text);
      }
    });
    return options;
  }
  // Bare list without quotes (user typed `Oui, Non, Peut-etre`).
  if (!raw.startsWith('=')) {
    return raw
      .split(/[,;]/)
      .map((item) => item.trim())
      .filter((item) => item !== '');
  }
  return [];
}

/** Result of checking a cell value against a data validation rule. */
export interface ValidationCheckResult {
  valid: boolean;
  errorStyle: 'stop' | 'warning' | 'information';
  title?: string;
  message?: string;
}

/** Validates `rawValue` against `rule`. */
export function validateCellInput(
  workbook: WorkbookModel,
  sheet: SheetModel,
  rule: DataValidationModel,
  rawValue: string | number | boolean | null | undefined,
): ValidationCheckResult {
  const errorStyle = rule.errorStyle ?? 'stop';
  const fail = (): ValidationCheckResult => ({
    valid: false,
    errorStyle,
    ...(rule.errorTitle === undefined ? {} : { title: rule.errorTitle }),
    ...(rule.error === undefined ? {} : { message: rule.error }),
  });

  const text = rawValue === null || rawValue === undefined ? '' : String(rawValue).trim();
  if (text === '') {
    return rule.allowBlank === false ? fail() : { valid: true, errorStyle };
  }

  switch (rule.type) {
    case 'list': {
      const options = resolveValidationList(workbook, sheet, rule);
      if (options.length === 0) return { valid: true, errorStyle };
      const needle = text.toLocaleLowerCase();
      return options.some((opt) => opt.toLocaleLowerCase() === needle) ? { valid: true, errorStyle } : fail();
    }
    case 'whole':
    case 'decimal':
    case 'date': {
      const num = typeof rawValue === 'number' ? rawValue : Number(text.replace(',', '.'));
      if (!Number.isFinite(num)) return fail();
      if (rule.type === 'whole' && !Number.isInteger(num)) return fail();
      return compareValidationNumber(num, rule.operator ?? 'between', rule.formula1, rule.formula2)
        ? { valid: true, errorStyle }
        : fail();
    }
    case 'textLength': {
      return compareValidationNumber(text.length, rule.operator ?? 'between', rule.formula1, rule.formula2)
        ? { valid: true, errorStyle }
        : fail();
    }
    case 'custom':
      return { valid: true, errorStyle };
  }
}

function compareValidationNumber(
  value: number,
  operator: DataValidationOperator,
  rawFormula1: string,
  rawFormula2: string | undefined,
): boolean {
  const n1 = Number(rawFormula1.replace(/^=/, '').trim());
  const n2 = rawFormula2 === undefined ? undefined : Number(rawFormula2.replace(/^=/, '').trim());
  if (!Number.isFinite(n1)) return true;
  const lo = n2 !== undefined && Number.isFinite(n2) ? Math.min(n1, n2) : n1;
  const hi = n2 !== undefined && Number.isFinite(n2) ? Math.max(n1, n2) : n1;
  switch (operator) {
    case 'between':
      return value >= lo && value <= hi;
    case 'notBetween':
      return value < lo || value > hi;
    case 'equal':
      return value === n1;
    case 'notEqual':
      return value !== n1;
    case 'greaterThan':
      return value > n1;
    case 'lessThan':
      return value < n1;
    case 'greaterThanOrEqual':
      return value >= n1;
    case 'lessThanOrEqual':
      return value <= n1;
  }
}
