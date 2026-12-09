/**
 * Extended Excel function library (Palier 3).
 *
 * Registers 65+ classic, conditional-aggregate, lookup, dynamic-array reshaping,
 * math, statistics, text, date (serial-based via `@cellforge/model`), and
 * financial functions into the evaluator registry.
 */

import { partsToSerial, serialToParts } from '@cellforge/model';

import type { SheetFunction } from './functions.js';
import {
  MAX_ARRAY_CELLS,
  arrayOf,
  compareItems,
  equalItems,
  error,
  isArray,
  isError,
  isLambda,
  toBoolean,
  toNumber,
  toRows,
  toText,
  widthOf,
  type FormulaError,
  type Item,
  type Value,
} from './values.js';

type Args = readonly (Value | undefined)[];

/** Registers all extended Excel functions into the evaluator's registry. */
export function registerExtraFunctions(registerFunction: (name: string, implementation: SheetFunction) => void): void {

function finite(n: number): number | FormulaError {
  return Number.isFinite(n) ? (n === 0 ? 0 : n) : error('#NUM!');
}

function scalar(value: Value | undefined): Item | FormulaError | undefined {
  if (value === undefined) return undefined;
  if (isLambda(value)) return error('#CALC!');
  if (isArray(value)) {
    return value.rows.length === 1 && value.rows[0]?.length === 1 ? (value.rows[0][0] ?? null) : error('#VALUE!');
  }
  return value;
}

function numArg(value: Value | undefined, fallback?: number): number | FormulaError {
  const s = scalar(value);
  if (s === undefined) return fallback === undefined ? error('#VALUE!') : fallback;
  const n = toNumber(s);
  return isError(n) ? n : n;
}

function intArg(value: Value | undefined, fallback: number): number | FormulaError {
  const n = numArg(value, fallback);
  return isError(n) ? n : Math.trunc(n);
}

function strArg(value: Value | undefined, fallback?: string): string | FormulaError {
  const s = scalar(value);
  if (s === undefined) return fallback === undefined ? error('#VALUE!') : fallback;
  return toText(s);
}

function boolArg(value: Value | undefined, fallback: boolean): boolean | FormulaError {
  const s = scalar(value);
  if (s === undefined) return fallback;
  return toBoolean(s);
}

function flatItems(value: Value): Item[] {
  const rows = toRows(value);
  const out: Item[] = [];
  for (const row of rows) {
    for (const item of row) out.push(item);
  }
  return out;
}

function collectNums(args: Args): number[] | FormulaError {
  const out: number[] = [];
  for (const arg of args) {
    if (arg === undefined) continue;
    if (isLambda(arg)) return error('#CALC!');
    if (isArray(arg)) {
      for (const row of arg.rows) {
        for (const item of row) {
          if (isError(item)) return item;
          if (typeof item === 'number') {
            if (!Number.isFinite(item)) return error('#NUM!');
            out.push(item);
          }
        }
      }
      continue;
    }
    const n = toNumber(arg);
    if (isError(n)) return n;
    out.push(n);
  }
  return out;
}

// ---------------------------------------------------------------------------
// Criteria matching for *IF / *IFS
// ---------------------------------------------------------------------------

function wildcardToRegex(pattern: string): RegExp {
  let out = '^';
  for (let i = 0; i < pattern.length; i += 1) {
    const ch = pattern[i]!;
    if (ch === '~' && i + 1 < pattern.length) {
      i += 1;
      out += pattern[i]!.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    } else if (ch === '*') {
      out += '.*';
    } else if (ch === '?') {
      out += '.';
    } else {
      out += ch.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    }
  }
  return new RegExp(`${out}$`, 'i');
}

function buildCriterionMatcher(criterion: Item): (item: Item) => boolean {
  if (isError(criterion)) {
    return (item) => isError(item) && item.code === criterion.code;
  }
  if (criterion === null) {
    return (item) => item === null || item === '';
  }
  if (typeof criterion === 'number' || typeof criterion === 'boolean') {
    return (item) => equalItems(item, criterion);
  }

  const raw = criterion;
  const opMatch = /^(<=|>=|<>|<|>|=)(.*)$/.exec(raw);
  if (opMatch !== null) {
    const op = opMatch[1]!;
    const rhsRaw = opMatch[2]!;
    if (rhsRaw === '') {
      if (op === '=') return (item) => item === null || item === '';
      if (op === '<>') return (item) => item !== null && item !== '';
      return () => false;
    }
    const parsedNum = Number(rhsRaw);
    const isNum = rhsRaw.trim() !== '' && Number.isFinite(parsedNum);
    const rhsLower = rhsRaw.toLowerCase();
    const isBool = rhsLower === 'true' || rhsLower === 'false';
    const rhsValue: Item = isNum ? parsedNum : isBool ? rhsLower === 'true' : rhsRaw;

    if (op === '=' || op === '<>') {
      if (typeof rhsValue === 'string' && /[*?~]/.test(rhsValue)) {
        const re = wildcardToRegex(rhsValue);
        return (item) => {
          const matched = typeof item === 'string' && re.test(item);
          return op === '=' ? matched : !matched;
        };
      }
      return (item) => {
        const eq = equalItems(item, rhsValue);
        return op === '=' ? eq : !eq;
      };
    }

    return (item) => {
      if (item === null || isError(item)) return false;
      if (typeof rhsValue === 'number') {
        if (typeof item !== 'number') return false;
        if (op === '<') return item < rhsValue;
        if (op === '<=') return item <= rhsValue;
        if (op === '>') return item > rhsValue;
        return item >= rhsValue;
      }
      if (typeof item !== typeof rhsValue) return false;
      const cmp = compareItems(item, rhsValue);
      if (op === '<') return cmp < 0;
      if (op === '<=') return cmp <= 0;
      if (op === '>') return cmp > 0;
      return cmp >= 0;
    };
  }

  if (/[*?~]/.test(raw)) {
    const re = wildcardToRegex(raw);
    return (item) => typeof item === 'string' && re.test(item);
  }
  const asNum = Number(raw);
  if (raw.trim() !== '' && Number.isFinite(asNum)) {
    return (item) => equalItems(item, asNum) || (typeof item === 'string' && item.toLowerCase() === raw.toLowerCase());
  }
  return (item) => equalItems(item, raw);
}

function matchingValuesIfs(
  valueRange: Value | undefined,
  pairs: Args,
): Item[] | FormulaError {
  if (pairs.length < 2 || pairs.length % 2 !== 0) return error('#VALUE!');
  const criteriaRanges: Item[][] = [];
  const matchers: ((item: Item) => boolean)[] = [];
  let expectedHeight = -1;
  let expectedWidth = -1;

  if (valueRange !== undefined) {
    if (isLambda(valueRange)) return error('#CALC!');
    const vRows = toRows(valueRange);
    expectedHeight = vRows.length;
    expectedWidth = widthOf(vRows);
  }

  for (let i = 0; i < pairs.length; i += 2) {
    const rangeArg = pairs[i];
    const critArg = pairs[i + 1];
    if (rangeArg === undefined || isLambda(rangeArg)) return error('#VALUE!');
    const rows = toRows(rangeArg);
    const h = rows.length;
    const w = widthOf(rows);
    if (expectedHeight < 0) {
      expectedHeight = h;
      expectedWidth = w;
    } else if (h !== expectedHeight || w !== expectedWidth) {
      return error('#VALUE!');
    }
    const crit = scalar(critArg);
    if (crit === undefined) return error('#VALUE!');
    criteriaRanges.push(flatItems(rangeArg));
    matchers.push(buildCriterionMatcher(crit));
  }

  const values = valueRange === undefined ? undefined : flatItems(valueRange);
  const length = criteriaRanges[0]?.length ?? 0;
  const matched: Item[] = [];
  for (let idx = 0; idx < length; idx += 1) {
    let ok = true;
    for (let p = 0; p < criteriaRanges.length; p += 1) {
      if (!matchers[p]!(criteriaRanges[p]![idx] ?? null)) {
        ok = false;
        break;
      }
    }
    if (ok) {
      matched.push(values === undefined ? 1 : (values[idx] ?? null));
    }
  }
  return matched;
}

// ---------------------------------------------------------------------------
// Conditional aggregates & statistics
// ---------------------------------------------------------------------------

registerFunction('COUNTIF', ([range, crit]) => {
  const m = matchingValuesIfs(undefined, [range, crit]);
  return isError(m) ? m : m.length;
});

registerFunction('COUNTIFS', (args) => {
  const m = matchingValuesIfs(undefined, args);
  return isError(m) ? m : m.length;
});

registerFunction('SUMIF', ([range, crit, sumRange]) => {
  const m = matchingValuesIfs(sumRange ?? range, [range, crit]);
  if (isError(m)) return m;
  let total = 0;
  for (const item of m) {
    if (typeof item === 'number' && Number.isFinite(item)) total += item;
  }
  return finite(total);
});

registerFunction('SUMIFS', ([sumRange, ...rest]) => {
  if (sumRange === undefined) return error('#VALUE!');
  const m = matchingValuesIfs(sumRange, rest);
  if (isError(m)) return m;
  let total = 0;
  for (const item of m) {
    if (typeof item === 'number' && Number.isFinite(item)) total += item;
  }
  return finite(total);
});

registerFunction('AVERAGEIF', ([range, crit, avgRange]) => {
  const m = matchingValuesIfs(avgRange ?? range, [range, crit]);
  if (isError(m)) return m;
  let total = 0;
  let count = 0;
  for (const item of m) {
    if (typeof item === 'number' && Number.isFinite(item)) {
      total += item;
      count += 1;
    }
  }
  return count === 0 ? error('#DIV/0!') : finite(total / count);
});

registerFunction('AVERAGEIFS', ([avgRange, ...rest]) => {
  if (avgRange === undefined) return error('#VALUE!');
  const m = matchingValuesIfs(avgRange, rest);
  if (isError(m)) return m;
  let total = 0;
  let count = 0;
  for (const item of m) {
    if (typeof item === 'number' && Number.isFinite(item)) {
      total += item;
      count += 1;
    }
  }
  return count === 0 ? error('#DIV/0!') : finite(total / count);
});

registerFunction('MINIFS', ([minRange, ...rest]) => {
  if (minRange === undefined) return error('#VALUE!');
  const m = matchingValuesIfs(minRange, rest);
  if (isError(m)) return m;
  let best = Number.POSITIVE_INFINITY;
  for (const item of m) {
    if (typeof item === 'number' && Number.isFinite(item) && item < best) best = item;
  }
  return best === Number.POSITIVE_INFINITY ? 0 : best;
});

registerFunction('MAXIFS', ([maxRange, ...rest]) => {
  if (maxRange === undefined) return error('#VALUE!');
  const m = matchingValuesIfs(maxRange, rest);
  if (isError(m)) return m;
  let best = Number.NEGATIVE_INFINITY;
  for (const item of m) {
    if (typeof item === 'number' && Number.isFinite(item) && item > best) best = item;
  }
  return best === Number.NEGATIVE_INFINITY ? 0 : best;
});

registerFunction('MEDIAN', (args) => {
  const nums = collectNums(args);
  if (isError(nums)) return nums;
  if (nums.length === 0) return error('#NUM!');
  nums.sort((a, b) => a - b);
  const mid = Math.floor(nums.length / 2);
  return nums.length % 2 === 1 ? nums[mid]! : finite((nums[mid - 1]! + nums[mid]!) / 2);
});

function stdevOf(args: Args, sample: boolean): Value {
  const nums = collectNums(args);
  if (isError(nums)) return nums;
  const denom = sample ? nums.length - 1 : nums.length;
  if (denom <= 0) return error('#DIV/0!');
  const mean = nums.reduce((acc, v) => acc + v, 0) / nums.length;
  const variance = nums.reduce((acc, v) => acc + (v - mean) ** 2, 0) / denom;
  return finite(Math.sqrt(variance));
}
registerFunction('STDEV.S', (args) => stdevOf(args, true));
registerFunction('STDEV', (args) => stdevOf(args, true));
registerFunction('STDEV.P', (args) => stdevOf(args, false));
registerFunction('STDEVP', (args) => stdevOf(args, false));

function percentileInc(args: Args): Value {
  const [arr, kArg] = args;
  if (arr === undefined) return error('#VALUE!');
  const k = numArg(kArg);
  if (isError(k)) return k;
  if (k < 0 || k > 1) return error('#NUM!');
  const nums = collectNums([arr]);
  if (isError(nums)) return nums;
  if (nums.length === 0) return error('#NUM!');
  nums.sort((a, b) => a - b);
  const pos = k * (nums.length - 1);
  const lo = Math.floor(pos);
  const hi = Math.ceil(pos);
  if (lo === hi) return nums[lo]!;
  return finite(nums[lo]! + (pos - lo) * (nums[hi]! - nums[lo]!));
}
registerFunction('PERCENTILE.INC', percentileInc);
registerFunction('PERCENTILE', percentileInc);

registerFunction('LARGE', ([arr, kArg]) => {
  if (arr === undefined) return error('#VALUE!');
  const k = intArg(kArg, 0);
  if (isError(k)) return k;
  const nums = collectNums([arr]);
  if (isError(nums)) return nums;
  if (k < 1 || k > nums.length) return error('#NUM!');
  nums.sort((a, b) => b - a);
  return nums[k - 1]!;
});

registerFunction('SMALL', ([arr, kArg]) => {
  if (arr === undefined) return error('#VALUE!');
  const k = intArg(kArg, 0);
  if (isError(k)) return k;
  const nums = collectNums([arr]);
  if (isError(nums)) return nums;
  if (k < 1 || k > nums.length) return error('#NUM!');
  nums.sort((a, b) => a - b);
  return nums[k - 1]!;
});

function rankEq([valArg, refArg, orderArg]: Args): Value {
  const val = numArg(valArg);
  if (isError(val) || refArg === undefined) return isError(val) ? val : error('#VALUE!');
  const order = intArg(orderArg, 0);
  if (isError(order)) return order;
  const nums = collectNums([refArg]);
  if (isError(nums)) return nums;
  if (!nums.includes(val)) return error('#N/A');
  let rank = 1;
  for (const n of nums) {
    if (order === 0 ? n > val : n < val) rank += 1;
  }
  return rank;
}
registerFunction('RANK.EQ', rankEq);
registerFunction('RANK', rankEq);

// ---------------------------------------------------------------------------
// Classic lookups & dynamic-array reshapers
// ---------------------------------------------------------------------------

function matchInVector(target: Item, keys: readonly Item[], matchType: number): number {
  if (matchType === 0) {
    if (typeof target === 'string' && /[*?~]/.test(target)) {
      const re = wildcardToRegex(target);
      return keys.findIndex((k) => typeof k === 'string' && re.test(k));
    }
    return keys.findIndex((k) => equalItems(k, target));
  }
  let best = -1;
  for (let i = 0; i < keys.length; i += 1) {
    const k = keys[i]!;
    if (k === null || isError(k) || typeof k !== typeof target) continue;
    const cmp = compareItems(k, target);
    if (matchType > 0) {
      if (cmp <= 0) best = i;
      else break;
    } else {
      if (cmp >= 0) best = i;
      else break;
    }
  }
  return best;
}

registerFunction('MATCH', ([lookupArg, lookupArray, matchTypeArg]) => {
  const target = scalar(lookupArg);
  if (target === undefined || lookupArray === undefined) return error('#VALUE!');
  if (isError(target)) return target;
  const matchType = intArg(matchTypeArg, 1);
  if (isError(matchType)) return matchType;
  const rows = toRows(lookupArray);
  if (rows.length !== 1 && widthOf(rows) !== 1) return error('#N/A');
  const idx = matchInVector(target, flatItems(lookupArray), matchType);
  return idx < 0 ? error('#N/A') : idx + 1;
});

registerFunction('VLOOKUP', ([lookupArg, tableArg, colIdxArg, approxArg]) => {
  const target = scalar(lookupArg);
  if (target === undefined || tableArg === undefined) return error('#VALUE!');
  if (isError(target)) return target;
  const colIdx = intArg(colIdxArg, 0);
  if (isError(colIdx)) return colIdx;
  const approx = boolArg(approxArg, true);
  if (isError(approx)) return approx;
  const rows = toRows(tableArg);
  if (colIdx < 1) return error('#VALUE!');
  if (colIdx > widthOf(rows)) return error('#REF!');
  const firstCol = rows.map((r) => r[0] ?? null);
  const hit = matchInVector(target, firstCol, approx ? 1 : 0);
  return hit < 0 ? error('#N/A') : (rows[hit]![colIdx - 1] ?? null);
});

registerFunction('HLOOKUP', ([lookupArg, tableArg, rowIdxArg, approxArg]) => {
  const target = scalar(lookupArg);
  if (target === undefined || tableArg === undefined) return error('#VALUE!');
  if (isError(target)) return target;
  const rowIdx = intArg(rowIdxArg, 0);
  if (isError(rowIdx)) return rowIdx;
  const approx = boolArg(approxArg, true);
  if (isError(approx)) return approx;
  const rows = toRows(tableArg);
  if (rowIdx < 1) return error('#VALUE!');
  if (rowIdx > rows.length) return error('#REF!');
  const firstRow = rows[0] ?? [];
  const hit = matchInVector(target, firstRow, approx ? 1 : 0);
  return hit < 0 ? error('#N/A') : (rows[rowIdx - 1]?.[hit] ?? null);
});

registerFunction('LOOKUP', ([lookupArg, lookupVec, resultVec]) => {
  const target = scalar(lookupArg);
  if (target === undefined || lookupVec === undefined) return error('#VALUE!');
  if (isError(target)) return target;
  const keys = flatItems(lookupVec);
  const results = resultVec === undefined ? keys : flatItems(resultVec);
  const hit = matchInVector(target, keys, 1);
  if (hit < 0 || hit >= results.length) return error('#N/A');
  return results[hit] ?? null;
});

registerFunction('TAKE', ([arrayArg, rowsArg, colsArg]) => {
  if (arrayArg === undefined || isLambda(arrayArg)) return error('#VALUE!');
  const rows = toRows(arrayArg);
  const h = rows.length;
  const w = widthOf(rows);
  const rCount = rowsArg === undefined ? h : intArg(rowsArg, h);
  const cCount = colsArg === undefined ? w : intArg(colsArg, w);
  if (isError(rCount)) return rCount;
  if (isError(cCount)) return cCount;
  if (rCount === 0 || cCount === 0) return error('#CALC!');
  const pickedRows = rCount > 0 ? rows.slice(0, rCount) : rows.slice(Math.max(0, h + rCount));
  const out = pickedRows.map((row) =>
    cCount > 0 ? row.slice(0, cCount) : row.slice(Math.max(0, row.length + cCount)),
  );
  return out.length === 0 || (out[0]?.length ?? 0) === 0 ? error('#CALC!') : arrayOf(out);
});

registerFunction('DROP', ([arrayArg, rowsArg, colsArg]) => {
  if (arrayArg === undefined || isLambda(arrayArg)) return error('#VALUE!');
  const rows = toRows(arrayArg);
  const h = rows.length;
  const w = widthOf(rows);
  const rDrop = intArg(rowsArg, 0);
  const cDrop = intArg(colsArg, 0);
  if (isError(rDrop)) return rDrop;
  if (isError(cDrop)) return cDrop;
  const pickedRows = rDrop >= 0 ? rows.slice(rDrop) : rows.slice(0, Math.max(0, h + rDrop));
  const out = pickedRows.map((row) =>
    cDrop >= 0 ? row.slice(cDrop) : row.slice(0, Math.max(0, w + cDrop)),
  );
  return out.length === 0 || (out[0]?.length ?? 0) === 0 ? error('#CALC!') : arrayOf(out);
});

function toVector(arrayArg: Value | undefined, ignoreArg: Value | undefined, scanByColArg: Value | undefined, asRow: boolean): Value {
  if (arrayArg === undefined || isLambda(arrayArg)) return error('#VALUE!');
  const ignore = intArg(ignoreArg, 0);
  const byCol = boolArg(scanByColArg, false);
  if (isError(ignore)) return ignore;
  if (isError(byCol)) return byCol;
  if (ignore < 0 || ignore > 3) return error('#VALUE!');
  const rows = toRows(arrayArg);
  const h = rows.length;
  const w = widthOf(rows);
  const collected: Item[] = [];
  const pushIfKept = (item: Item): void => {
    const isBlank = item === null;
    const isErr = isError(item);
    if ((ignore === 1 || ignore === 3) && isBlank) return;
    if ((ignore === 2 || ignore === 3) && isErr) return;
    collected.push(item);
  };
  if (byCol) {
    for (let c = 0; c < w; c += 1) {
      for (let r = 0; r < h; r += 1) pushIfKept(rows[r]?.[c] ?? null);
    }
  } else {
    for (let r = 0; r < h; r += 1) {
      for (let c = 0; c < w; c += 1) pushIfKept(rows[r]?.[c] ?? null);
    }
  }
  if (collected.length === 0) return error('#CALC!');
  return asRow ? arrayOf([collected]) : arrayOf(collected.map((item) => [item]));
}
registerFunction('TOCOL', ([arr, ignore, byCol]) => toVector(arr, ignore, byCol, false));
registerFunction('TOROW', ([arr, ignore, byCol]) => toVector(arr, ignore, byCol, true));

registerFunction('CHOOSECOLS', ([arrayArg, ...colArgs]) => {
  if (arrayArg === undefined || isLambda(arrayArg) || colArgs.length === 0) return error('#VALUE!');
  const rows = toRows(arrayArg);
  const w = widthOf(rows);
  const indices: number[] = [];
  for (const arg of colArgs) {
    const idx = intArg(arg, 0);
    if (isError(idx)) return idx;
    const resolved = idx > 0 ? idx - 1 : idx < 0 ? w + idx : -1;
    if (resolved < 0 || resolved >= w) return error('#VALUE!');
    indices.push(resolved);
  }
  return arrayOf(rows.map((row) => indices.map((c) => row[c] ?? null)));
});

registerFunction('CHOOSEROWS', ([arrayArg, ...rowArgs]) => {
  if (arrayArg === undefined || isLambda(arrayArg) || rowArgs.length === 0) return error('#VALUE!');
  const rows = toRows(arrayArg);
  const h = rows.length;
  const out: Item[][] = [];
  for (const arg of rowArgs) {
    const idx = intArg(arg, 0);
    if (isError(idx)) return idx;
    const resolved = idx > 0 ? idx - 1 : idx < 0 ? h + idx : -1;
    if (resolved < 0 || resolved >= h) return error('#VALUE!');
    out.push([...rows[resolved]!]);
  }
  return arrayOf(out);
});

registerFunction('EXPAND', ([arrayArg, rowsArg, colsArg, padArg]) => {
  if (arrayArg === undefined || isLambda(arrayArg)) return error('#VALUE!');
  const rows = toRows(arrayArg);
  const h = rows.length;
  const w = widthOf(rows);
  const targetH = rowsArg === undefined ? h : intArg(rowsArg, h);
  const targetW = colsArg === undefined ? w : intArg(colsArg, w);
  if (isError(targetH)) return targetH;
  if (isError(targetW)) return targetW;
  if (targetH < h || targetW < w) return error('#VALUE!');
  if (targetH * targetW > MAX_ARRAY_CELLS) return error('#NUM!');
  const pad = padArg === undefined ? error('#N/A') : (scalar(padArg) ?? error('#N/A'));
  const out: Item[][] = [];
  for (let r = 0; r < targetH; r += 1) {
    const row: Item[] = [];
    for (let c = 0; c < targetW; c += 1) {
      row.push(r < h && c < w ? (rows[r]?.[c] ?? null) : pad);
    }
    out.push(row);
  }
  return arrayOf(out);
});

registerFunction('WRAPROWS', ([vecArg, countArg, padArg]) => {
  if (vecArg === undefined || isLambda(vecArg)) return error('#VALUE!');
  const rows = toRows(vecArg);
  if (rows.length !== 1 && widthOf(rows) !== 1) return error('#VALUE!');
  const wrapCount = intArg(countArg, 0);
  if (isError(wrapCount)) return wrapCount;
  if (wrapCount < 1) return error('#NUM!');
  const items = flatItems(vecArg);
  const pad = padArg === undefined ? error('#N/A') : (scalar(padArg) ?? error('#N/A'));
  const out: Item[][] = [];
  for (let i = 0; i < items.length; i += wrapCount) {
    const slice = items.slice(i, i + wrapCount);
    while (slice.length < wrapCount) slice.push(pad);
    out.push(slice);
  }
  return arrayOf(out);
});

registerFunction('WRAPCOLS', ([vecArg, countArg, padArg]) => {
  if (vecArg === undefined || isLambda(vecArg)) return error('#VALUE!');
  const rows = toRows(vecArg);
  if (rows.length !== 1 && widthOf(rows) !== 1) return error('#VALUE!');
  const wrapCount = intArg(countArg, 0);
  if (isError(wrapCount)) return wrapCount;
  if (wrapCount < 1) return error('#NUM!');
  const items = flatItems(vecArg);
  const pad = padArg === undefined ? error('#N/A') : (scalar(padArg) ?? error('#N/A'));
  const cols = Math.ceil(items.length / wrapCount);
  const out: Item[][] = Array.from({ length: wrapCount }, () => new Array<Item>(cols).fill(pad));
  for (let i = 0; i < items.length; i += 1) {
    out[i % wrapCount]![Math.floor(i / wrapCount)] = items[i]!;
  }
  return arrayOf(out);
});

// ---------------------------------------------------------------------------
// Math & logical extensions
// ---------------------------------------------------------------------------

function roundDirected(val: number, digits: number, awayFromZero: boolean): number | FormulaError {
  if (val === 0) return 0;
  const d = Math.trunc(digits);
  const factor = 10 ** Math.abs(d);
  if (!Number.isFinite(factor) || factor === 0) return d < 0 ? 0 : val;
  const scaled = d >= 0 ? Math.abs(val) * factor : Math.abs(val) / factor;
  const adjusted = awayFromZero ? Math.ceil(scaled - 1e-12) : Math.floor(scaled + 1e-12);
  const result = d >= 0 ? adjusted / factor : adjusted * factor;
  return finite(Math.sign(val) * result);
}

registerFunction('ROUNDUP', ([nArg, dArg]) => {
  const n = numArg(nArg);
  const d = intArg(dArg, 0);
  if (isError(n)) return n;
  if (isError(d)) return d;
  return roundDirected(n, d, true);
});

registerFunction('ROUNDDOWN', ([nArg, dArg]) => {
  const n = numArg(nArg);
  const d = intArg(dArg, 0);
  if (isError(n)) return n;
  if (isError(d)) return d;
  return roundDirected(n, d, false);
});

registerFunction('TRUNC', ([nArg, dArg]) => {
  const n = numArg(nArg);
  const d = intArg(dArg, 0);
  if (isError(n)) return n;
  if (isError(d)) return d;
  return roundDirected(n, d, false);
});

registerFunction('CEILING', ([nArg, sigArg]) => {
  const n = numArg(nArg);
  const sig = numArg(sigArg, 1);
  if (isError(n)) return n;
  if (isError(sig)) return sig;
  if (sig === 0) return 0;
  if (n > 0 && sig < 0) return error('#NUM!');
  return finite(Math.ceil(n / sig) * sig);
});

registerFunction('FLOOR', ([nArg, sigArg]) => {
  const n = numArg(nArg);
  const sig = numArg(sigArg, 1);
  if (isError(n)) return n;
  if (isError(sig)) return sig;
  if (sig === 0) return error('#DIV/0!');
  if (n > 0 && sig < 0) return error('#NUM!');
  return finite(Math.floor(n / sig) * sig);
});

registerFunction('MROUND', ([nArg, multArg]) => {
  const n = numArg(nArg);
  const mult = numArg(multArg);
  if (isError(n)) return n;
  if (isError(mult)) return mult;
  if (mult === 0) return 0;
  if (Math.sign(n) !== 0 && Math.sign(n) !== Math.sign(mult)) return error('#NUM!');
  return finite(Math.round(n / mult) * mult);
});

registerFunction('EXP', ([nArg]) => {
  const n = numArg(nArg);
  return isError(n) ? n : finite(Math.exp(n));
});

registerFunction('LN', ([nArg]) => {
  const n = numArg(nArg);
  if (isError(n)) return n;
  return n <= 0 ? error('#NUM!') : finite(Math.log(n));
});

registerFunction('LOG10', ([nArg]) => {
  const n = numArg(nArg);
  if (isError(n)) return n;
  return n <= 0 ? error('#NUM!') : finite(Math.log10(n));
});

registerFunction('LOG', ([nArg, baseArg]) => {
  const n = numArg(nArg);
  const base = numArg(baseArg, 10);
  if (isError(n)) return n;
  if (isError(base)) return base;
  if (n <= 0 || base <= 0 || base === 1) return error('#NUM!');
  return finite(Math.log(n) / Math.log(base));
});

registerFunction('SIGN', ([nArg]) => {
  const n = numArg(nArg);
  return isError(n) ? n : Math.sign(n);
});

registerFunction('PI', (args) => (args.length === 0 ? Math.PI : error('#VALUE!')));
registerFunction('SIN', ([nArg]) => {
  const n = numArg(nArg);
  return isError(n) ? n : finite(Math.sin(n));
});
registerFunction('COS', ([nArg]) => {
  const n = numArg(nArg);
  return isError(n) ? n : finite(Math.cos(n));
});
registerFunction('TAN', ([nArg]) => {
  const n = numArg(nArg);
  return isError(n) ? n : finite(Math.tan(n));
});

registerFunction('PRODUCT', (args) => {
  const nums = collectNums(args);
  if (isError(nums)) return nums;
  if (nums.length === 0) return 0;
  let p = 1;
  for (const n of nums) p *= n;
  return finite(p);
});

registerFunction('XOR', (args) => {
  let odd = false;
  let seen = 0;
  for (const arg of args) {
    if (arg === undefined) continue;
    if (isLambda(arg)) return error('#CALC!');
    if (isArray(arg)) {
      for (const item of flatItems(arg)) {
        if (isError(item)) return item;
        if (typeof item === 'boolean') {
          seen += 1;
          if (item) odd = !odd;
        } else if (typeof item === 'number') {
          seen += 1;
          if (item !== 0) odd = !odd;
        }
      }
      continue;
    }
    const b = toBoolean(arg);
    if (isError(b)) return b;
    seen += 1;
    if (b) odd = !odd;
  }
  return seen === 0 ? error('#VALUE!') : odd;
});

// ---------------------------------------------------------------------------
// Text functions
// ---------------------------------------------------------------------------

registerFunction('LEFT', ([textArg, countArg]) => {
  const text = strArg(textArg);
  if (isError(text)) return text;
  const count = intArg(countArg, 1);
  if (isError(count)) return count;
  if (count < 0) return error('#VALUE!');
  return text.slice(0, count);
});

registerFunction('RIGHT', ([textArg, countArg]) => {
  const text = strArg(textArg);
  if (isError(text)) return text;
  const count = intArg(countArg, 1);
  if (isError(count)) return count;
  if (count < 0) return error('#VALUE!');
  return count === 0 ? '' : text.slice(-count);
});

registerFunction('MID', ([textArg, startArg, countArg]) => {
  const text = strArg(textArg);
  if (isError(text)) return text;
  const start = intArg(startArg, 0);
  const count = intArg(countArg, 0);
  if (isError(start)) return start;
  if (isError(count)) return count;
  if (start < 1 || count < 0) return error('#VALUE!');
  return text.slice(start - 1, start - 1 + count);
});

registerFunction('FIND', ([needleArg, hayArg, startArg]) => {
  const needle = strArg(needleArg);
  const hay = strArg(hayArg);
  if (isError(needle)) return needle;
  if (isError(hay)) return hay;
  const start = intArg(startArg, 1);
  if (isError(start)) return start;
  if (start < 1 || start > hay.length + 1) return error('#VALUE!');
  const idx = hay.indexOf(needle, start - 1);
  return idx < 0 ? error('#VALUE!') : idx + 1;
});

registerFunction('SEARCH', ([needleArg, hayArg, startArg]) => {
  const needle = strArg(needleArg);
  const hay = strArg(hayArg);
  if (isError(needle)) return needle;
  if (isError(hay)) return hay;
  const start = intArg(startArg, 1);
  if (isError(start)) return start;
  if (start < 1 || start > hay.length + 1) return error('#VALUE!');
  const sub = hay.slice(start - 1);
  if (/[*?~]/.test(needle)) {
    let pattern = '';
    for (let i = 0; i < needle.length; i += 1) {
      const ch = needle[i]!;
      if (ch === '~' && i + 1 < needle.length) {
        i += 1;
        pattern += needle[i]!.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      } else if (ch === '*') pattern += '.*?';
      else if (ch === '?') pattern += '.';
      else pattern += ch.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    }
    const m = new RegExp(pattern, 'i').exec(sub);
    return m === null ? error('#VALUE!') : start + m.index;
  }
  const idx = sub.toLowerCase().indexOf(needle.toLowerCase());
  return idx < 0 ? error('#VALUE!') : start + idx;
});

registerFunction('SUBSTITUTE', ([textArg, oldArg, newArg, instanceArg]) => {
  const text = strArg(textArg);
  const oldText = strArg(oldArg);
  const newText = strArg(newArg);
  if (isError(text)) return text;
  if (isError(oldText)) return oldText;
  if (isError(newText)) return newText;
  if (oldText === '') return text;
  if (instanceArg === undefined) return text.split(oldText).join(newText);
  const instance = intArg(instanceArg, 0);
  if (isError(instance)) return instance;
  if (instance < 1) return error('#VALUE!');
  let count = 0;
  let pos = 0;
  while (pos <= text.length) {
    const found = text.indexOf(oldText, pos);
    if (found < 0) return text;
    count += 1;
    if (count === instance) {
      return text.slice(0, found) + newText + text.slice(found + oldText.length);
    }
    pos = found + oldText.length;
  }
  return text;
});

registerFunction('REPLACE', ([oldArg, startArg, countArg, newArg]) => {
  const text = strArg(oldArg);
  const start = intArg(startArg, 0);
  const count = intArg(countArg, 0);
  const replacement = strArg(newArg);
  if (isError(text)) return text;
  if (isError(start)) return start;
  if (isError(count)) return count;
  if (isError(replacement)) return replacement;
  if (start < 1 || count < 0) return error('#VALUE!');
  return text.slice(0, start - 1) + replacement + text.slice(start - 1 + count);
});

registerFunction('REPT', ([textArg, countArg]) => {
  const text = strArg(textArg);
  const count = intArg(countArg, 0);
  if (isError(text)) return text;
  if (isError(count)) return count;
  if (count < 0) return error('#VALUE!');
  if (text.length * count > 32_767) return error('#VALUE!');
  return text.repeat(count);
});

registerFunction('PROPER', ([textArg]) => {
  const text = strArg(textArg);
  if (isError(text)) return text;
  return text.toLowerCase().replace(/(^|[^\p{L}])(\p{L})/gu, (_, sep: string, letter: string) => sep + letter.toUpperCase());
});

registerFunction('VALUE', ([textArg]) => {
  const s = scalar(textArg);
  if (s === undefined) return error('#VALUE!');
  if (isError(s)) return s;
  if (typeof s === 'number') return s;
  const text = toText(s);
  if (isError(text)) return text;
  const cleaned = text.trim().replace(/\s+/g, '').replace(/,/g, '');
  if (cleaned.endsWith('%')) {
    const n = Number(cleaned.slice(0, -1));
    return Number.isFinite(n) ? n / 100 : error('#VALUE!');
  }
  const n = Number(cleaned);
  return cleaned !== '' && Number.isFinite(n) ? n : error('#VALUE!');
});

registerFunction('TEXTJOIN', ([delimArg, ignoreEmptyArg, ...rest]) => {
  const delim = strArg(delimArg);
  if (isError(delim)) return delim;
  const ignoreEmpty = boolArg(ignoreEmptyArg, true);
  if (isError(ignoreEmpty)) return ignoreEmpty;
  const parts: string[] = [];
  for (const arg of rest) {
    if (arg === undefined) continue;
    for (const item of flatItems(arg)) {
      if (isError(item)) return item;
      const text = toText(item);
      if (isError(text)) return text;
      if (ignoreEmpty && text === '') continue;
      parts.push(text);
    }
  }
  return parts.join(delim);
});

registerFunction('TEXTBEFORE', ([textArg, delimArg, instanceArg]) => {
  const text = strArg(textArg);
  const delim = strArg(delimArg);
  const instance = intArg(instanceArg, 1);
  if (isError(text)) return text;
  if (isError(delim)) return delim;
  if (isError(instance)) return instance;
  if (delim === '') return '';
  if (instance === 0) return error('#VALUE!');
  const parts = text.split(delim);
  if (parts.length <= 1) return error('#N/A');
  const idx = instance > 0 ? instance : parts.length + instance;
  if (idx < 1 || idx >= parts.length) return error('#N/A');
  return parts.slice(0, idx).join(delim);
});

registerFunction('TEXTAFTER', ([textArg, delimArg, instanceArg]) => {
  const text = strArg(textArg);
  const delim = strArg(delimArg);
  const instance = intArg(instanceArg, 1);
  if (isError(text)) return text;
  if (isError(delim)) return delim;
  if (isError(instance)) return instance;
  if (delim === '') return text;
  if (instance === 0) return error('#VALUE!');
  const parts = text.split(delim);
  if (parts.length <= 1) return error('#N/A');
  const idx = instance > 0 ? instance : parts.length + instance;
  if (idx < 1 || idx >= parts.length) return error('#N/A');
  return parts.slice(idx).join(delim);
});

registerFunction('TEXTSPLIT', ([textArg, colDelimArg, rowDelimArg, ignoreEmptyArg]) => {
  const text = strArg(textArg);
  if (isError(text)) return text;
  const colDelim = colDelimArg === undefined ? undefined : strArg(colDelimArg);
  const rowDelim = rowDelimArg === undefined ? undefined : strArg(rowDelimArg);
  if (colDelim !== undefined && isError(colDelim)) return colDelim;
  if (rowDelim !== undefined && isError(rowDelim)) return rowDelim;
  const ignoreEmpty = boolArg(ignoreEmptyArg, false);
  if (isError(ignoreEmpty)) return ignoreEmpty;

  let lines = rowDelim !== undefined && rowDelim !== '' ? text.split(rowDelim) : [text];
  if (ignoreEmpty) lines = lines.filter((line) => line !== '');
  const grid = lines.map((line) => {
    let cols = colDelim !== undefined && colDelim !== '' ? line.split(colDelim) : [line];
    if (ignoreEmpty) cols = cols.filter((cell) => cell !== '');
    return cols;
  });
  const width = grid.reduce((m, row) => Math.max(m, row.length), 0);
  if (grid.length === 0 || width === 0) return error('#CALC!');
  return arrayOf(grid.map((row) => Array.from({ length: width }, (_, i) => row[i] ?? error('#N/A'))));
});

registerFunction('TEXT', ([valArg, fmtArg]) => {
  const val = scalar(valArg);
  const fmt = strArg(fmtArg);
  if (val === undefined || isError(fmt)) return isError(fmt) ? fmt : error('#VALUE!');
  if (isError(val)) return val;
  if (typeof val === 'string') return val;
  const num = toNumber(val);
  if (isError(num)) return num;

  // Date formats (yyyy-mm-dd, dd/mm/yyyy, mm/dd/yyyy)
  if (/[ymd]/i.test(fmt) && !/[0#%]/.test(fmt)) {
    const whole = Math.floor(num);
    if (whole < 0) return error('#VALUE!');
    try {
      const parts = serialToParts(whole, '1900');
      const pad2 = (n: number): string => String(n).padStart(2, '0');
      return fmt
        .replace(/yyyy/gi, String(parts.year).padStart(4, '0'))
        .replace(/yy/gi, String(parts.year).slice(-2))
        .replace(/mm/gi, pad2(parts.month))
        .replace(/dd/gi, pad2(parts.day));
    } catch {
      return error('#VALUE!');
    }
  }

  const isPercent = fmt.includes('%');
  const scaled = isPercent ? num * 100 : num;
  const dotIdx = fmt.indexOf('.');
  let decimals = 0;
  if (dotIdx >= 0) {
    for (let i = dotIdx + 1; i < fmt.length; i += 1) {
      if (fmt[i] === '0' || fmt[i] === '#') decimals += 1;
      else break;
    }
  }
  const useThousands = fmt.includes(',');
  const fixed = scaled.toFixed(decimals);
  let formatted = fixed;
  if (useThousands) {
    const [intPart, decPart] = fixed.split('.');
    const grouped = intPart!.replace(/\B(?=(\d{3})+(?!\d))/g, ',');
    formatted = decPart === undefined ? grouped : `${grouped}.${decPart}`;
  }
  return isPercent ? `${formatted}%` : formatted;
});

// ---------------------------------------------------------------------------
// Date functions (1900 serial system via @cellforge/model — zero JS Date!)
// ---------------------------------------------------------------------------

function isLeapYear(year: number): boolean {
  return (year % 4 === 0 && year % 100 !== 0) || year % 400 === 0;
}

function daysInMonth(year: number, month: number): number {
  const table = [31, isLeapYear(year) ? 29 : 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];
  return table[month - 1] ?? 30;
}

/** Normalizes arbitrary `(year, month, day)` with overflow/underflow into an Excel 1900 serial. */
function excelDateSerial(rawYear: number, rawMonth: number, rawDay: number): number | FormulaError {
  if (!Number.isFinite(rawYear) || !Number.isFinite(rawMonth) || !Number.isFinite(rawDay)) return error('#NUM!');
  let year = Math.trunc(rawYear);
  if (year < 0 || year >= 10_000) return error('#NUM!');
  if (year < 1900) year += 1900;

  const totalMonths = year * 12 + (Math.trunc(rawMonth) - 1);
  const normYear = Math.floor(totalMonths / 12);
  const normMonth = ((totalMonths % 12) + 12) % 12 + 1;
  if (normYear < 1900) return error('#NUM!');

  try {
    const firstOfMonth = partsToSerial({ year: normYear, month: normMonth, day: 1 }, '1900');
    const result = firstOfMonth + (Math.trunc(rawDay) - 1);
    return result < 0 ? error('#NUM!') : result;
  } catch {
    return error('#NUM!');
  }
}

registerFunction('DATE', ([yArg, mArg, dArg]) => {
  const y = numArg(yArg);
  const m = numArg(mArg);
  const d = numArg(dArg);
  if (isError(y)) return y;
  if (isError(m)) return m;
  if (isError(d)) return d;
  return excelDateSerial(y, m, d);
});

registerFunction('YEAR', ([serialArg]) => {
  const n = numArg(serialArg);
  if (isError(n)) return n;
  const whole = Math.floor(n);
  if (whole < 0) return error('#NUM!');
  try {
    return serialToParts(whole, '1900').year;
  } catch {
    return error('#NUM!');
  }
});

registerFunction('MONTH', ([serialArg]) => {
  const n = numArg(serialArg);
  if (isError(n)) return n;
  const whole = Math.floor(n);
  if (whole < 0) return error('#NUM!');
  try {
    return serialToParts(whole, '1900').month;
  } catch {
    return error('#NUM!');
  }
});

registerFunction('DAY', ([serialArg]) => {
  const n = numArg(serialArg);
  if (isError(n)) return n;
  const whole = Math.floor(n);
  if (whole < 0) return error('#NUM!');
  try {
    return serialToParts(whole, '1900').day;
  } catch {
    return error('#NUM!');
  }
});

registerFunction('EDATE', ([serialArg, monthsArg]) => {
  const n = numArg(serialArg);
  const months = intArg(monthsArg, 0);
  if (isError(n)) return n;
  if (isError(months)) return months;
  const whole = Math.floor(n);
  if (whole < 0) return error('#NUM!');
  try {
    const p = serialToParts(whole, '1900');
    const total = p.year * 12 + (p.month - 1) + months;
    const ny = Math.floor(total / 12);
    const nm = ((total % 12) + 12) % 12 + 1;
    const nd = Math.min(p.day, daysInMonth(ny, nm));
    return partsToSerial({ year: ny, month: nm, day: Math.max(1, nd) }, '1900');
  } catch {
    return error('#NUM!');
  }
});

registerFunction('EOMONTH', ([serialArg, monthsArg]) => {
  const n = numArg(serialArg);
  const months = intArg(monthsArg, 0);
  if (isError(n)) return n;
  if (isError(months)) return months;
  const whole = Math.floor(n);
  if (whole < 0) return error('#NUM!');
  try {
    const p = serialToParts(whole, '1900');
    const total = p.year * 12 + (p.month - 1) + months;
    const ny = Math.floor(total / 12);
    const nm = ((total % 12) + 12) % 12 + 1;
    return partsToSerial({ year: ny, month: nm, day: daysInMonth(ny, nm) }, '1900');
  } catch {
    return error('#NUM!');
  }
});

/** Day of week for a 1900-system serial: 0 = Saturday, 1 = Sunday, ..., 6 = Friday (serial 1 = 1900-01-01 Sunday). */
function serialDayOfWeekSun0(serial: number): number {
  // Serial 1 = Sun 1900-01-01, serial 60 = phantom, serial 61 = Thu 1900-03-01 -> (61 + 6) % 7 = 4 (Thursday).
  const adjusted = serial <= 60 ? serial : serial - 1;
  return ((adjusted % 7) + 7) % 7; // 0 = Sun, 1 = Mon, ..., 6 = Sat for serial >= 61; check serial 61: 60%7 = 4 (Thu)!
}

registerFunction('WEEKDAY', ([serialArg, returnTypeArg]) => {
  const n = numArg(serialArg);
  const rt = intArg(returnTypeArg, 1);
  if (isError(n)) return n;
  if (isError(rt)) return rt;
  const whole = Math.floor(n);
  if (whole < 0) return error('#NUM!');
  const sun0 = serialDayOfWeekSun0(whole);
  if (rt === 1) return sun0 + 1; // 1=Sun .. 7=Sat
  if (rt === 2) return sun0 === 0 ? 7 : sun0; // 1=Mon .. 7=Sun
  if (rt === 3) return sun0 === 0 ? 6 : sun0 - 1; // 0=Mon .. 6=Sun
  return error('#NUM!');
});

registerFunction('DAYS', ([endArg, startArg]) => {
  const e = numArg(endArg);
  const s = numArg(startArg);
  if (isError(e)) return e;
  if (isError(s)) return s;
  return Math.floor(e) - Math.floor(s);
});

registerFunction('DATEDIF', ([startArg, endArg, unitArg]) => {
  const s = numArg(startArg);
  const e = numArg(endArg);
  const unit = strArg(unitArg);
  if (isError(s)) return s;
  if (isError(e)) return e;
  if (isError(unit)) return unit;
  const sDay = Math.floor(s);
  const eDay = Math.floor(e);
  if (sDay < 0 || eDay < sDay) return error('#NUM!');
  try {
    const p1 = serialToParts(sDay, '1900');
    const p2 = serialToParts(eDay, '1900');
    switch (unit.toUpperCase()) {
      case 'D':
        return eDay - sDay;
      case 'M': {
        let months = (p2.year - p1.year) * 12 + (p2.month - p1.month);
        if (p2.day < p1.day) months -= 1;
        return months;
      }
      case 'Y': {
        let years = p2.year - p1.year;
        if (p2.month < p1.month || (p2.month === p1.month && p2.day < p1.day)) years -= 1;
        return years;
      }
      case 'YM': {
        let m = p2.month - p1.month;
        if (p2.day < p1.day) m -= 1;
        return ((m % 12) + 12) % 12;
      }
      default:
        return error('#NUM!');
    }
  } catch {
    return error('#NUM!');
  }
});

registerFunction('NETWORKDAYS', ([startArg, endArg, holidaysArg]) => {
  const s = numArg(startArg);
  const e = numArg(endArg);
  if (isError(s)) return s;
  if (isError(e)) return e;
  const holidays = new Set<number>();
  if (holidaysArg !== undefined) {
    const nums = collectNums([holidaysArg]);
    if (isError(nums)) return nums;
    for (const h of nums) holidays.add(Math.floor(h));
  }
  const sDay = Math.floor(s);
  const eDay = Math.floor(e);
  const step = sDay <= eDay ? 1 : -1;
  const countDays = Math.abs(eDay - sDay);
  if (countDays > 200_000) return error('#NUM!');
  let total = 0;
  for (let d = sDay; ; d += step) {
    const dow = serialDayOfWeekSun0(d);
    if (dow !== 0 && dow !== 6 && !holidays.has(d)) total += step;
    if (d === eDay) break;
  }
  return total;
});

// ---------------------------------------------------------------------------
// Financial functions
// ---------------------------------------------------------------------------

registerFunction('PMT', ([rateArg, nperArg, pvArg, fvArg, typeArg]) => {
  const rate = numArg(rateArg);
  const nper = numArg(nperArg);
  const pv = numArg(pvArg);
  const fv = numArg(fvArg, 0);
  const type = intArg(typeArg, 0);
  if (isError(rate)) return rate;
  if (isError(nper)) return nper;
  if (isError(pv)) return pv;
  if (isError(fv)) return fv;
  if (isError(type)) return type;
  if (nper === 0) return error('#NUM!');
  if (rate === 0) return finite(-(pv + fv) / nper);
  const factor = (1 + rate) ** nper;
  return finite((-(pv * factor + fv) * rate) / ((1 + rate * (type ? 1 : 0)) * (factor - 1)));
});

registerFunction('FV', ([rateArg, nperArg, pmtArg, pvArg, typeArg]) => {
  const rate = numArg(rateArg);
  const nper = numArg(nperArg);
  const pmt = numArg(pmtArg);
  const pv = numArg(pvArg, 0);
  const type = intArg(typeArg, 0);
  if (isError(rate)) return rate;
  if (isError(nper)) return nper;
  if (isError(pmt)) return pmt;
  if (isError(pv)) return pv;
  if (isError(type)) return type;
  if (rate === 0) return finite(-(pv + pmt * nper));
  const factor = (1 + rate) ** nper;
  return finite(-(pv * factor + pmt * (1 + rate * (type ? 1 : 0)) * ((factor - 1) / rate)));
});

registerFunction('PV', ([rateArg, nperArg, pmtArg, fvArg, typeArg]) => {
  const rate = numArg(rateArg);
  const nper = numArg(nperArg);
  const pmt = numArg(pmtArg);
  const fv = numArg(fvArg, 0);
  const type = intArg(typeArg, 0);
  if (isError(rate)) return rate;
  if (isError(nper)) return nper;
  if (isError(pmt)) return pmt;
  if (isError(fv)) return fv;
  if (isError(type)) return type;
  if (rate === 0) return finite(-(fv + pmt * nper));
  const factor = (1 + rate) ** nper;
  return finite(-(fv + pmt * (1 + rate * (type ? 1 : 0)) * ((factor - 1) / rate)) / factor);
});

registerFunction('NPER', ([rateArg, pmtArg, pvArg, fvArg, typeArg]) => {
  const rate = numArg(rateArg);
  const pmt = numArg(pmtArg);
  const pv = numArg(pvArg);
  const fv = numArg(fvArg, 0);
  const type = intArg(typeArg, 0);
  if (isError(rate)) return rate;
  if (isError(pmt)) return pmt;
  if (isError(pv)) return pv;
  if (isError(fv)) return fv;
  if (isError(type)) return type;
  if (rate === 0) return pmt === 0 ? error('#DIV/0!') : finite(-(pv + fv) / pmt);
  const z = pmt * (1 + rate * (type ? 1 : 0));
  const num = z - fv * rate;
  const den = pv * rate + z;
  if (num / den <= 0) return error('#NUM!');
  return finite(Math.log(num / den) / Math.log(1 + rate));
});

registerFunction('NPV', ([rateArg, ...cashflowArgs]) => {
  const rate = numArg(rateArg);
  if (isError(rate)) return rate;
  if (rate <= -1) return error('#DIV/0!');
  const flows = collectNums(cashflowArgs);
  if (isError(flows)) return flows;
  let total = 0;
  for (let i = 0; i < flows.length; i += 1) {
    total += flows[i]! / (1 + rate) ** (i + 1);
  }
  return finite(total);
});

registerFunction('IRR', ([valuesArg, guessArg]) => {
  if (valuesArg === undefined) return error('#VALUE!');
  const flows = collectNums([valuesArg]);
  if (isError(flows)) return flows;
  if (flows.length < 2) return error('#NUM!');
  const hasPos = flows.some((f) => f > 0);
  const hasNeg = flows.some((f) => f < 0);
  if (!hasPos || !hasNeg) return error('#NUM!');
  const guess = numArg(guessArg, 0.1);
  if (isError(guess)) return guess;

  let rate = guess;
  for (let iter = 0; iter < 100; iter += 1) {
    let f = 0;
    let df = 0;
    for (let t = 0; t < flows.length; t += 1) {
      const denom = (1 + rate) ** t;
      if (!Number.isFinite(denom) || denom === 0) return error('#NUM!');
      f += flows[t]! / denom;
      if (t > 0) df -= (t * flows[t]!) / ((1 + rate) ** (t + 1));
    }
    if (Math.abs(f) < 1e-10) return finite(rate);
    if (Math.abs(df) < 1e-14) break;
    const next = rate - f / df;
    if (!Number.isFinite(next) || next <= -1) return error('#NUM!');
    if (Math.abs(next - rate) < 1e-10) return finite(next);
    rate = next;
  }
  return error('#NUM!');
});
}
