/**
 * Palier 4 Excel function library (+115 native Excel functions).
 *
 * Covers dynamic reference/grouping (`ADDRESS`, `HYPERLINK`, `PERCENTOF`,
 * `GROUPBY`, `PIVOTBY`), advanced finance (`XIRR`, `XNPV`, `RATE`, `EFFECT`,
 * `NOMINAL`, `SLN`, `SYD`, `DB`, `DDB`, `IPMT`, `PPMT`, `CUMIPMT`, `CUMPRINC`,
 * `MIRR`), probability & statistics (`NORM.*`, `LOGNORM.DIST`, `EXPON.DIST`,
 * `POISSON.DIST`, `BINOM.DIST`, `CHISQ.DIST`, `T.DIST*`, `CONFIDENCE.NORM`,
 * `CORREL`, `COVARIANCE.*`, `SLOPE`, `INTERCEPT`, `RSQ`, `FORECAST*`, `TREND`,
 * `LINEST`, `VAR.*`, `AVEDEV`, `GEOMEAN`, `HARMEAN`, `TRIMMEAN`, `MODE*`,
 * `QUARTILE*`, `PERCENTRANK.INC`, `SKEW`, `KURT`, `COUNTBLANK`), math/trig/
 * combinatorics/engineering/bitwise, text/regex/info, and date/time serials.
 */

import {
  EXCEL_ERROR_VALUES,
  columnIndexToName,
  partsToSerial,
  quoteSheetName,
  serialToParts,
} from '@cellforge/model';

import type { FunctionContext, SheetFunction } from './functions.js';
import {
  MAX_ARRAY_CELLS,
  arrayOf,
  error,
  isArray,
  isError,
  isLambda,
  toBoolean,
  toNumber,
  toRows,
  toText,
  type FormulaError,
  type Item,
  type Value,
} from './values.js';

type Args = readonly (Value | undefined)[];

/** Registers all Palier 4 Excel functions into the evaluator registry. */
export function registerPalier4Functions(
  register: (name: string, implementation: SheetFunction) => void,
): void {
  const finite = (n: number): number | FormulaError =>
    Number.isFinite(n) ? (n === 0 ? 0 : n) : error('#NUM!');

  const scalar = (value: Value | undefined): Item | FormulaError | undefined => {
    if (value === undefined) return undefined;
    if (isLambda(value)) return error('#CALC!');
    if (isArray(value)) {
      return value.rows.length === 1 && value.rows[0]?.length === 1
        ? (value.rows[0][0] ?? null)
        : error('#VALUE!');
    }
    return value;
  };

  const numArg = (value: Value | undefined, fallback?: number): number | FormulaError => {
    const s = scalar(value);
    if (s === undefined) return fallback === undefined ? error('#VALUE!') : fallback;
    return toNumber(s);
  };

  const intArg = (value: Value | undefined, fallback?: number): number | FormulaError => {
    const n = numArg(value, fallback);
    return isError(n) ? n : Math.trunc(n);
  };

  const strArg = (value: Value | undefined, fallback?: string): string | FormulaError => {
    const s = scalar(value);
    if (s === undefined) return fallback === undefined ? error('#VALUE!') : fallback;
    return toText(s);
  };

  const boolArg = (value: Value | undefined, fallback: boolean): boolean | FormulaError => {
    const s = scalar(value);
    if (s === undefined) return fallback;
    return toBoolean(s);
  };

  const collectNums = (args: Args): number[] | FormulaError => {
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
  };

  const pairedNums = (aVal: Value | undefined, bVal: Value | undefined): { xs: number[]; ys: number[] } | FormulaError => {
    if (aVal === undefined || bVal === undefined) return error('#VALUE!');
    if (isLambda(aVal) || isLambda(bVal)) return error('#CALC!');
    const aRows = toRows(aVal);
    const bRows = toRows(bVal);
    const aFlat = aRows.flat();
    const bFlat = bRows.flat();
    if (aFlat.length !== bFlat.length) return error('#N/A');
    const xs: number[] = [];
    const ys: number[] = [];
    for (let i = 0; i < aFlat.length; i += 1) {
      const a = aFlat[i]!;
      const b = bFlat[i]!;
      if (isError(a)) return a;
      if (isError(b)) return b;
      if (typeof a === 'number' && typeof b === 'number') {
        xs.push(a);
        ys.push(b);
      }
    }
    return { xs, ys };
  };

  // ---------------------------------------------------------------------------
  // Special math helpers (erf, normal CDF/inv, log-gamma, beta, chi-square)
  // ---------------------------------------------------------------------------

  const erf = (x: number): number => {
    const sign = x < 0 ? -1 : 1;
    const ax = Math.abs(x);
    const t = 1 / (1 + 0.3275911 * ax);
    const y =
      1 -
      (((((1.061405429 * t - 1.453152027) * t + 1.421413741) * t - 0.284496736) * t + 0.254829592) *
        t) *
        Math.exp(-ax * ax);
    return sign * y;
  };

  const normPdf = (z: number): number => Math.exp(-0.5 * z * z) / Math.sqrt(2 * Math.PI);
  const normCdf = (z: number): number => 0.5 * (1 + erf(z / Math.SQRT2));

  /** Acklam's rational approximation for standard normal quantile (error < 1.15e-9). */
  const normSInv = (p: number): number => {
    if (p <= 0 || p >= 1) return Number.NaN;
    const a = [-3.969683028665376e1, 2.209460984245205e2, -2.759285104469687e2, 1.38357751867269e2, -3.066479806614716e1, 2.506628277459239];
    const b = [-5.447609879822406e1, 1.615858368580409e2, -1.556989798598866e2, 6.680131188771972e1, -1.328068155288572e1];
    const c = [-7.784894002430293e-3, -3.223964580411365e-1, -2.400758277161838, -2.549732539343734, 4.374664141464968, 2.938163982698783];
    const d = [7.784695709041462e-3, 3.224671290700398e-1, 2.445134137142996, 3.754408661907416];
    const pLow = 0.02425;
    const pHigh = 1 - pLow;
    if (p < pLow) {
      const q = Math.sqrt(-2 * Math.log(p));
      return (((((c[0]! * q + c[1]!) * q + c[2]!) * q + c[3]!) * q + c[4]!) * q + c[5]!) /
        ((((d[0]! * q + d[1]!) * q + d[2]!) * q + d[3]!) * q + 1);
    }
    if (p <= pHigh) {
      const q = p - 0.5;
      const r = q * q;
      return ((((((a[0]! * r + a[1]!) * r + a[2]!) * r + a[3]!) * r + a[4]!) * r + a[5]!) * q) /
        (((((b[0]! * r + b[1]!) * r + b[2]!) * r + b[3]!) * r + b[4]!) * r + 1);
    }
    const q = Math.sqrt(-2 * Math.log(1 - p));
    return -(((((c[0]! * q + c[1]!) * q + c[2]!) * q + c[3]!) * q + c[4]!) * q + c[5]!) /
      ((((d[0]! * q + d[1]!) * q + d[2]!) * q + d[3]!) * q + 1);
  };

  /** Lanczos approximation of ln(Gamma(z)). */
  const logGamma = (z: number): number => {
    const g = 7;
    const p = [
      0.99999999999980993, 676.5203681218851, -1259.1392167224028, 771.32342877765313,
      -176.61502916214059, 12.507343278686905, -0.13857109526572012, 9.9843695780195716e-6,
      1.5056327351493116e-7,
    ];
    if (z < 0.5) return Math.log(Math.PI / Math.sin(Math.PI * z)) - logGamma(1 - z);
    const zm = z - 1;
    let x = p[0]!;
    for (let i = 1; i < g + 2; i += 1) x += p[i]! / (zm + i);
    const t = zm + g + 0.5;
    return 0.5 * Math.log(2 * Math.PI) + (zm + 0.5) * Math.log(t) - t + Math.log(x);
  };

  /** Regularized lower incomplete gamma P(a, x). */
  const lowerGammaP = (a: number, x: number): number => {
    if (x <= 0) return 0;
    if (x < a + 1) {
      let ap = a;
      let sum = 1 / a;
      let del = sum;
      for (let n = 1; n <= 200; n += 1) {
        ap += 1;
        del *= x / ap;
        sum += del;
        if (Math.abs(del) < Math.abs(sum) * 1e-12) break;
      }
      return sum * Math.exp(-x + a * Math.log(x) - logGamma(a));
    }
    let b = x + 1 - a;
    let c = 1 / 1e-30;
    let d = 1 / b;
    let h = d;
    for (let i = 1; i <= 200; i += 1) {
      const an = -i * (i - a);
      b += 2;
      d = an * d + b;
      if (Math.abs(d) < 1e-30) d = 1e-30;
      c = b + an / c;
      if (Math.abs(c) < 1e-30) c = 1e-30;
      d = 1 / d;
      const del = d * c;
      h *= del;
      if (Math.abs(del - 1) < 1e-12) break;
    }
    return 1 - Math.exp(-x + a * Math.log(x) - logGamma(a)) * h;
  };

  /** Regularized incomplete beta I_x(a, b) via Lentz's continued fraction. */
  const regIncBeta = (x: number, a: number, b: number): number => {
    if (x <= 0) return 0;
    if (x >= 1) return 1;
    const bt = Math.exp(logGamma(a + b) - logGamma(a) - logGamma(b) + a * Math.log(x) + b * Math.log(1 - x));
    const betacf = (aa: number, bb: number, xx: number): number => {
      const qab = aa + bb;
      const qap = aa + 1;
      const qam = aa - 1;
      let c = 1;
      let d = 1 - (qab * xx) / qap;
      if (Math.abs(d) < 1e-30) d = 1e-30;
      d = 1 / d;
      let h = d;
      for (let m = 1; m <= 200; m += 1) {
        const m2 = 2 * m;
        let num = (m * (bb - m) * xx) / ((qam + m2) * (aa + m2));
        d = 1 + num * d;
        if (Math.abs(d) < 1e-30) d = 1e-30;
        c = 1 + num / c;
        if (Math.abs(c) < 1e-30) c = 1e-30;
        d = 1 / d;
        h *= d * c;
        num = (-(aa + m) * (qab + m) * xx) / ((aa + m2) * (qap + m2));
        d = 1 + num * d;
        if (Math.abs(d) < 1e-30) d = 1e-30;
        c = 1 + num / c;
        if (Math.abs(c) < 1e-30) c = 1e-30;
        d = 1 / d;
        const del = d * c;
        h *= del;
        if (Math.abs(del - 1) < 1e-12) break;
      }
      return h;
    };
    if (x < (a + 1) / (a + b + 2)) return (bt * betacf(a, b, x)) / a;
    return 1 - (bt * betacf(b, a, 1 - x)) / b;
  };

  // ---------------------------------------------------------------------------
  // Dynamic reference, lookup & grouping functions
  // ---------------------------------------------------------------------------

  register('ADDRESS', (args) => {
    if (args.length < 2 || args.length > 5) return error('#VALUE!');
    const rowNum = intArg(args[0]);
    const colNum = intArg(args[1]);
    const absNum = intArg(args[2], 1);
    const a1 = boolArg(args[3], true);
    const sheetText = args[4] === undefined ? undefined : strArg(args[4]);
    if (isError(rowNum)) return rowNum;
    if (isError(colNum)) return colNum;
    if (isError(absNum)) return absNum;
    if (isError(a1)) return a1;
    if (sheetText !== undefined && isError(sheetText)) return sheetText;
    if (rowNum < 1 || rowNum > 1_048_576 || colNum < 1 || colNum > 16_384) return error('#VALUE!');
    if (absNum < 1 || absNum > 4) return error('#VALUE!');

    let body: string;
    if (a1) {
      const col = columnIndexToName(colNum - 1);
      const colDollar = absNum === 1 || absNum === 3 ? '$' : '';
      const rowDollar = absNum === 1 || absNum === 2 ? '$' : '';
      body = `${colDollar}${col}${rowDollar}${rowNum}`;
    } else {
      const rPart = absNum === 1 || absNum === 2 ? `R${rowNum}` : `R[${rowNum}]`;
      const cPart = absNum === 1 || absNum === 3 ? `C${colNum}` : `C[${colNum}]`;
      body = `${rPart}${cPart}`;
    }
    if (sheetText === undefined || sheetText === '') return body;
    return `${quoteSheetName(sheetText)}!${body}`;
  });

  register('HYPERLINK', (args) => {
    if (args.length < 1 || args.length > 2) return error('#VALUE!');
    const url = strArg(args[0]);
    if (isError(url)) return url;
    if (args[1] === undefined) return url;
    const label = scalar(args[1]);
    return label === undefined ? url : label;
  });

  register('PERCENTOF', (args) => {
    if (args.length !== 2) return error('#VALUE!');
    const sub = collectNums([args[0]]);
    const all = collectNums([args[1]]);
    if (isError(sub)) return sub;
    if (isError(all)) return all;
    const sSum = sub.reduce((a, b) => a + b, 0);
    const aSum = all.reduce((a, b) => a + b, 0);
    if (aSum === 0) return error('#DIV/0!');
    return finite(sSum / aSum);
  });

  const aggregateGroupValues = (
    items: readonly Item[],
    aggArg: Value | undefined,
    context: FunctionContext,
  ): Item => {
    if (isLambda(aggArg)) {
      const res = context.apply(aggArg, [arrayOf(items.map((v) => [v]))]);
      if (isLambda(res)) return error('#CALC!');
      return isArray(res) ? (res.rows[0]?.[0] ?? null) : res;
    }
    const mode = (typeof aggArg === 'string' ? aggArg : 'SUM').toUpperCase();
    const nums = items.filter((v): v is number => typeof v === 'number' && Number.isFinite(v));
    if (mode === 'COUNT') return nums.length;
    if (mode === 'COUNTA') return items.filter((v) => v !== null && v !== '').length;
    if (nums.length === 0) return mode === 'SUM' ? 0 : error('#DIV/0!');
    if (mode === 'SUM') return nums.reduce((a, b) => a + b, 0);
    if (mode === 'AVERAGE') return nums.reduce((a, b) => a + b, 0) / nums.length;
    if (mode === 'MIN') return Math.min(...nums);
    if (mode === 'MAX') return Math.max(...nums);
    return error('#VALUE!');
  };

  register('GROUPBY', (args, context) => {
    if (args.length < 3 || args.length > 6) return error('#VALUE!');
    if (args[0] === undefined || args[1] === undefined) return error('#VALUE!');
    if (isLambda(args[0]) || isLambda(args[1])) return error('#VALUE!');
    const rowFields = toRows(args[0]);
    const values = toRows(args[1]);
    if (rowFields.length !== values.length || rowFields.length === 0) return error('#VALUE!');
    const fieldHeaders = intArg(args[3], 0);
    const totalDepth = intArg(args[4], 1);
    const sortOrder = intArg(args[5], 1);
    if (isError(fieldHeaders)) return fieldHeaders;
    if (isError(totalDepth)) return totalDepth;
    if (isError(sortOrder)) return sortOrder;

    const hasHeader = fieldHeaders >= 1;
    const startIdx = hasHeader ? 1 : 0;
    const groups = new Map<string, { keys: Item[]; vals: Item[] }>();
    for (let r = startIdx; r < rowFields.length; r += 1) {
      const kRow = rowFields[r]!;
      const keyStr = kRow.map((k) => (k === null ? '' : String(k))).join('\u0001');
      let entry = groups.get(keyStr);
      if (entry === undefined) {
        entry = { keys: kRow, vals: [] };
        groups.set(keyStr, entry);
      }
      entry.vals.push(values[r]?.[0] ?? null);
    }
    const rowsOut: Item[][] = [];
    if (hasHeader && fieldHeaders === 3) {
      rowsOut.push([...rowFields[0]!, values[0]?.[0] ?? 'Value']);
    }
    const entries = [...groups.values()];
    if (sortOrder !== 0) {
      const dir = sortOrder < 0 ? -1 : 1;
      entries.sort((a, b) => String(a.keys[0] ?? '').localeCompare(String(b.keys[0] ?? '')) * dir);
    }
    const allVals: Item[] = [];
    for (const g of entries) {
      allVals.push(...g.vals);
      rowsOut.push([...g.keys, aggregateGroupValues(g.vals, args[2], context)]);
    }
    if (totalDepth !== 0) {
      const totalRow: Item[] = Array.from({ length: rowFields[0]!.length }, (_, idx) => (idx === 0 ? 'Total' : ''));
      totalRow.push(aggregateGroupValues(allVals, args[2], context));
      rowsOut.push(totalRow);
    }
    return rowsOut.length === 0 ? error('#CALC!') : arrayOf(rowsOut);
  });

  register('PIVOTBY', (args, context) => {
    if (args.length < 4 || args.length > 6) return error('#VALUE!');
    if (args[0] === undefined || args[1] === undefined || args[2] === undefined) return error('#VALUE!');
    if (isLambda(args[0]) || isLambda(args[1]) || isLambda(args[2])) return error('#VALUE!');
    const rFields = toRows(args[0]);
    const cFields = toRows(args[1]);
    const vals = toRows(args[2]);
    if (rFields.length !== cFields.length || rFields.length !== vals.length || rFields.length === 0) {
      return error('#VALUE!');
    }
    const fieldHeaders = intArg(args[4], 0);
    const totalDepth = intArg(args[5], 1);
    if (isError(fieldHeaders)) return fieldHeaders;
    if (isError(totalDepth)) return totalDepth;
    const startIdx = fieldHeaders >= 1 ? 1 : 0;

    const rowKeys: string[] = [];
    const colKeys: string[] = [];
    const rowSet = new Set<string>();
    const colSet = new Set<string>();
    const buckets = new Map<string, Item[]>();
    for (let r = startIdx; r < rFields.length; r += 1) {
      const rk = String(rFields[r]?.[0] ?? '');
      const ck = String(cFields[r]?.[0] ?? '');
      if (!rowSet.has(rk)) {
        rowSet.add(rk);
        rowKeys.push(rk);
      }
      if (!colSet.has(ck)) {
        colSet.add(ck);
        colKeys.push(ck);
      }
      const key = `${rk}\u0001${ck}`;
      const list = buckets.get(key) ?? [];
      list.push(vals[r]?.[0] ?? null);
      buckets.set(key, list);
    }
    rowKeys.sort();
    colKeys.sort();
    const out: Item[][] = [['', ...colKeys, ...(totalDepth !== 0 ? ['Total'] : [])]];
    for (const rk of rowKeys) {
      const line: Item[] = [rk];
      const rowAll: Item[] = [];
      for (const ck of colKeys) {
        const list = buckets.get(`${rk}\u0001${ck}`) ?? [];
        rowAll.push(...list);
        line.push(list.length === 0 ? '' : aggregateGroupValues(list, args[3], context));
      }
      if (totalDepth !== 0) line.push(aggregateGroupValues(rowAll, args[3], context));
      out.push(line);
    }
    if (totalDepth !== 0) {
      const totalLine: Item[] = ['Total'];
      const grandAll: Item[] = [];
      for (const ck of colKeys) {
        const colAll: Item[] = [];
        for (const rk of rowKeys) colAll.push(...(buckets.get(`${rk}\u0001${ck}`) ?? []));
        grandAll.push(...colAll);
        totalLine.push(aggregateGroupValues(colAll, args[3], context));
      }
      totalLine.push(aggregateGroupValues(grandAll, args[3], context));
      out.push(totalLine);
    }
    return arrayOf(out);
  });

  // ---------------------------------------------------------------------------
  // Advanced Financial functions
  // ---------------------------------------------------------------------------

  const pmtCalc = (rate: number, nper: number, pv: number, fv: number, type: number): number => {
    if (rate === 0) return -(pv + fv) / nper;
    const factor = (1 + rate) ** nper;
    return (-(fv + pv * factor) * rate) / ((1 + rate * type) * (factor - 1));
  };

  const fvCalc = (rate: number, nper: number, pmt: number, pv: number, type: number): number => {
    if (rate === 0) return -(pv + pmt * nper);
    const factor = (1 + rate) ** nper;
    return -pv * factor - pmt * (1 + rate * type) * ((factor - 1) / rate);
  };

  register('XNPV', (args) => {
    if (args.length !== 3) return error('#VALUE!');
    const rate = numArg(args[0]);
    if (isError(rate)) return rate;
    if (rate <= -1) return error('#NUM!');
    const paired = pairedNums(args[1], args[2]);
    if (isError(paired)) return paired;
    if (paired.xs.length === 0) return error('#NUM!');
    const d0 = paired.ys[0]!;
    let total = 0;
    for (let i = 0; i < paired.xs.length; i += 1) {
      const days = paired.ys[i]! - d0;
      if (days < 0) return error('#NUM!');
      total += paired.xs[i]! / (1 + rate) ** (days / 365);
    }
    return finite(total);
  });

  register('XIRR', (args) => {
    if (args.length < 2 || args.length > 3) return error('#VALUE!');
    const paired = pairedNums(args[0], args[1]);
    if (isError(paired)) return paired;
    const guess = numArg(args[2], 0.1);
    if (isError(guess)) return guess;
    if (paired.xs.length < 2) return error('#NUM!');
    const hasPos = paired.xs.some((v) => v > 0);
    const hasNeg = paired.xs.some((v) => v < 0);
    if (!hasPos || !hasNeg) return error('#NUM!');
    const d0 = paired.ys[0]!;
    const evalF = (r: number): number => {
      let s = 0;
      for (let i = 0; i < paired.xs.length; i += 1) {
        s += paired.xs[i]! / (1 + r) ** ((paired.ys[i]! - d0) / 365);
      }
      return s;
    };
    const evalDf = (r: number): number => {
      let s = 0;
      for (let i = 0; i < paired.xs.length; i += 1) {
        const t = (paired.ys[i]! - d0) / 365;
        s -= (t * paired.xs[i]!) / (1 + r) ** (t + 1);
      }
      return s;
    };
    let r = guess <= -1 ? 0.1 : guess;
    for (let i = 0; i < 100; i += 1) {
      const f = evalF(r);
      if (Math.abs(f) < 1e-10) return finite(r);
      const df = evalDf(r);
      if (!Number.isFinite(df) || Math.abs(df) < 1e-14) break;
      const next = r - f / df;
      if (next <= -0.999999) r = (r - 0.999999) / 2;
      else r = next;
    }
    return Math.abs(evalF(r)) < 1e-6 ? finite(r) : error('#NUM!');
  });

  register('RATE', (args) => {
    if (args.length < 3 || args.length > 6) return error('#VALUE!');
    const nper = numArg(args[0]);
    const pmt = numArg(args[1]);
    const pv = numArg(args[2]);
    const fv = numArg(args[3], 0);
    const type = intArg(args[4], 0);
    const guess = numArg(args[5], 0.1);
    if (isError(nper)) return nper;
    if (isError(pmt)) return pmt;
    if (isError(pv)) return pv;
    if (isError(fv)) return fv;
    if (isError(type)) return type;
    if (isError(guess)) return guess;
    if (nper <= 0) return error('#NUM!');
    const f = (r: number): number => {
      if (Math.abs(r) < 1e-12) return pv + pmt * nper + fv;
      const fac = (1 + r) ** nper;
      return pv * fac + pmt * (1 + r * type) * ((fac - 1) / r) + fv;
    };
    let r = guess;
    for (let i = 0; i < 100; i += 1) {
      const y = f(r);
      if (Math.abs(y) < 1e-10) return finite(r);
      const eps = 1e-7;
      const dy = (f(r + eps) - f(r - eps)) / (2 * eps);
      if (!Number.isFinite(dy) || Math.abs(dy) < 1e-14) break;
      const next = r - y / dy;
      if (!Number.isFinite(next) || next <= -1) return error('#NUM!');
      r = next;
    }
    return Math.abs(f(r)) < 1e-6 ? finite(r) : error('#NUM!');
  });

  register('EFFECT', (args) => {
    if (args.length !== 2) return error('#VALUE!');
    const nominal = numArg(args[0]);
    const npery = intArg(args[1]);
    if (isError(nominal)) return nominal;
    if (isError(npery)) return npery;
    if (nominal <= 0 || npery < 1) return error('#NUM!');
    return finite((1 + nominal / npery) ** npery - 1);
  });

  register('NOMINAL', (args) => {
    if (args.length !== 2) return error('#VALUE!');
    const eff = numArg(args[0]);
    const npery = intArg(args[1]);
    if (isError(eff)) return eff;
    if (isError(npery)) return npery;
    if (eff <= 0 || npery < 1) return error('#NUM!');
    return finite(npery * ((1 + eff) ** (1 / npery) - 1));
  });

  register('SLN', (args) => {
    if (args.length !== 3) return error('#VALUE!');
    const cost = numArg(args[0]);
    const salvage = numArg(args[1]);
    const life = numArg(args[2]);
    if (isError(cost)) return cost;
    if (isError(salvage)) return salvage;
    if (isError(life)) return life;
    if (life === 0) return error('#DIV/0!');
    return finite((cost - salvage) / life);
  });

  register('SYD', (args) => {
    if (args.length !== 4) return error('#VALUE!');
    const cost = numArg(args[0]);
    const salvage = numArg(args[1]);
    const life = numArg(args[2]);
    const per = numArg(args[3]);
    if (isError(cost)) return cost;
    if (isError(salvage)) return salvage;
    if (isError(life)) return life;
    if (isError(per)) return per;
    if (life <= 0 || per <= 0 || per > life) return error('#NUM!');
    return finite(((cost - salvage) * (life - per + 1) * 2) / (life * (life + 1)));
  });

  register('DB', (args) => {
    if (args.length < 4 || args.length > 5) return error('#VALUE!');
    const cost = numArg(args[0]);
    const salvage = numArg(args[1]);
    const life = numArg(args[2]);
    const period = numArg(args[3]);
    const month = numArg(args[4], 12);
    if (isError(cost)) return cost;
    if (isError(salvage)) return salvage;
    if (isError(life)) return life;
    if (isError(period)) return period;
    if (isError(month)) return month;
    if (cost < 0 || salvage < 0 || life <= 0 || period <= 0 || month <= 0 || month > 12) return error('#NUM!');
    const rate = Math.round((1 - (cost === 0 ? 0 : (salvage / cost) ** (1 / life))) * 1000) / 1000;
    let total = 0;
    let dep = 0;
    const maxP = Math.trunc(period);
    for (let p = 1; p <= maxP; p += 1) {
      if (p === 1) dep = (cost * rate * month) / 12;
      else if (p === Math.trunc(life) + 1) dep = ((cost - total) * rate * (12 - month)) / 12;
      else dep = (cost - total) * rate;
      total += dep;
    }
    return finite(dep);
  });

  register('DDB', (args) => {
    if (args.length < 4 || args.length > 5) return error('#VALUE!');
    const cost = numArg(args[0]);
    const salvage = numArg(args[1]);
    const life = numArg(args[2]);
    const period = numArg(args[3]);
    const factor = numArg(args[4], 2);
    if (isError(cost)) return cost;
    if (isError(salvage)) return salvage;
    if (isError(life)) return life;
    if (isError(period)) return period;
    if (isError(factor)) return factor;
    if (cost < 0 || salvage < 0 || life <= 0 || period <= 0 || period > life || factor <= 0) return error('#NUM!');
    let book = cost;
    let dep = 0;
    for (let p = 1; p <= Math.trunc(period); p += 1) {
      dep = Math.min((book * factor) / life, Math.max(0, book - salvage));
      book -= dep;
    }
    return finite(dep);
  });

  const ipmtCalc = (rate: number, per: number, nper: number, pv: number, fv: number, type: number): number => {
    if (type !== 0 && per === 1) return 0;
    const pmt = pmtCalc(rate, nper, pv, fv, type);
    const prevBal = fvCalc(rate, type !== 0 ? per - 2 : per - 1, pmt, pv, type);
    return prevBal * rate;
  };

  register('IPMT', (args) => {
    if (args.length < 4 || args.length > 6) return error('#VALUE!');
    const rate = numArg(args[0]);
    const per = numArg(args[1]);
    const nper = numArg(args[2]);
    const pv = numArg(args[3]);
    const fv = numArg(args[4], 0);
    const type = intArg(args[5], 0);
    if (isError(rate)) return rate;
    if (isError(per)) return per;
    if (isError(nper)) return nper;
    if (isError(pv)) return pv;
    if (isError(fv)) return fv;
    if (isError(type)) return type;
    if (per < 1 || per > nper || nper <= 0) return error('#NUM!');
    return finite(ipmtCalc(rate, per, nper, pv, fv, type));
  });

  register('PPMT', (args) => {
    if (args.length < 4 || args.length > 6) return error('#VALUE!');
    const rate = numArg(args[0]);
    const per = numArg(args[1]);
    const nper = numArg(args[2]);
    const pv = numArg(args[3]);
    const fv = numArg(args[4], 0);
    const type = intArg(args[5], 0);
    if (isError(rate)) return rate;
    if (isError(per)) return per;
    if (isError(nper)) return nper;
    if (isError(pv)) return pv;
    if (isError(fv)) return fv;
    if (isError(type)) return type;
    if (per < 1 || per > nper || nper <= 0) return error('#NUM!');
    return finite(pmtCalc(rate, nper, pv, fv, type) - ipmtCalc(rate, per, nper, pv, fv, type));
  });

  register('CUMIPMT', (args) => {
    if (args.length !== 6) return error('#VALUE!');
    const rate = numArg(args[0]);
    const nper = intArg(args[1]);
    const pv = numArg(args[2]);
    const startP = intArg(args[3]);
    const endP = intArg(args[4]);
    const type = intArg(args[5]);
    if (isError(rate)) return rate;
    if (isError(nper)) return nper;
    if (isError(pv)) return pv;
    if (isError(startP)) return startP;
    if (isError(endP)) return endP;
    if (isError(type)) return type;
    if (rate <= 0 || nper <= 0 || pv <= 0 || startP < 1 || endP < startP || endP > nper || (type !== 0 && type !== 1)) {
      return error('#NUM!');
    }
    let sum = 0;
    for (let p = startP; p <= endP; p += 1) sum += ipmtCalc(rate, p, nper, pv, 0, type);
    return finite(sum);
  });

  register('CUMPRINC', (args) => {
    if (args.length !== 6) return error('#VALUE!');
    const rate = numArg(args[0]);
    const nper = intArg(args[1]);
    const pv = numArg(args[2]);
    const startP = intArg(args[3]);
    const endP = intArg(args[4]);
    const type = intArg(args[5]);
    if (isError(rate)) return rate;
    if (isError(nper)) return nper;
    if (isError(pv)) return pv;
    if (isError(startP)) return startP;
    if (isError(endP)) return endP;
    if (isError(type)) return type;
    if (rate <= 0 || nper <= 0 || pv <= 0 || startP < 1 || endP < startP || endP > nper || (type !== 0 && type !== 1)) {
      return error('#NUM!');
    }
    const pmt = pmtCalc(rate, nper, pv, 0, type);
    let sum = 0;
    for (let p = startP; p <= endP; p += 1) sum += pmt - ipmtCalc(rate, p, nper, pv, 0, type);
    return finite(sum);
  });

  register('MIRR', (args) => {
    if (args.length !== 3) return error('#VALUE!');
    const vals = collectNums([args[0]]);
    const finRate = numArg(args[1]);
    const reinvRate = numArg(args[2]);
    if (isError(vals)) return vals;
    if (isError(finRate)) return finRate;
    if (isError(reinvRate)) return reinvRate;
    const n = vals.length;
    if (n < 2) return error('#DIV/0!');
    let fvPos = 0;
    let pvNeg = 0;
    for (let i = 0; i < n; i += 1) {
      const v = vals[i]!;
      if (v > 0) fvPos += v * (1 + reinvRate) ** (n - 1 - i);
      else if (v < 0) pvNeg += v / (1 + finRate) ** i;
    }
    if (pvNeg === 0 || fvPos === 0) return error('#DIV/0!');
    return finite((-fvPos / pvNeg) ** (1 / (n - 1)) - 1);
  });

  // ---------------------------------------------------------------------------
  // Statistics & Probability Distributions
  // ---------------------------------------------------------------------------

  const normDistImpl: SheetFunction = (args) => {
    if (args.length !== 4) return error('#VALUE!');
    const x = numArg(args[0]);
    const mean = numArg(args[1]);
    const sd = numArg(args[2]);
    const cum = boolArg(args[3], true);
    if (isError(x)) return x;
    if (isError(mean)) return mean;
    if (isError(sd)) return sd;
    if (isError(cum)) return cum;
    if (sd <= 0) return error('#NUM!');
    const z = (x - mean) / sd;
    return finite(cum ? normCdf(z) : normPdf(z) / sd);
  };
  register('NORM.DIST', normDistImpl);
  register('NORMDIST', normDistImpl);

  const normInvImpl: SheetFunction = (args) => {
    if (args.length !== 3) return error('#VALUE!');
    const p = numArg(args[0]);
    const mean = numArg(args[1]);
    const sd = numArg(args[2]);
    if (isError(p)) return p;
    if (isError(mean)) return mean;
    if (isError(sd)) return sd;
    if (p <= 0 || p >= 1 || sd <= 0) return error('#NUM!');
    return finite(mean + sd * normSInv(p));
  };
  register('NORM.INV', normInvImpl);
  register('NORMINV', normInvImpl);

  register('NORM.S.DIST', (args) => {
    if (args.length !== 2) return error('#VALUE!');
    const z = numArg(args[0]);
    const cum = boolArg(args[1], true);
    if (isError(z)) return z;
    if (isError(cum)) return cum;
    return finite(cum ? normCdf(z) : normPdf(z));
  });

  register('NORMSDIST', (args) => {
    if (args.length !== 1) return error('#VALUE!');
    const z = numArg(args[0]);
    return isError(z) ? z : finite(normCdf(z));
  });

  const normSInvImpl: SheetFunction = (args) => {
    if (args.length !== 1) return error('#VALUE!');
    const p = numArg(args[0]);
    if (isError(p)) return p;
    if (p <= 0 || p >= 1) return error('#NUM!');
    return finite(normSInv(p));
  };
  register('NORM.S.INV', normSInvImpl);
  register('NORMSINV', normSInvImpl);

  register('LOGNORM.DIST', (args) => {
    if (args.length !== 4) return error('#VALUE!');
    const x = numArg(args[0]);
    const mean = numArg(args[1]);
    const sd = numArg(args[2]);
    const cum = boolArg(args[3], true);
    if (isError(x)) return x;
    if (isError(mean)) return mean;
    if (isError(sd)) return sd;
    if (isError(cum)) return cum;
    if (x <= 0 || sd <= 0) return error('#NUM!');
    const z = (Math.log(x) - mean) / sd;
    return finite(cum ? normCdf(z) : normPdf(z) / (x * sd));
  });

  register('EXPON.DIST', (args) => {
    if (args.length !== 3) return error('#VALUE!');
    const x = numArg(args[0]);
    const lambda = numArg(args[1]);
    const cum = boolArg(args[2], true);
    if (isError(x)) return x;
    if (isError(lambda)) return lambda;
    if (isError(cum)) return cum;
    if (x < 0 || lambda <= 0) return error('#NUM!');
    return finite(cum ? 1 - Math.exp(-lambda * x) : lambda * Math.exp(-lambda * x));
  });

  register('POISSON.DIST', (args) => {
    if (args.length !== 3) return error('#VALUE!');
    const x = intArg(args[0]);
    const mean = numArg(args[1]);
    const cum = boolArg(args[2], true);
    if (isError(x)) return x;
    if (isError(mean)) return mean;
    if (isError(cum)) return cum;
    if (x < 0 || mean < 0) return error('#NUM!');
    const pmf = (k: number): number =>
      mean === 0 ? (k === 0 ? 1 : 0) : Math.exp(k * Math.log(mean) - mean - logGamma(k + 1));
    if (!cum) return finite(pmf(x));
    let sum = 0;
    for (let k = 0; k <= x; k += 1) sum += pmf(k);
    return finite(sum);
  });

  register('BINOM.DIST', (args) => {
    if (args.length !== 4) return error('#VALUE!');
    const k = intArg(args[0]);
    const n = intArg(args[1]);
    const p = numArg(args[2]);
    const cum = boolArg(args[3], true);
    if (isError(k)) return k;
    if (isError(n)) return n;
    if (isError(p)) return p;
    if (isError(cum)) return cum;
    if (k < 0 || n < 0 || k > n || p < 0 || p > 1) return error('#NUM!');
    const pmf = (i: number): number => {
      if (p === 0) return i === 0 ? 1 : 0;
      if (p === 1) return i === n ? 1 : 0;
      return Math.exp(logGamma(n + 1) - logGamma(i + 1) - logGamma(n - i + 1) + i * Math.log(p) + (n - i) * Math.log(1 - p));
    };
    if (!cum) return finite(pmf(k));
    let sum = 0;
    for (let i = 0; i <= k; i += 1) sum += pmf(i);
    return finite(sum);
  });

  register('CHISQ.DIST', (args) => {
    if (args.length !== 3) return error('#VALUE!');
    const x = numArg(args[0]);
    const df = intArg(args[1]);
    const cum = boolArg(args[2], true);
    if (isError(x)) return x;
    if (isError(df)) return df;
    if (isError(cum)) return cum;
    if (x < 0 || df < 1) return error('#NUM!');
    const k = df / 2;
    if (cum) return finite(lowerGammaP(k, x / 2));
    if (x === 0) return df === 2 ? 0.5 : df > 2 ? 0 : error('#NUM!');
    return finite(Math.exp((k - 1) * Math.log(x) - x / 2 - k * Math.log(2) - logGamma(k)));
  });

  register('T.DIST', (args) => {
    if (args.length !== 3) return error('#VALUE!');
    const x = numArg(args[0]);
    const df = intArg(args[1]);
    const cum = boolArg(args[2], true);
    if (isError(x)) return x;
    if (isError(df)) return df;
    if (isError(cum)) return cum;
    if (df < 1) return error('#NUM!');
    if (!cum) {
      const coeff = Math.exp(logGamma((df + 1) / 2) - logGamma(df / 2)) / Math.sqrt(df * Math.PI);
      return finite(coeff * (1 + (x * x) / df) ** (-(df + 1) / 2));
    }
    const ib = regIncBeta(df / (df + x * x), df / 2, 0.5);
    return finite(x >= 0 ? 1 - 0.5 * ib : 0.5 * ib);
  });

  register('T.DIST.2T', (args) => {
    if (args.length !== 2) return error('#VALUE!');
    const x = numArg(args[0]);
    const df = intArg(args[1]);
    if (isError(x)) return x;
    if (isError(df)) return df;
    if (x < 0 || df < 1) return error('#NUM!');
    return finite(regIncBeta(df / (df + x * x), df / 2, 0.5));
  });

  register('CONFIDENCE.NORM', (args) => {
    if (args.length !== 3) return error('#VALUE!');
    const alpha = numArg(args[0]);
    const sd = numArg(args[1]);
    const size = intArg(args[2]);
    if (isError(alpha)) return alpha;
    if (isError(sd)) return sd;
    if (isError(size)) return size;
    if (alpha <= 0 || alpha >= 1 || sd <= 0 || size < 1) return error('#NUM!');
    return finite(normSInv(1 - alpha / 2) * (sd / Math.sqrt(size)));
  });

  const linearStats = (ysArg: Value | undefined, xsArg: Value | undefined) => {
    const paired = pairedNums(ysArg, xsArg);
    if (isError(paired)) return paired;
    const { xs: ys, ys: xs } = paired;
    const n = xs.length;
    if (n === 0) return error('#DIV/0!');
    const mx = xs.reduce((a, b) => a + b, 0) / n;
    const my = ys.reduce((a, b) => a + b, 0) / n;
    let sxx = 0;
    let syy = 0;
    let sxy = 0;
    for (let i = 0; i < n; i += 1) {
      const dx = xs[i]! - mx;
      const dy = ys[i]! - my;
      sxx += dx * dx;
      syy += dy * dy;
      sxy += dx * dy;
    }
    return { n, mx, my, sxx, syy, sxy };
  };

  register('CORREL', (args) => {
    if (args.length !== 2) return error('#VALUE!');
    const st = linearStats(args[0], args[1]);
    if (isError(st)) return st;
    if (st.sxx === 0 || st.syy === 0) return error('#DIV/0!');
    return finite(st.sxy / Math.sqrt(st.sxx * st.syy));
  });

  register('COVARIANCE.P', (args) => {
    if (args.length !== 2) return error('#VALUE!');
    const st = linearStats(args[0], args[1]);
    return isError(st) ? st : finite(st.sxy / st.n);
  });

  register('COVARIANCE.S', (args) => {
    if (args.length !== 2) return error('#VALUE!');
    const st = linearStats(args[0], args[1]);
    if (isError(st)) return st;
    if (st.n < 2) return error('#DIV/0!');
    return finite(st.sxy / (st.n - 1));
  });

  register('SLOPE', (args) => {
    if (args.length !== 2) return error('#VALUE!');
    const st = linearStats(args[0], args[1]);
    if (isError(st)) return st;
    if (st.sxx === 0) return error('#DIV/0!');
    return finite(st.sxy / st.sxx);
  });

  register('INTERCEPT', (args) => {
    if (args.length !== 2) return error('#VALUE!');
    const st = linearStats(args[0], args[1]);
    if (isError(st)) return st;
    if (st.sxx === 0) return error('#DIV/0!');
    return finite(st.my - (st.sxy / st.sxx) * st.mx);
  });

  register('RSQ', (args) => {
    if (args.length !== 2) return error('#VALUE!');
    const st = linearStats(args[0], args[1]);
    if (isError(st)) return st;
    if (st.sxx === 0 || st.syy === 0) return error('#DIV/0!');
    const r = st.sxy / Math.sqrt(st.sxx * st.syy);
    return finite(r * r);
  });

  const forecastImpl: SheetFunction = (args) => {
    if (args.length !== 3) return error('#VALUE!');
    const x = numArg(args[0]);
    if (isError(x)) return x;
    const st = linearStats(args[1], args[2]);
    if (isError(st)) return st;
    if (st.sxx === 0) return error('#DIV/0!');
    const slope = st.sxy / st.sxx;
    return finite(st.my - slope * st.mx + slope * x);
  };
  register('FORECAST.LINEAR', forecastImpl);
  register('FORECAST', forecastImpl);

  register('TREND', (args) => {
    if (args.length < 1 || args.length > 4) return error('#VALUE!');
    const knownY = collectNums([args[0]]);
    if (isError(knownY)) return knownY;
    if (knownY.length === 0) return error('#VALUE!');
    const knownX = args[1] === undefined ? knownY.map((_, i) => i + 1) : collectNums([args[1]]);
    if (isError(knownX)) return knownX;
    if (knownX.length !== knownY.length) return error('#REF!');
    const newXVal = args[2] === undefined ? arrayOf(knownX.map((v) => [v])) : args[2];
    if (isLambda(newXVal)) return error('#VALUE!');
    const mx = knownX.reduce((a, b) => a + b, 0) / knownX.length;
    const my = knownY.reduce((a, b) => a + b, 0) / knownY.length;
    let sxx = 0;
    let sxy = 0;
    for (let i = 0; i < knownX.length; i += 1) {
      sxx += (knownX[i]! - mx) ** 2;
      sxy += (knownX[i]! - mx) * (knownY[i]! - my);
    }
    if (sxx === 0) return error('#DIV/0!');
    const slope = sxy / sxx;
    const intercept = my - slope * mx;
    const rows = toRows(newXVal);
    return arrayOf(
      rows.map((row) =>
        row.map((cell) => {
          const n = toNumber(cell);
          return isError(n) ? n : finite(intercept + slope * n);
        }),
      ),
    );
  });

  register('LINEST', (args) => {
    if (args.length < 1 || args.length > 4) return error('#VALUE!');
    const knownY = collectNums([args[0]]);
    if (isError(knownY)) return knownY;
    if (knownY.length === 0) return error('#VALUE!');
    const knownX = args[1] === undefined ? knownY.map((_, i) => i + 1) : collectNums([args[1]]);
    if (isError(knownX)) return knownX;
    if (knownX.length !== knownY.length) return error('#REF!');
    const mx = knownX.reduce((a, b) => a + b, 0) / knownX.length;
    const my = knownY.reduce((a, b) => a + b, 0) / knownY.length;
    let sxx = 0;
    let sxy = 0;
    for (let i = 0; i < knownX.length; i += 1) {
      sxx += (knownX[i]! - mx) ** 2;
      sxy += (knownX[i]! - mx) * (knownY[i]! - my);
    }
    if (sxx === 0) return error('#DIV/0!');
    const slope = sxy / sxx;
    const intercept = my - slope * mx;
    return arrayOf([[slope, intercept]]);
  });

  const varS: SheetFunction = (args) => {
    const nums = collectNums(args);
    if (isError(nums)) return nums;
    if (nums.length < 2) return error('#DIV/0!');
    const m = nums.reduce((a, b) => a + b, 0) / nums.length;
    return finite(nums.reduce((s, v) => s + (v - m) ** 2, 0) / (nums.length - 1));
  };
  register('VAR.S', varS);
  register('VAR', varS);

  const varP: SheetFunction = (args) => {
    const nums = collectNums(args);
    if (isError(nums)) return nums;
    if (nums.length === 0) return error('#DIV/0!');
    const m = nums.reduce((a, b) => a + b, 0) / nums.length;
    return finite(nums.reduce((s, v) => s + (v - m) ** 2, 0) / nums.length);
  };
  register('VAR.P', varP);
  register('VARP', varP);

  register('AVEDEV', (args) => {
    const nums = collectNums(args);
    if (isError(nums)) return nums;
    if (nums.length === 0) return error('#NUM!');
    const m = nums.reduce((a, b) => a + b, 0) / nums.length;
    return finite(nums.reduce((s, v) => s + Math.abs(v - m), 0) / nums.length);
  });

  register('GEOMEAN', (args) => {
    const nums = collectNums(args);
    if (isError(nums)) return nums;
    if (nums.length === 0 || nums.some((v) => v <= 0)) return error('#NUM!');
    return finite(Math.exp(nums.reduce((s, v) => s + Math.log(v), 0) / nums.length));
  });

  register('HARMEAN', (args) => {
    const nums = collectNums(args);
    if (isError(nums)) return nums;
    if (nums.length === 0 || nums.some((v) => v <= 0)) return error('#NUM!');
    return finite(nums.length / nums.reduce((s, v) => s + 1 / v, 0));
  });

  register('TRIMMEAN', (args) => {
    if (args.length !== 2) return error('#VALUE!');
    const nums = collectNums([args[0]]);
    const pct = numArg(args[1]);
    if (isError(nums)) return nums;
    if (isError(pct)) return pct;
    if (nums.length === 0 || pct < 0 || pct >= 1) return error('#NUM!');
    const sorted = [...nums].sort((a, b) => a - b);
    const trimEach = Math.floor((sorted.length * pct) / 2);
    const slice = sorted.slice(trimEach, sorted.length - trimEach);
    if (slice.length === 0) return error('#NUM!');
    return finite(slice.reduce((a, b) => a + b, 0) / slice.length);
  });

  const modeImpl: SheetFunction = (args) => {
    const nums = collectNums(args);
    if (isError(nums)) return nums;
    const counts = new Map<number, number>();
    for (const v of nums) counts.set(v, (counts.get(v) ?? 0) + 1);
    let bestVal: number | undefined;
    let bestCount = 1;
    for (const v of nums) {
      const c = counts.get(v)!;
      if (c > bestCount) {
        bestCount = c;
        bestVal = v;
      }
    }
    return bestVal === undefined ? error('#N/A') : bestVal;
  };
  register('MODE.SNGL', modeImpl);
  register('MODE', modeImpl);

  const quartileImpl: SheetFunction = (args) => {
    if (args.length !== 2) return error('#VALUE!');
    const nums = collectNums([args[0]]);
    const q = intArg(args[1]);
    if (isError(nums)) return nums;
    if (isError(q)) return q;
    if (nums.length === 0 || q < 0 || q > 4) return error('#NUM!');
    const sorted = [...nums].sort((a, b) => a - b);
    const pos = (q / 4) * (sorted.length - 1);
    const lo = Math.floor(pos);
    const hi = Math.ceil(pos);
    return finite(sorted[lo]! + (sorted[hi]! - sorted[lo]!) * (pos - lo));
  };
  register('QUARTILE.INC', quartileImpl);
  register('QUARTILE', quartileImpl);

  register('PERCENTRANK.INC', (args) => {
    if (args.length < 2 || args.length > 3) return error('#VALUE!');
    const nums = collectNums([args[0]]);
    const x = numArg(args[1]);
    const sig = intArg(args[2], 3);
    if (isError(nums)) return nums;
    if (isError(x)) return x;
    if (isError(sig)) return sig;
    if (nums.length === 0 || sig < 1) return error('#NUM!');
    const sorted = [...nums].sort((a, b) => a - b);
    if (x < sorted[0]! || x > sorted[sorted.length - 1]!) return error('#N/A');
    if (sorted.length === 1) return 1;
    let rank = 0;
    for (let i = 0; i < sorted.length; i += 1) {
      if (sorted[i] === x) {
        rank = i / (sorted.length - 1);
        break;
      }
      if (i + 1 < sorted.length && sorted[i]! < x && sorted[i + 1]! > x) {
        const frac = (x - sorted[i]!) / (sorted[i + 1]! - sorted[i]!);
        rank = (i + frac) / (sorted.length - 1);
        break;
      }
    }
    const factor = 10 ** sig;
    return finite(Math.trunc(rank * factor) / factor);
  });

  register('SKEW', (args) => {
    const nums = collectNums(args);
    if (isError(nums)) return nums;
    const n = nums.length;
    if (n < 3) return error('#DIV/0!');
    const m = nums.reduce((a, b) => a + b, 0) / n;
    const sd = Math.sqrt(nums.reduce((s, v) => s + (v - m) ** 2, 0) / (n - 1));
    if (sd === 0) return error('#DIV/0!');
    const sum3 = nums.reduce((s, v) => s + ((v - m) / sd) ** 3, 0);
    return finite((n / ((n - 1) * (n - 2))) * sum3);
  });

  register('KURT', (args) => {
    const nums = collectNums(args);
    if (isError(nums)) return nums;
    const n = nums.length;
    if (n < 4) return error('#DIV/0!');
    const m = nums.reduce((a, b) => a + b, 0) / n;
    const sd = Math.sqrt(nums.reduce((s, v) => s + (v - m) ** 2, 0) / (n - 1));
    if (sd === 0) return error('#DIV/0!');
    const sum4 = nums.reduce((s, v) => s + ((v - m) / sd) ** 4, 0);
    const term1 = ((n * (n + 1)) / ((n - 1) * (n - 2) * (n - 3))) * sum4;
    const term2 = (3 * (n - 1) ** 2) / ((n - 2) * (n - 3));
    return finite(term1 - term2);
  });

  register('COUNTBLANK', (args) => {
    if (args.length !== 1 || args[0] === undefined || isLambda(args[0])) return error('#VALUE!');
    let blanks = 0;
    for (const row of toRows(args[0])) {
      for (const cell of row) {
        if (cell === null || cell === '') blanks += 1;
      }
    }
    return blanks;
  });

  // ---------------------------------------------------------------------------
  // Math, Combinatorics, Trigonometry & Engineering
  // ---------------------------------------------------------------------------

  register('SUMSQ', (args) => {
    const nums = collectNums(args);
    return isError(nums) ? nums : finite(nums.reduce((s, v) => s + v * v, 0));
  });

  const sumPairOp = (op: (x: number, y: number) => number): SheetFunction => (args) => {
    if (args.length !== 2) return error('#VALUE!');
    const paired = pairedNums(args[0], args[1]);
    if (isError(paired)) return paired;
    let total = 0;
    for (let i = 0; i < paired.xs.length; i += 1) total += op(paired.xs[i]!, paired.ys[i]!);
    return finite(total);
  };
  register('SUMX2MY2', sumPairOp((x, y) => x * x - y * y));
  register('SUMX2PY2', sumPairOp((x, y) => x * x + y * y));
  register('SUMXMY2', sumPairOp((x, y) => (x - y) ** 2));

  register('QUOTIENT', (args) => {
    if (args.length !== 2) return error('#VALUE!');
    const a = numArg(args[0]);
    const b = numArg(args[1]);
    if (isError(a)) return a;
    if (isError(b)) return b;
    if (b === 0) return error('#DIV/0!');
    return finite(Math.trunc(a / b));
  });

  const gcdTwo = (a: number, b: number): number => {
    let x = Math.abs(Math.trunc(a));
    let y = Math.abs(Math.trunc(b));
    while (y !== 0) {
      const t = x % y;
      x = y;
      y = t;
    }
    return x;
  };

  register('GCD', (args) => {
    const nums = collectNums(args);
    if (isError(nums)) return nums;
    if (nums.length === 0 || nums.some((v) => v < 0)) return error('#NUM!');
    let acc = 0;
    for (const v of nums) acc = gcdTwo(acc, v);
    return finite(acc);
  });

  register('LCM', (args) => {
    const nums = collectNums(args);
    if (isError(nums)) return nums;
    if (nums.length === 0 || nums.some((v) => v < 0)) return error('#NUM!');
    let acc = 1;
    for (const raw of nums) {
      const v = Math.trunc(raw);
      if (v === 0) return 0;
      acc = (acc / gcdTwo(acc, v)) * v;
    }
    return finite(acc);
  });

  const factOf = (n: number): number => {
    let r = 1;
    for (let i = 2; i <= n; i += 1) r *= i;
    return r;
  };

  register('FACT', (args) => {
    if (args.length !== 1) return error('#VALUE!');
    const n = intArg(args[0]);
    if (isError(n)) return n;
    if (n < 0 || n > 170) return error('#NUM!');
    return finite(factOf(n));
  });

  register('FACTDOUBLE', (args) => {
    if (args.length !== 1) return error('#VALUE!');
    const n = intArg(args[0]);
    if (isError(n)) return n;
    if (n < -1 || n > 300) return error('#NUM!');
    let r = 1;
    for (let i = n; i > 1; i -= 2) r *= i;
    return finite(r);
  });

  const combinCalc = (n: number, k: number): number => {
    const m = Math.min(k, n - k);
    let r = 1;
    for (let i = 1; i <= m; i += 1) r = (r * (n - m + i)) / i;
    return Math.round(r);
  };

  register('COMBIN', (args) => {
    if (args.length !== 2) return error('#VALUE!');
    const n = intArg(args[0]);
    const k = intArg(args[1]);
    if (isError(n)) return n;
    if (isError(k)) return k;
    if (n < 0 || k < 0 || k > n) return error('#NUM!');
    return finite(combinCalc(n, k));
  });

  register('COMBINA', (args) => {
    if (args.length !== 2) return error('#VALUE!');
    const n = intArg(args[0]);
    const k = intArg(args[1]);
    if (isError(n)) return n;
    if (isError(k)) return k;
    if (n < 0 || k < 0 || (n === 0 && k > 0)) return error('#NUM!');
    if (k === 0) return 1;
    return finite(combinCalc(n + k - 1, k));
  });

  register('PERMUT', (args) => {
    if (args.length !== 2) return error('#VALUE!');
    const n = intArg(args[0]);
    const k = intArg(args[1]);
    if (isError(n)) return n;
    if (isError(k)) return k;
    if (n < 0 || k < 0 || k > n) return error('#NUM!');
    let r = 1;
    for (let i = 0; i < k; i += 1) r *= n - i;
    return finite(r);
  });

  register('EVEN', (args) => {
    if (args.length !== 1) return error('#VALUE!');
    const n = numArg(args[0]);
    if (isError(n)) return n;
    if (n === 0) return 0;
    const s = n < 0 ? -1 : 1;
    return finite(s * Math.ceil(Math.abs(n) / 2) * 2);
  });

  register('ODD', (args) => {
    if (args.length !== 1) return error('#VALUE!');
    const n = numArg(args[0]);
    if (isError(n)) return n;
    if (n === 0) return 1;
    const s = n < 0 ? -1 : 1;
    const ceil = Math.ceil(Math.abs(n));
    return finite(s * (ceil % 2 === 1 ? ceil : ceil + 1));
  });

  register('SQRTPI', (args) => {
    if (args.length !== 1) return error('#VALUE!');
    const n = numArg(args[0]);
    if (isError(n)) return n;
    return n < 0 ? error('#NUM!') : finite(Math.sqrt(n * Math.PI));
  });

  const unaryNum = (fn: (x: number) => number | FormulaError): SheetFunction => (args) => {
    if (args.length !== 1) return error('#VALUE!');
    const x = numArg(args[0]);
    return isError(x) ? x : fn(x);
  };
  register('DEGREES', unaryNum((x) => finite((x * 180) / Math.PI)));
  register('RADIANS', unaryNum((x) => finite((x * Math.PI) / 180)));
  register('ASIN', unaryNum((x) => (x < -1 || x > 1 ? error('#NUM!') : finite(Math.asin(x)))));
  register('ACOS', unaryNum((x) => (x < -1 || x > 1 ? error('#NUM!') : finite(Math.acos(x)))));
  register('ATAN', unaryNum((x) => finite(Math.atan(x))));
  register('SINH', unaryNum((x) => finite(Math.sinh(x))));
  register('COSH', unaryNum((x) => finite(Math.cosh(x))));
  register('TANH', unaryNum((x) => finite(Math.tanh(x))));
  register('ASINH', unaryNum((x) => finite(Math.asinh(x))));
  register('ACOSH', unaryNum((x) => (x < 1 ? error('#NUM!') : finite(Math.acosh(x)))));
  register('ATANH', unaryNum((x) => (x <= -1 || x >= 1 ? error('#NUM!') : finite(Math.atanh(x)))));

  register('ATAN2', (args) => {
    if (args.length !== 2) return error('#VALUE!');
    const x = numArg(args[0]);
    const y = numArg(args[1]);
    if (isError(x)) return x;
    if (isError(y)) return y;
    if (x === 0 && y === 0) return error('#DIV/0!');
    return finite(Math.atan2(y, x));
  });

  const ROMAN_PAIRS: ReadonlyArray<[number, string]> = [
    [1000, 'M'], [900, 'CM'], [500, 'D'], [400, 'CD'], [100, 'C'], [90, 'XC'],
    [50, 'L'], [40, 'XL'], [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I'],
  ];

  register('ROMAN', (args) => {
    if (args.length < 1 || args.length > 2) return error('#VALUE!');
    const n = intArg(args[0]);
    if (isError(n)) return n;
    if (n < 0 || n > 3999) return error('#VALUE!');
    let rem = n;
    let out = '';
    for (const [val, sym] of ROMAN_PAIRS) {
      while (rem >= val) {
        out += sym;
        rem -= val;
      }
    }
    return out;
  });

  register('ARABIC', (args) => {
    if (args.length !== 1) return error('#VALUE!');
    const raw = strArg(args[0]);
    if (isError(raw)) return raw;
    const trimmed = raw.trim().toUpperCase();
    if (trimmed === '') return 0;
    const neg = trimmed.startsWith('-');
    const body = neg ? trimmed.slice(1) : trimmed;
    const vals: Record<string, number> = { I: 1, V: 5, X: 10, L: 50, C: 100, D: 500, M: 1000 };
    let total = 0;
    for (let i = 0; i < body.length; i += 1) {
      const cur = vals[body[i]!];
      if (cur === undefined) return error('#VALUE!');
      const next = i + 1 < body.length ? (vals[body[i + 1]!] ?? 0) : 0;
      total += cur < next ? -cur : cur;
    }
    return neg ? -total : total;
  });

  register('BASE', (args) => {
    if (args.length < 2 || args.length > 3) return error('#VALUE!');
    const n = intArg(args[0]);
    const radix = intArg(args[1]);
    const minLen = intArg(args[2], 0);
    if (isError(n)) return n;
    if (isError(radix)) return radix;
    if (isError(minLen)) return minLen;
    if (n < 0 || radix < 2 || radix > 36 || minLen < 0 || minLen > 255) return error('#NUM!');
    return n.toString(radix).toUpperCase().padStart(minLen, '0');
  });

  register('DECIMAL', (args) => {
    if (args.length !== 2) return error('#VALUE!');
    const text = strArg(args[0]);
    const radix = intArg(args[1]);
    if (isError(text)) return text;
    if (isError(radix)) return radix;
    if (radix < 2 || radix > 36) return error('#NUM!');
    const clean = text.trim().toUpperCase();
    if (clean === '') return 0;
    const alphabet = '0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ'.slice(0, radix);
    let total = 0;
    for (const ch of clean) {
      const digit = alphabet.indexOf(ch);
      if (digit < 0) return error('#NUM!');
      total = total * radix + digit;
    }
    return finite(total);
  });

  const rad2Dec = (radix: number, bits: number, maxLen: number): SheetFunction => (args) => {
    if (args.length !== 1) return error('#VALUE!');
    const text = strArg(args[0]);
    if (isError(text)) return text;
    const clean = text.trim().toUpperCase();
    if (clean === '' || clean.length > maxLen) return error('#NUM!');
    const alphabet = '0123456789ABCDEF'.slice(0, radix);
    for (const ch of clean) if (!alphabet.includes(ch)) return error('#NUM!');
    let val = Number.parseInt(clean, radix);
    const signBit = 2 ** (bits - 1);
    const full = 2 ** bits;
    if (clean.length === maxLen && val >= signBit) val -= full;
    return finite(val);
  };

  const dec2Rad = (radix: number, bits: number, maxLen: number): SheetFunction => (args) => {
    if (args.length < 1 || args.length > 2) return error('#VALUE!');
    const n = intArg(args[0]);
    const places = args[1] === undefined ? undefined : intArg(args[1]);
    if (isError(n)) return n;
    if (places !== undefined && isError(places)) return places;
    const half = 2 ** (bits - 1);
    if (n < -half || n >= half) return error('#NUM!');
    if (n < 0) return (2 ** bits + n).toString(radix).toUpperCase().padStart(maxLen, '0');
    const out = n.toString(radix).toUpperCase();
    if (places === undefined) return out;
    if (places < out.length || places > maxLen) return error('#NUM!');
    return out.padStart(places, '0');
  };

  register('BIN2DEC', rad2Dec(2, 10, 10));
  register('DEC2BIN', dec2Rad(2, 10, 10));
  register('OCT2DEC', rad2Dec(8, 30, 10));
  register('DEC2OCT', dec2Rad(8, 30, 10));
  register('HEX2DEC', rad2Dec(16, 40, 10));
  register('DEC2HEX', dec2Rad(16, 40, 10));

  const MAX_BIT = 2 ** 48 - 1;
  const bitOp = (fn: (a: bigint, b: bigint) => bigint): SheetFunction => (args) => {
    if (args.length !== 2) return error('#VALUE!');
    const a = intArg(args[0]);
    const b = intArg(args[1]);
    if (isError(a)) return a;
    if (isError(b)) return b;
    if (a < 0 || b < 0 || a > MAX_BIT || b > MAX_BIT) return error('#NUM!');
    return Number(fn(BigInt(a), BigInt(b)));
  };
  register('BITAND', bitOp((a, b) => a & b));
  register('BITOR', bitOp((a, b) => a | b));
  register('BITXOR', bitOp((a, b) => a ^ b));

  register('BITLSHIFT', (args) => {
    if (args.length !== 2) return error('#VALUE!');
    const n = intArg(args[0]);
    const shift = intArg(args[1]);
    if (isError(n)) return n;
    if (isError(shift)) return shift;
    if (n < 0 || n > MAX_BIT || Math.abs(shift) > 53) return error('#NUM!');
    const res = shift >= 0 ? Math.trunc(n * 2 ** shift) : Math.floor(n / 2 ** -shift);
    return res > MAX_BIT ? error('#NUM!') : finite(res);
  });

  register('BITRSHIFT', (args) => {
    if (args.length !== 2) return error('#VALUE!');
    const n = intArg(args[0]);
    const shift = intArg(args[1]);
    if (isError(n)) return n;
    if (isError(shift)) return shift;
    if (n < 0 || n > MAX_BIT || Math.abs(shift) > 53) return error('#NUM!');
    const res = shift >= 0 ? Math.floor(n / 2 ** shift) : Math.trunc(n * 2 ** -shift);
    return res > MAX_BIT ? error('#NUM!') : finite(res);
  });

  register('DELTA', (args) => {
    if (args.length < 1 || args.length > 2) return error('#VALUE!');
    const a = numArg(args[0]);
    const b = numArg(args[1], 0);
    if (isError(a)) return a;
    if (isError(b)) return b;
    return a === b ? 1 : 0;
  });

  register('GESTEP', (args) => {
    if (args.length < 1 || args.length > 2) return error('#VALUE!');
    const a = numArg(args[0]);
    const step = numArg(args[1], 0);
    if (isError(a)) return a;
    if (isError(step)) return step;
    return a >= step ? 1 : 0;
  });

  register('RAND', (args) => (args.length === 0 ? Math.random() : error('#VALUE!')));

  register('RANDBETWEEN', (args) => {
    if (args.length !== 2) return error('#VALUE!');
    const lo = numArg(args[0]);
    const hi = numArg(args[1]);
    if (isError(lo)) return lo;
    if (isError(hi)) return hi;
    const min = Math.ceil(lo);
    const max = Math.floor(hi);
    if (min > max) return error('#NUM!');
    return min + Math.floor(Math.random() * (max - min + 1));
  });

  // ---------------------------------------------------------------------------
  // Text, Regex & Information functions
  // ---------------------------------------------------------------------------

  register('CHAR', (args) => {
    if (args.length !== 1) return error('#VALUE!');
    const n = intArg(args[0]);
    if (isError(n)) return n;
    if (n < 1 || n > 255) return error('#VALUE!');
    return String.fromCharCode(n);
  });

  register('CODE', (args) => {
    if (args.length !== 1) return error('#VALUE!');
    const s = strArg(args[0]);
    if (isError(s)) return s;
    return s.length === 0 ? error('#VALUE!') : s.charCodeAt(0) & 0xff;
  });

  register('UNICHAR', (args) => {
    if (args.length !== 1) return error('#VALUE!');
    const n = intArg(args[0]);
    if (isError(n)) return n;
    if (n < 1 || n > 0x10ffff) return error('#VALUE!');
    try {
      return String.fromCodePoint(n);
    } catch {
      return error('#VALUE!');
    }
  });

  register('UNICODE', (args) => {
    if (args.length !== 1) return error('#VALUE!');
    const s = strArg(args[0]);
    if (isError(s)) return s;
    return s.length === 0 ? error('#VALUE!') : (s.codePointAt(0) ?? error('#VALUE!'));
  });

  register('CLEAN', (args) => {
    if (args.length !== 1) return error('#VALUE!');
    const s = strArg(args[0]);
    if (isError(s)) return s;
    let out = '';
    for (let i = 0; i < s.length; i += 1) {
      if (s.charCodeAt(i) >= 32) out += s[i]!;
    }
    return out;
  });

  register('EXACT', (args) => {
    if (args.length !== 2) return error('#VALUE!');
    const a = strArg(args[0]);
    const b = strArg(args[1]);
    if (isError(a)) return a;
    if (isError(b)) return b;
    return a === b;
  });

  register('T', (args) => {
    if (args.length !== 1) return error('#VALUE!');
    const s = scalar(args[0]);
    if (s === undefined) return '';
    if (isError(s)) return s;
    return typeof s === 'string' ? s : '';
  });

  register('N', (args) => {
    if (args.length !== 1) return error('#VALUE!');
    const s = scalar(args[0]);
    if (s === undefined || s === null) return 0;
    if (isError(s)) return s;
    if (typeof s === 'number') return s;
    if (typeof s === 'boolean') return s ? 1 : 0;
    return 0;
  });

  register('FIXED', (args) => {
    if (args.length < 1 || args.length > 3) return error('#VALUE!');
    const n = numArg(args[0]);
    const dec = intArg(args[1], 2);
    const noCommas = boolArg(args[2], false);
    if (isError(n)) return n;
    if (isError(dec)) return dec;
    if (isError(noCommas)) return noCommas;
    const factor = 10 ** dec;
    const rounded = Math.round(n * factor) / factor;
    const formatted = dec >= 0 ? rounded.toFixed(dec) : String(Math.round(rounded));
    if (noCommas) return formatted;
    const [intPart, fracPart] = formatted.split('.');
    const grouped = intPart!.replace(/\B(?=(\d{3})+(?!\d))/g, ',');
    return fracPart === undefined ? grouped : `${grouped}.${fracPart}`;
  });

  register('DOLLAR', (args) => {
    if (args.length < 1 || args.length > 2) return error('#VALUE!');
    const n = numArg(args[0]);
    const dec = intArg(args[1], 2);
    if (isError(n)) return n;
    if (isError(dec)) return dec;
    const abs = Math.abs(n);
    const factor = 10 ** dec;
    const rounded = Math.round(abs * factor) / factor;
    const formatted = dec >= 0 ? rounded.toFixed(dec) : String(Math.round(rounded));
    const [intPart, fracPart] = formatted.split('.');
    const grouped = intPart!.replace(/\B(?=(\d{3})+(?!\d))/g, ',');
    const body = `$${fracPart === undefined ? grouped : `${grouped}.${fracPart}`}`;
    return n < 0 ? `(${body})` : body;
  });

  register('NUMBERVALUE', (args) => {
    if (args.length < 1 || args.length > 3) return error('#VALUE!');
    const raw = strArg(args[0]);
    const decSep = strArg(args[1], '.');
    const grpSep = strArg(args[2], ',');
    if (isError(raw)) return raw;
    if (isError(decSep)) return decSep;
    if (isError(grpSep)) return grpSep;
    if (decSep.length === 0 || grpSep.length === 0 || decSep[0] === grpSep[0]) return error('#VALUE!');
    let clean = raw.replace(/\s+/g, '');
    if (clean === '') return 0;
    let pctCount = 0;
    while (clean.endsWith('%')) {
      pctCount += 1;
      clean = clean.slice(0, -1);
    }
    const decChar = decSep[0]!;
    const grpChar = grpSep[0]!;
    const decIdx = clean.indexOf(decChar);
    if (decIdx >= 0 && clean.indexOf(decChar, decIdx + 1) >= 0) return error('#VALUE!');
    const intPart = (decIdx >= 0 ? clean.slice(0, decIdx) : clean).split(grpChar).join('');
    const fracPart = decIdx >= 0 ? clean.slice(decIdx + 1) : '';
    if (fracPart.includes(grpChar)) return error('#VALUE!');
    const parsed = Number(decIdx >= 0 ? `${intPart}.${fracPart}` : intPart);
    if (!Number.isFinite(parsed)) return error('#VALUE!');
    return finite(parsed / 100 ** pctCount);
  });

  register('VALUETOTEXT', (args) => {
    if (args.length < 1 || args.length > 2) return error('#VALUE!');
    const s = scalar(args[0]);
    const format = intArg(args[1], 0);
    if (isError(format)) return format;
    if (format !== 0 && format !== 1) return error('#VALUE!');
    if (s === undefined || s === null) return '';
    if (isError(s)) return s.code;
    if (typeof s === 'boolean') return s ? 'TRUE' : 'FALSE';
    if (typeof s === 'number') return String(s);
    return format === 1 ? `"${s.replace(/"/g, '""')}"` : s;
  });

  register('ARRAYTOTEXT', (args) => {
    if (args.length < 1 || args.length > 2) return error('#VALUE!');
    if (args[0] === undefined || isLambda(args[0])) return error('#VALUE!');
    const format = intArg(args[1], 0);
    if (isError(format)) return format;
    if (format !== 0 && format !== 1) return error('#VALUE!');
    const rows = toRows(args[0]);
    const fmt = (item: Item): string => {
      if (item === null) return '';
      if (isError(item)) return item.code;
      if (typeof item === 'boolean') return item ? 'TRUE' : 'FALSE';
      if (typeof item === 'number') return String(item);
      return format === 1 ? `"${item.replace(/"/g, '""')}"` : item;
    };
    if (format === 1) {
      return `{${rows.map((r) => r.map(fmt).join(',')).join(';')}}`;
    }
    return rows.flat().map(fmt).join(', ');
  });

  const compileSafeRegex = (pattern: string, flags: string): RegExp | FormulaError => {
    if (pattern.length > 512) return error('#VALUE!');
    try {
      return new RegExp(pattern, flags);
    } catch {
      return error('#VALUE!');
    }
  };

  register('REGEXTEST', (args) => {
    if (args.length < 2 || args.length > 3) return error('#VALUE!');
    const text = strArg(args[0]);
    const pattern = strArg(args[1]);
    const caseInsensitive = intArg(args[2], 0);
    if (isError(text)) return text;
    if (isError(pattern)) return pattern;
    if (isError(caseInsensitive)) return caseInsensitive;
    const re = compileSafeRegex(pattern, caseInsensitive === 1 ? 'iu' : 'u');
    if (isError(re)) return re;
    return re.test(text);
  });

  register('REGEXEXTRACT', (args) => {
    if (args.length < 2 || args.length > 4) return error('#VALUE!');
    const text = strArg(args[0]);
    const pattern = strArg(args[1]);
    const returnMode = intArg(args[2], 0);
    const caseInsensitive = intArg(args[3], 0);
    if (isError(text)) return text;
    if (isError(pattern)) return pattern;
    if (isError(returnMode)) return returnMode;
    if (isError(caseInsensitive)) return caseInsensitive;
    const flags = `${returnMode === 1 ? 'g' : ''}${caseInsensitive === 1 ? 'i' : ''}u`;
    const re = compileSafeRegex(pattern, flags);
    if (isError(re)) return re;
    if (returnMode === 1) {
      const matches = [...text.matchAll(re)].map((m) => m[0]);
      if (matches.length === 0) return error('#N/A');
      if (matches.length > MAX_ARRAY_CELLS) return error('#NUM!');
      return arrayOf([matches]);
    }
    const m = re.exec(text);
    if (m === null) return error('#N/A');
    if (returnMode === 2) {
      const groups = m.slice(1).map((g) => g ?? '');
      return groups.length === 0 ? error('#N/A') : arrayOf([groups]);
    }
    return m[0]!;
  });

  register('REGEXREPLACE', (args) => {
    if (args.length < 3 || args.length > 5) return error('#VALUE!');
    const text = strArg(args[0]);
    const pattern = strArg(args[1]);
    const replacement = strArg(args[2]);
    const occurrence = intArg(args[3], 0);
    const caseInsensitive = intArg(args[4], 0);
    if (isError(text)) return text;
    if (isError(pattern)) return pattern;
    if (isError(replacement)) return replacement;
    if (isError(occurrence)) return occurrence;
    if (isError(caseInsensitive)) return caseInsensitive;
    const re = compileSafeRegex(pattern, `g${caseInsensitive === 1 ? 'i' : ''}u`);
    if (isError(re)) return re;
    if (occurrence === 0) return text.replace(re, replacement);
    const matches = [...text.matchAll(re)];
    if (matches.length === 0) return text;
    const targetIdx = occurrence > 0 ? occurrence - 1 : matches.length + occurrence;
    if (targetIdx < 0 || targetIdx >= matches.length) return text;
    let seen = 0;
    return text.replace(re, (...mArgs) => {
      const matchStr = mArgs[0] as string;
      const cur = seen;
      seen += 1;
      if (cur !== targetIdx) return matchStr;
      return matchStr.replace(new RegExp(pattern, caseInsensitive === 1 ? 'iu' : 'u'), replacement);
    });
  });

  register('ISLOGICAL', ([v]) => {
    const s = scalar(v);
    return typeof s === 'boolean';
  });

  register('ISNONTEXT', ([v]) => {
    const s = scalar(v);
    return typeof s !== 'string';
  });

  register('ISERR', ([v]) => {
    const s = scalar(v);
    return isError(s) && s.code !== '#N/A';
  });

  register('ISEVEN', ([v]) => {
    const n = numArg(v);
    return isError(n) ? n : Math.trunc(n) % 2 === 0;
  });

  register('ISODD', ([v]) => {
    const n = numArg(v);
    return isError(n) ? n : Math.abs(Math.trunc(n)) % 2 === 1;
  });

  register('TYPE', ([v]) => {
    if (v === undefined) return 1;
    if (isLambda(v)) return 128;
    if (isArray(v) && (v.rows.length > 1 || (v.rows[0]?.length ?? 0) > 1)) return 64;
    const s = scalar(v);
    if (s === undefined || s === null || typeof s === 'number') return 1;
    if (typeof s === 'string') return 2;
    if (typeof s === 'boolean') return 4;
    if (isError(s)) return 16;
    return 1;
  });

  register('ERROR.TYPE', ([v]) => {
    const s = scalar(v);
    if (!isError(s)) return error('#N/A');
    const idx = EXCEL_ERROR_VALUES.indexOf(s.code);
    return idx >= 0 && idx < 8 ? idx + 1 : error('#N/A');
  });

  register('NA', (args) => (args.length === 0 ? error('#N/A') : error('#VALUE!')));

  // ---------------------------------------------------------------------------
  // Date & Time functions (serial-based via `@cellforge/model`)
  // ---------------------------------------------------------------------------

  register('TODAY', (args) => {
    if (args.length !== 0) return error('#VALUE!');
    const now = new Date();
    return partsToSerial(
      { year: now.getFullYear(), month: now.getMonth() + 1, day: now.getDate() },
      '1900',
    );
  });

  register('NOW', (args) => {
    if (args.length !== 0) return error('#VALUE!');
    const now = new Date();
    const daySerial = partsToSerial(
      { year: now.getFullYear(), month: now.getMonth() + 1, day: now.getDate() },
      '1900',
    );
    const frac = (now.getHours() * 3600 + now.getMinutes() * 60 + now.getSeconds()) / 86_400;
    return daySerial + frac;
  });

  register('TIME', (args) => {
    if (args.length !== 3) return error('#VALUE!');
    const h = intArg(args[0]);
    const m = intArg(args[1]);
    const s = intArg(args[2]);
    if (isError(h)) return h;
    if (isError(m)) return m;
    if (isError(s)) return s;
    const totalSec = h * 3600 + m * 60 + s;
    if (totalSec < 0) return error('#NUM!');
    return finite((totalSec % 86_400) / 86_400);
  });

  const timeParts = (serial: number): { h: number; m: number; s: number } => {
    const frac = serial - Math.floor(serial);
    const totalSec = Math.round(frac * 86_400) % 86_400;
    return {
      h: Math.floor(totalSec / 3600),
      m: Math.floor((totalSec % 3600) / 60),
      s: totalSec % 60,
    };
  };

  register('HOUR', ([v]) => {
    const n = numArg(v);
    if (isError(n)) return n;
    return n < 0 ? error('#NUM!') : timeParts(n).h;
  });

  register('MINUTE', ([v]) => {
    const n = numArg(v);
    if (isError(n)) return n;
    return n < 0 ? error('#NUM!') : timeParts(n).m;
  });

  register('SECOND', ([v]) => {
    const n = numArg(v);
    if (isError(n)) return n;
    return n < 0 ? error('#NUM!') : timeParts(n).s;
  });

  register('DATEVALUE', (args) => {
    if (args.length !== 1) return error('#VALUE!');
    const text = strArg(args[0]);
    if (isError(text)) return text;
    const t = text.trim();
    const iso = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(t);
    if (iso !== null) {
      const y = Number(iso[1]);
      const mo = Number(iso[2]);
      const d = Number(iso[3]);
      if (mo >= 1 && mo <= 12 && d >= 1 && d <= 31) {
        return partsToSerial({ year: y, month: mo, day: d }, '1900');
      }
    }
    const slash = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(t);
    if (slash !== null) {
      const a = Number(slash[1]);
      const b = Number(slash[2]);
      const y = Number(slash[3]);
      // Treat dd/mm/yyyy if first part > 12, else mm/dd/yyyy (Excel US default).
      const mo = a > 12 ? b : a;
      const d = a > 12 ? a : b;
      if (mo >= 1 && mo <= 12 && d >= 1 && d <= 31) {
        return partsToSerial({ year: y, month: mo, day: d }, '1900');
      }
    }
    return error('#VALUE!');
  });

  register('TIMEVALUE', (args) => {
    if (args.length !== 1) return error('#VALUE!');
    const text = strArg(args[0]);
    if (isError(text)) return text;
    const m = /^(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM)?$/i.exec(text.trim());
    if (m === null) return error('#VALUE!');
    let h = Number(m[1]);
    const min = Number(m[2]);
    const sec = m[3] === undefined ? 0 : Number(m[3]);
    const ampm = m[4]?.toUpperCase();
    if (ampm === 'PM' && h < 12) h += 12;
    if (ampm === 'AM' && h === 12) h = 0;
    if (h > 23 || min > 59 || sec > 59) return error('#VALUE!');
    return finite((h * 3600 + min * 60 + sec) / 86_400);
  });

  const dayOfWeekMon0 = (serial: number): number => {
    // 1900-01-01 (serial 1) was Monday -> index 0 (0=Mon..6=Sun); adjust for Excel 1900 leap bug >= 61.
    const d = Math.floor(serial);
    const adjusted = d >= 61 ? d - 1 : d;
    return (((adjusted - 1) % 7) + 7) % 7;
  };

  register('ISOWEEKNUM', (args) => {
    if (args.length !== 1) return error('#VALUE!');
    const s = numArg(args[0]);
    if (isError(s)) return s;
    if (s < 1) return error('#NUM!');
    const d = Math.floor(s);
    const dow = dayOfWeekMon0(d); // 0=Mon..6=Sun
    const thursday = d + (3 - dow);
    const thursParts = serialToParts(thursday, '1900');
    const jan1 = partsToSerial({ year: thursParts.year, month: 1, day: 1 }, '1900');
    return Math.floor((thursday - jan1) / 7) + 1;
  });

  register('WEEKNUM', (args) => {
    if (args.length < 1 || args.length > 2) return error('#VALUE!');
    const s = numArg(args[0]);
    const returnType = intArg(args[1], 1);
    if (isError(s)) return s;
    if (isError(returnType)) return returnType;
    if (s < 1) return error('#NUM!');
    if (returnType === 21) {
      const d = Math.floor(s);
      const dow = dayOfWeekMon0(d);
      const thursday = d + (3 - dow);
      const thursParts = serialToParts(thursday, '1900');
      const jan1 = partsToSerial({ year: thursParts.year, month: 1, day: 1 }, '1900');
      return Math.floor((thursday - jan1) / 7) + 1;
    }
    const startMon = returnType === 2 || returnType === 11;
    const parts = serialToParts(Math.floor(s), '1900');
    const jan1 = partsToSerial({ year: parts.year, month: 1, day: 1 }, '1900');
    const jan1Dow = startMon ? dayOfWeekMon0(jan1) : (dayOfWeekMon0(jan1) + 1) % 7;
    return Math.floor((Math.floor(s) - jan1 + jan1Dow) / 7) + 1;
  });

  register('WORKDAY', (args) => {
    if (args.length < 2 || args.length > 3) return error('#VALUE!');
    const start = numArg(args[0]);
    const days = intArg(args[1]);
    if (isError(start)) return start;
    if (isError(days)) return days;
    const holidays = new Set<number>();
    if (args[2] !== undefined) {
      const hNums = collectNums([args[2]]);
      if (isError(hNums)) return hNums;
      for (const h of hNums) holidays.add(Math.floor(h));
    }
    let cur = Math.floor(start);
    let remaining = Math.abs(days);
    const step = days >= 0 ? 1 : -1;
    while (remaining > 0) {
      cur += step;
      const dow = dayOfWeekMon0(cur);
      if (dow < 5 && !holidays.has(cur)) remaining -= 1;
    }
    return cur;
  });

  register('YEARFRAC', (args) => {
    if (args.length < 2 || args.length > 3) return error('#VALUE!');
    const s1 = numArg(args[0]);
    const s2 = numArg(args[1]);
    const basis = intArg(args[2], 0);
    if (isError(s1)) return s1;
    if (isError(s2)) return s2;
    if (isError(basis)) return basis;
    if (basis < 0 || basis > 4) return error('#NUM!');
    const lo = Math.min(Math.floor(s1), Math.floor(s2));
    const hi = Math.max(Math.floor(s1), Math.floor(s2));
    if (basis === 2) return finite((hi - lo) / 360);
    if (basis === 3) return finite((hi - lo) / 365);
    const p1 = serialToParts(lo, '1900');
    const p2 = serialToParts(hi, '1900');
    if (basis === 0 || basis === 4) {
      let d1 = p1.day;
      let d2 = p2.day;
      if (basis === 0) {
        if (d1 === 31) d1 = 30;
        if (d2 === 31 && d1 >= 30) d2 = 30;
      } else {
        if (d1 === 31) d1 = 30;
        if (d2 === 31) d2 = 30;
      }
      return finite(((p2.year - p1.year) * 360 + (p2.month - p1.month) * 30 + (d2 - d1)) / 360);
    }
    // Basis 1: Actual/Actual.
    const isLeap = (y: number): boolean => (y % 4 === 0 && y % 100 !== 0) || y % 400 === 0;
    let totalDays = 0;
    let years = 0;
    for (let y = p1.year; y <= p2.year; y += 1) {
      totalDays += isLeap(y) ? 366 : 365;
      years += 1;
    }
    return finite((hi - lo) / (totalDays / years));
  });
}
