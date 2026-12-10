/**
 * Formula auditing: trace precedents, trace dependents, and step-by-step evaluation.
 *
 * Pure over {@link WorkbookModel}: never mutates the workbook and requires no
 * DOM or Node APIs.
 */

import {
  columnIndexToName,
  expandStructuredReferences,
  formatRangeA1,
  normalizeRange,
  parseCellKey,
  qualifyReference,
  sheetByName,
  toCellKey,
  type CellKey,
  type CellRef,
  type SheetModel,
  type WorkbookModel,
} from '@cellforge/model';

import { calculateWorkbook, type Calculation } from './calculator.js';
import { evaluate, type EvalContext, type Host } from './evaluate.js';
import { parseFormula, type Node } from './parser.js';
import { arrayOf, error, formatNumber, isArray, isError, isLambda, type Item, type Value } from './values.js';

/** A cell or range reference discovered by auditing. */
export interface FormulaReference {
  /** Target worksheet name. */
  sheet: string;
  /** Top-left cell (0-based). */
  from: CellRef;
  /** Bottom-right cell (0-based). */
  to: CellRef;
  /** Formatted A1 range without sheet prefix (e.g. `B2` or `B2:B10`). */
  rangeA1: string;
  /** Qualified label (e.g. `B2` on same sheet or `Sheet2!B2:C4`). */
  label: string;
}

/** One step of bottom-up formula evaluation. */
export interface FormulaEvalStep {
  /** Readable sub-expression text. */
  expression: string;
  /** Formatted evaluated result of that sub-expression. */
  result: string;
}

/** Complete formula audit snapshot for a single cell. */
export interface FormulaAuditResult {
  sheet: string;
  cell: CellKey;
  formula?: string;
  precedents: FormulaReference[];
  dependents: FormulaReference[];
  steps: FormulaEvalStep[];
  finalResult?: string;
  error?: string;
}

/** Formats a parsed formula AST back into readable formula text. */
export function formatFormulaNode(node: Node): string {
  switch (node.t) {
    case 'num':
      return formatNumber(node.v);
    case 'str':
      return `"${node.v.replace(/"/g, '""')}"`;
    case 'bool':
      return node.v ? 'TRUE' : 'FALSE';
    case 'err':
      return node.v;
    case 'name':
      return node.name;
    case 'ref': {
      const range =
        node.wholeCol === true
          ? `${columnIndexToName(node.from.col)}:${columnIndexToName(node.to.col)}`
          : node.wholeRow === true
            ? `${node.from.row + 1}:${node.to.row + 1}`
            : formatRangeA1({ start: node.from, end: node.to });
      if (node.sheet !== undefined && node.endSheet !== undefined) {
        return `'${node.sheet.replace(/'/g, "''")}:${node.endSheet.replace(/'/g, "''")}'!${range}`;
      }
      return node.sheet === undefined ? range : qualifyReference(node.sheet, range);
    }
    case 'unary':
      return `${node.op}${formatFormulaNode(node.arg)}`;
    case 'percent':
      return `${formatFormulaNode(node.arg)}%`;
    case 'spill':
      return `${formatFormulaNode(node.arg)}#`;
    case 'binary':
      return `(${formatFormulaNode(node.left)} ${node.op} ${formatFormulaNode(node.right)})`;
    case 'call':
      return `${node.name}(${node.args.map((a) => (a === null ? '' : formatFormulaNode(a))).join(', ')})`;
    case 'invoke':
      return `${formatFormulaNode(node.callee)}(${node.args.map((a) => (a === null ? '' : formatFormulaNode(a))).join(', ')})`;
    case 'array':
      return `{${node.rows.map((row) => row.map(formatFormulaNode).join(',')).join(';')}}`;
  }
}

/** Formats an evaluated {@link Value} concisely for step-by-step display. */
function formatValue(value: Value): string {
  if (isLambda(value)) return 'LAMBDA(...)';
  if (isError(value)) return value.code;
  if (isArray(value)) {
    const rows = value.rows.slice(0, 4).map((row) => row.slice(0, 4).map(formatItem).join(', '));
    const suffix = value.rows.length > 4 || (value.rows[0]?.length ?? 0) > 4 ? '; …' : '';
    return `{${rows.join('; ')}${suffix}}`;
  }
  return formatItem(value);
}

function formatItem(item: Item): string {
  if (item === null) return '0';
  if (isError(item)) return item.code;
  if (typeof item === 'number') return formatNumber(item);
  if (typeof item === 'boolean') return item ? 'TRUE' : 'FALSE';
  return `"${item}"`;
}

function findDefinedName(workbook: WorkbookModel, sheetId: string, upperName: string) {
  const local = workbook.definedNames.find(
    (entry) => entry.sheetId === sheetId && entry.name.toUpperCase() === upperName,
  );
  if (local !== undefined) return local;
  return workbook.definedNames.find(
    (entry) => entry.sheetId === undefined && entry.name.toUpperCase() === upperName,
  );
}

function collectNodeRefs(
  node: Node,
  workbook: WorkbookModel,
  currentSheet: SheetModel,
  out: FormulaReference[],
  seen: Set<string>,
  visitedNames: Set<string>,
): void {
  switch (node.t) {
    case 'ref': {
      const bounds = normalizeRange({ start: node.from, end: node.to });
      const rangeA1 =
        node.wholeCol === true
          ? `${columnIndexToName(bounds.start.col)}:${columnIndexToName(bounds.end.col)}`
          : node.wholeRow === true
            ? `${bounds.start.row + 1}:${bounds.end.row + 1}`
            : formatRangeA1(bounds);
      const targetSheets: SheetModel[] = [];
      if (node.sheet !== undefined && node.endSheet !== undefined) {
        const s1 = workbook.sheets.findIndex((s) => s.name.toLowerCase() === node.sheet!.toLowerCase());
        const s2 = workbook.sheets.findIndex((s) => s.name.toLowerCase() === node.endSheet!.toLowerCase());
        if (s1 >= 0 && s2 >= 0) {
          targetSheets.push(...workbook.sheets.slice(Math.min(s1, s2), Math.max(s1, s2) + 1));
        }
      } else {
        const targetSheet = node.sheet === undefined ? currentSheet : sheetByName(workbook, node.sheet);
        if (targetSheet !== undefined) targetSheets.push(targetSheet);
      }
      const names = targetSheets.length > 0 ? targetSheets.map((s) => s.name) : [node.sheet ?? currentSheet.name];
      for (const sheetName of names) {
        const dedupKey = `${sheetName.toLowerCase()}!${rangeA1}`;
        if (!seen.has(dedupKey)) {
          seen.add(dedupKey);
          const label =
            sheetName.toLowerCase() === currentSheet.name.toLowerCase()
              ? rangeA1
              : qualifyReference(sheetName, rangeA1);
          out.push({ sheet: sheetName, from: bounds.start, to: bounds.end, rangeA1, label });
        }
      }
      return;
    }
    case 'name': {
      const upper = node.name.toUpperCase();
      if (visitedNames.has(upper) || visitedNames.size >= 8) return;
      const defined = findDefinedName(workbook, currentSheet.id, upper);
      if (defined === undefined) return;
      const nextVisited = new Set(visitedNames);
      nextVisited.add(upper);
      try {
        const expanded = expandStructuredReferences(workbook, defined.refersTo, { sheet: currentSheet });
        const parsed = parseFormula(expanded);
        collectNodeRefs(parsed, workbook, currentSheet, out, seen, nextVisited);
      } catch {
        // Ignore unparseable defined names during auditing.
      }
      return;
    }
    case 'unary':
    case 'percent':
    case 'spill':
      collectNodeRefs(node.arg, workbook, currentSheet, out, seen, visitedNames);
      return;
    case 'binary':
      collectNodeRefs(node.left, workbook, currentSheet, out, seen, visitedNames);
      collectNodeRefs(node.right, workbook, currentSheet, out, seen, visitedNames);
      return;
    case 'call':
      for (const arg of node.args) {
        if (arg !== null) collectNodeRefs(arg, workbook, currentSheet, out, seen, visitedNames);
      }
      return;
    case 'invoke':
      collectNodeRefs(node.callee, workbook, currentSheet, out, seen, visitedNames);
      for (const arg of node.args) {
        if (arg !== null) collectNodeRefs(arg, workbook, currentSheet, out, seen, visitedNames);
      }
      return;
    case 'array':
      for (const row of node.rows) {
        for (const el of row) collectNodeRefs(el, workbook, currentSheet, out, seen, visitedNames);
      }
      return;
    default:
      return;
  }
}

/**
 * Finds all direct cell and range precedents referenced by the formula in `sheetName!cellKey`.
 *
 * @param workbook Workbook to inspect.
 * @param sheetName Worksheet name.
 * @param cellKey Cell reference (e.g. `C5`).
 * @returns Deduplicated list of precedent references.
 */
export function tracePrecedents(workbook: WorkbookModel, sheetName: string, cellKey: CellKey): FormulaReference[] {
  const sheet = sheetByName(workbook, sheetName);
  if (sheet === undefined) return [];
  const normalizedKey = cellKey.toUpperCase();
  const cell = sheet.cells.get(normalizedKey);
  if (cell?.f === undefined || cell.f.trim() === '') return [];
  try {
    const expanded = expandStructuredReferences(workbook, cell.f, { sheet });
    const ast = parseFormula(expanded);
    const refs: FormulaReference[] = [];
    collectNodeRefs(ast, workbook, sheet, refs, new Set(), new Set());
    return refs;
  } catch {
    return [];
  }
}

/**
 * Finds all formula cells across the workbook whose direct precedents include `sheetName!cellKey`.
 *
 * @param workbook Workbook to inspect.
 * @param sheetName Target worksheet name.
 * @param cellKey Target cell key.
 * @returns List of dependent formula cells.
 */
export function traceDependents(workbook: WorkbookModel, sheetName: string, cellKey: CellKey): FormulaReference[] {
  const targetSheet = sheetByName(workbook, sheetName);
  const targetRef = parseCellKey(cellKey.toUpperCase());
  if (targetSheet === undefined || targetRef === undefined) return [];
  const targetSheetLower = targetSheet.name.toLowerCase();
  const dependents: FormulaReference[] = [];

  for (const sheet of workbook.sheets) {
    for (const [key, cell] of sheet.cells) {
      if (cell.f === undefined || cell.f.trim() === '') continue;
      if (sheet.id === targetSheet.id && key.toUpperCase() === cellKey.toUpperCase()) continue;
      const precedents = tracePrecedents(workbook, sheet.name, key);
      const hits = precedents.some(
        (ref) =>
          ref.sheet.toLowerCase() === targetSheetLower &&
          targetRef.row >= ref.from.row &&
          targetRef.row <= ref.to.row &&
          targetRef.col >= ref.from.col &&
          targetRef.col <= ref.to.col,
      );
      if (hits) {
        const parsed = parseCellKey(key);
        if (parsed === undefined) continue;
        const label =
          sheet.id === targetSheet.id ? key.toUpperCase() : qualifyReference(sheet.name, key.toUpperCase());
        dependents.push({
          sheet: sheet.name,
          from: parsed,
          to: parsed,
          rangeA1: key.toUpperCase(),
          label,
        });
      }
    }
  }

  return dependents;
}

function buildAuditHost(workbook: WorkbookModel, calculation: Calculation): Host {
  const sheetById = new Map(workbook.sheets.map((s) => [s.id, s]));

  const readItem = (sheetId: string, key: CellKey): Item => {
    const computed = calculation.cells.get(sheetId)?.get(key);
    if (computed !== undefined) {
      if (computed.type === 'e') return error(String(computed.value) as never);
      if (computed.value === undefined) return null;
      return computed.value;
    }
    const cell = sheetById.get(sheetId)?.cells.get(key);
    if (cell === undefined || cell.t === 'z' || cell.v === undefined) return null;
    if (cell.t === 'e') return error(String(cell.v) as never);
    return cell.v;
  };

  const host: Host = {
    sheetId: (name) => sheetByName(workbook, name)?.id,
    range: (sheetId, from, to) => {
      if (from.row === to.row && from.col === to.col) {
        return readItem(sheetId, toCellKey(from));
      }
      const rows: Item[][] = [];
      for (let r = from.row; r <= to.row; r += 1) {
        const row: Item[] = [];
        for (let c = from.col; c <= to.col; c += 1) {
          row.push(readItem(sheetId, toCellKey({ row: r, col: c })));
        }
        rows.push(row);
      }
      return arrayOf(rows);
    },
    spill: (sheetId, anchor) => readItem(sheetId, toCellKey(anchor)),
    resolveName: (sheetId, upperName, at) => {
      const sheet = sheetById.get(sheetId);
      const defined = findDefinedName(workbook, sheetId, upperName);
      if (sheet === undefined || defined === undefined) return undefined;
      try {
        const expanded = expandStructuredReferences(workbook, defined.refersTo, { sheet });
        const node = parseFormula(expanded);
        const ctx: EvalContext = {
          host,
          sheetId,
          ...(at === undefined ? {} : { at }),
          scope: new Map(),
          state: { depth: 0, steps: 0 },
        };
        return evaluate(node, ctx);
      } catch {
        return error('#NAME?');
      }
    },
  };
  return host;
}

/**
 * Evaluates a cell's formula step-by-step (bottom-up over non-literal sub-expressions).
 *
 * @param workbook Workbook holding the cell.
 * @param sheetName Worksheet name.
 * @param cellKey Cell key.
 * @returns Ordered evaluation steps and final formatted value.
 */
export function evaluateFormulaSteps(
  workbook: WorkbookModel,
  sheetName: string,
  cellKey: CellKey,
): { steps: FormulaEvalStep[]; finalResult?: string; error?: string } {
  const sheet = sheetByName(workbook, sheetName);
  const key = cellKey.toUpperCase();
  const cell = sheet?.cells.get(key);
  if (sheet === undefined || cell?.f === undefined || cell.f.trim() === '') {
    return { steps: [] };
  }

  let ast: Node;
  try {
    const expanded = expandStructuredReferences(workbook, cell.f, { sheet });
    ast = parseFormula(expanded);
  } catch (caught) {
    return { steps: [], error: caught instanceof Error ? caught.message : String(caught) };
  }

  const calculation = calculateWorkbook(workbook);
  const host = buildAuditHost(workbook, calculation);
  const at = parseCellKey(key);
  const makeContext = (): EvalContext => ({
    host,
    sheetId: sheet.id,
    ...(at === undefined ? {} : { at }),
    scope: new Map(),
    state: { depth: 0, steps: 0 },
  });

  const steps: FormulaEvalStep[] = [];
  const seenExpressions = new Set<string>();

  const walk = (node: Node): void => {
    if (steps.length >= 40) return;
    switch (node.t) {
      case 'num':
      case 'str':
      case 'bool':
      case 'err':
        return;
      case 'unary':
      case 'percent':
      case 'spill':
        walk(node.arg);
        break;
      case 'binary':
        walk(node.left);
        walk(node.right);
        break;
      case 'call':
        // Avoid evaluating LET/LAMBDA parameter identifiers standalone outside their scope.
        if (node.name !== 'LET' && node.name !== 'LAMBDA') {
          for (const arg of node.args) {
            if (arg !== null) walk(arg);
          }
        }
        break;
      case 'invoke':
        walk(node.callee);
        for (const arg of node.args) {
          if (arg !== null) walk(arg);
        }
        break;
      case 'array':
        for (const row of node.rows) {
          for (const el of row) walk(el);
        }
        break;
      case 'ref':
      case 'name':
        break;
    }

    const expression = formatFormulaNode(node);
    if (seenExpressions.has(expression)) return;
    seenExpressions.add(expression);
    const val = evaluate(node, makeContext());
    steps.push({ expression, result: formatValue(val) });
  };

  walk(ast);
  const finalVal = evaluate(ast, makeContext());
  return { steps, finalResult: formatValue(finalVal) };
}

/**
 * Produces the full audit summary (precedents, dependents, and step-by-step evaluation)
 * for a single cell.
 */
export function auditCellFormula(
  workbook: WorkbookModel,
  sheetName: string,
  cellKey: CellKey,
): FormulaAuditResult {
  const sheet = sheetByName(workbook, sheetName);
  const key = cellKey.toUpperCase();
  const cell = sheet?.cells.get(key);
  const precedents = tracePrecedents(workbook, sheetName, key);
  const dependents = traceDependents(workbook, sheetName, key);
  const evalOut = evaluateFormulaSteps(workbook, sheetName, key);
  return {
    sheet: sheet?.name ?? sheetName,
    cell: key,
    ...(cell?.f === undefined ? {} : { formula: cell.f }),
    precedents,
    dependents,
    steps: evalOut.steps,
    ...(evalOut.finalResult === undefined ? {} : { finalResult: evalOut.finalResult }),
    ...(evalOut.error === undefined ? {} : { error: evalOut.error }),
  };
}
