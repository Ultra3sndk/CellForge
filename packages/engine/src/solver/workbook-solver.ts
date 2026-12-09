/**
 * Goal Seek and Solver over a workbook model.
 *
 * Both treat the workbook as a function: write numbers into the changing cells,
 * recalculate with {@link calculateWorkbook}, read the target cells. The caller's
 * workbook is never touched while searching — a private clone is — and the answer
 * is written back only when `apply` is asked for, as the Excel dialogs' OK button.
 *
 * Solver first asks whether the model is linear, by measuring it: the objective and
 * every constraint cell are read at the origin, at each unit vector, and at a few
 * other points, and the model is linear if one coefficient per variable explains
 * them all. A linear model goes to the simplex, exactly; anything else — a product
 * of two variables, a `SQRT`, an `IF` — goes to the derivative-free nonlinear search,
 * which finds a local optimum. The two never disagree silently: the outcome says
 * which one ran.
 */

import {
  addSheet,
  applyStyleToRange,
  cloneWorkbook,
  forEachCellInRange,
  normalizeRange,
  parseCellKey,
  parseRange,
  qualifyReference,
  setCellValue,
  sheetByName,
  toCellKey,
  type CellKey,
  type CellModel,
  type SheetModel,
  type WorkbookModel,
} from '@cellforge/model';

import {
  IncrementalWorkbookCalculator,
  applyCalculation,
  calculateWorkbook,
  createIncrementalCalculator,
  type Calculation,
} from '../formula/calculator.js';
import { goalSeek, type GoalSeekOptions, type GoalSeekResult } from './goal-seek.js';
import { solveNonlinear } from './nonlinear.js';
import { solveLinearProgram, type LinearConstraint, type Relation } from './simplex.js';

/** Most cells one reference can expand to. */
const MAX_REFERENCE_CELLS = 5000;

/** A cell of a workbook. */
export interface CellAddress {
  sheet: SheetModel;
  key: CellKey;
}

function readSheetPrefix(src: string, from: number, original: string): { sheetName?: string; next: number } {
  if (src[from] === "'") {
    let end = from + 1;
    let name = '';
    for (;;) {
      if (end >= src.length) throw new Error(`Invalid reference "${original}"`);
      if (src[end] === "'") {
        if (src[end + 1] === "'") {
          name += "'";
          end += 2;
          continue;
        }
        break;
      }
      name += src[end];
      end += 1;
    }
    if (name === '' || src[end + 1] !== '!') throw new Error(`Invalid reference "${original}"`);
    return { sheetName: name, next: end + 2 };
  }
  for (let i = from; i < src.length; i += 1) {
    if (src[i] === ':') return { next: from };
    if (src[i] === '!') {
      const sheetName = src.slice(from, i).trim();
      if (sheetName === '' || sheetName.includes("'")) throw new Error(`Invalid reference "${original}"`);
      return { sheetName, next: i + 1 };
    }
  }
  return { next: from };
}

/**
 * Expands a reference into its cells, row by row.
 *
 * @param workbook Workbook the reference is read in.
 * @param text `B2`, `B2:C4`, `Feuil1!B2`, `'Mes ventes'!$B$2:$B$9`.
 * @param defaultSheet Sheet of a reference that names none; the first sheet by default.
 * @returns The cells in reading order.
 * @throws Error when the sheet or the address does not exist, or the range is too large.
 */
export function expandReference(workbook: WorkbookModel, text: string, defaultSheet?: string): CellAddress[] {
  const trimmed = text.trim();
  if (trimmed === '') throw new Error(`Invalid reference "${text}"`);
  const firstPrefix = readSheetPrefix(trimmed, 0, text);
  const colon = trimmed.indexOf(':', firstPrefix.next);
  const sheetName = firstPrefix.sheetName ?? defaultSheet;
  let startKey: string;
  let endKey: string | undefined;
  if (colon < 0) {
    startKey = trimmed.slice(firstPrefix.next).trim();
  } else {
    startKey = trimmed.slice(firstPrefix.next, colon).trim();
    const secondPrefix = readSheetPrefix(trimmed, colon + 1, text);
    if (secondPrefix.sheetName !== undefined) {
      if (
        firstPrefix.sheetName === undefined ||
        secondPrefix.sheetName.toLowerCase() !== firstPrefix.sheetName.toLowerCase()
      ) {
        throw new Error(`Invalid reference "${text}"`);
      }
    }
    endKey = trimmed.slice(secondPrefix.next).trim();
    if (endKey.includes(':')) throw new Error(`Invalid reference "${text}"`);
  }
  const sheet = sheetName === undefined ? workbook.sheets[0] : sheetByName(workbook, sheetName);
  if (sheet === undefined) throw new Error(`Unknown sheet in reference "${text}"`);
  const start = parseCellKey(startKey);
  if (start === undefined) throw new Error(`Invalid reference "${text}"`);
  const end = endKey === undefined ? start : parseCellKey(endKey);
  if (end === undefined) throw new Error(`Invalid reference "${text}"`);
  const range = normalizeRange({ start, end });
  const cells: CellAddress[] = [];
  forEachCellInRange(range, (ref) => {
    cells.push({ sheet, key: toCellKey(ref) });
    if (cells.length > MAX_REFERENCE_CELLS) throw new Error(`Reference "${text}" is too large`);
  });
  return cells;
}

/**
 * A private copy of a workbook that can be asked "what if these cells held…?".
 */
class WorkbookProbe {
  readonly #copy: WorkbookModel;
  readonly #calculator: IncrementalWorkbookCalculator;
  #lastInput: string | undefined;
  #last: Calculation | undefined;
  /** Recalculations performed. */
  calculations = 0;

  /**
   * @param workbook Workbook to copy.
   */
  constructor(workbook: WorkbookModel) {
    this.#copy = cloneWorkbook(workbook);
    this.#calculator = createIncrementalCalculator(this.#copy);
  }

  /**
   * Finds the copy of a cell's sheet.
   *
   * @param address Cell of the original workbook.
   * @returns The copy's sheet.
   */
  #sheetOf(address: CellAddress): SheetModel {
    const sheet = this.#copy.sheets.find((candidate) => candidate.id === address.sheet.id);
    if (sheet === undefined) throw new Error(`Unknown sheet ${address.sheet.name}`);
    return sheet;
  }

  /**
   * Puts numbers into cells and recalculates, unless these very numbers were just tried.
   *
   * @param cells Cells to write.
   * @param values Their values.
   * @returns The calculation.
   */
  set(cells: readonly CellAddress[], values: readonly number[]): Calculation {
    const input = values.join(',');
    if (this.#last !== undefined && input === this.#lastInput) return this.#last;
    const changes: { sheetId: string; key: CellKey }[] = [];
    cells.forEach((address, index) => {
      const sheet = this.#sheetOf(address);
      const cell: CellModel = { ...(sheet.cells.get(address.key) ?? { t: 'n' }), t: 'n', v: values[index]! };
      delete cell.f;
      delete cell.F;
      delete cell.D;
      delete cell.w;
      sheet.cells.set(address.key, cell);
      changes.push({ sheetId: sheet.id, key: address.key });
    });
    this.#last = this.#calculator.recalculate(this.#last === undefined ? undefined : changes);
    this.#lastInput = input;
    this.calculations += 1;
    return this.#last;
  }

  /**
   * Reads a cell as a number.
   *
   * @param calculation Calculation to read from.
   * @param address Cell to read.
   * @returns The number; `NaN` for text, an error or nothing.
   */
  read(calculation: Calculation, address: CellAddress): number {
    const computed = calculation.cells.get(address.sheet.id)?.get(address.key);
    if (computed !== undefined) return numberOf(computed.type, computed.value);
    if (calculation.released.get(address.sheet.id)?.has(address.key)) return 0;
    const stored = this.#sheetOf(address).cells.get(address.key);
    return stored === undefined ? 0 : numberOf(stored.t, stored.v);
  }
}

/**
 * Reads a value as a number.
 *
 * @param type Cell type.
 * @param value Cell value.
 * @returns The number, `NaN` when it is not one.
 */
function numberOf(type: string, value: number | string | boolean | undefined): number {
  if (value === undefined || type === 'z') return 0;
  if (type === 'n' || type === 'd') return typeof value === 'number' ? value : Number.NaN;
  if (type === 'b') return value === true ? 1 : 0;
  return Number.NaN;
}

/**
 * Reads the number a cell holds in the real workbook.
 *
 * @param address Cell.
 * @returns Its stored value, `0` when empty.
 */
function storedNumber(address: CellAddress): number {
  const cell = address.sheet.cells.get(address.key);
  return cell === undefined ? 0 : numberOf(cell.t, cell.v);
}

/**
 * Writes numbers into the real workbook and brings every formula up to date.
 *
 * Preserves date cell types (`t: 'd'`) and rolls back variable edits if recalculation throws.
 *
 * @param workbook Workbook to edit.
 * @param cells Cells to write.
 * @param values Their values.
 */
function applyValues(workbook: WorkbookModel, cells: readonly CellAddress[], values: readonly number[]): void {
  for (const value of values) {
    if (!Number.isFinite(value)) throw new RangeError('Solver values must be finite numbers');
  }
  const previous = cells.map((address) => ({
    address,
    cell: address.sheet.cells.get(address.key),
  }));
  try {
    cells.forEach((address, index) => {
      const existing = address.sheet.cells.get(address.key);
      const type = existing?.t === 'd' ? 'd' : 'n';
      const cell: CellModel = { ...(existing ?? { t: type }), t: type, v: values[index]! };
      delete cell.w;
      address.sheet.cells.set(address.key, cell);
    });
    applyCalculation(workbook, calculateWorkbook(workbook));
  } catch (caught) {
    for (const { address, cell } of previous) {
      if (cell === undefined) address.sheet.cells.delete(address.key);
      else address.sheet.cells.set(address.key, cell);
    }
    throw caught;
  }
}

/**
 * Names a cell the way a formula would.
 *
 * @param address Cell.
 * @returns For example `Data!B2`.
 */
function labelOf(address: CellAddress): string {
  return qualifyReference(address.sheet.name, address.key);
}

// ---------------------------------------------------------------------------
// Goal Seek
// ---------------------------------------------------------------------------

/** What to ask of {@link goalSeekWorkbook}. */
export interface WorkbookGoalSeek {
  /** Cell whose value must reach `value`; it holds a formula. */
  target: string;
  /** The value to reach. */
  value: number;
  /** Cell to change; it holds a number, not a formula. */
  changing: string;
  /** Sheet of references that name none. */
  sheet?: string;
  /** First input tried; the changing cell's current value by default. */
  guess?: number;
  min?: number;
  max?: number;
  tolerance?: number;
  maxEvaluations?: number;
  method?: GoalSeekOptions['method'];
}

/** The outcome of {@link goalSeekWorkbook}. */
export interface WorkbookGoalSeekResult extends GoalSeekResult {
  target: string;
  changing: string;
  /** Whether the answer was written into the workbook. */
  applied: boolean;
}

/**
 * Finds the value of one cell that makes another cell reach a target.
 *
 * @param workbook Workbook to search in; edited only when `apply` is set and the search converged.
 * @param request Target cell, wanted value and changing cell.
 * @param options `apply` writes the answer into the changing cell and recalculates, as OK does in Excel.
 * @returns The search outcome.
 * @throws Error when a reference is invalid, the changing cell holds a formula, or the target is not a single cell.
 */
export function goalSeekWorkbook(
  workbook: WorkbookModel,
  request: WorkbookGoalSeek,
  options: { apply?: boolean } = {},
): WorkbookGoalSeekResult {
  const [target, ...extraTargets] = expandReference(workbook, request.target, request.sheet);
  const [changing, ...extraChanging] = expandReference(workbook, request.changing, request.sheet);
  if (target === undefined || extraTargets.length > 0) throw new Error('Goal Seek needs a single target cell');
  if (changing === undefined || extraChanging.length > 0) throw new Error('Goal Seek needs a single changing cell');
  const changingCell = changing.sheet.cells.get(changing.key);
  if (changingCell?.f !== undefined) throw new Error('The changing cell must hold a value, not a formula');
  if (changingCell !== undefined && changingCell.v !== undefined && !Number.isFinite(numberOf(changingCell.t, changingCell.v))) {
    throw new Error('The changing cell must hold a number');
  }

  const probe = new WorkbookProbe(workbook);
  const result = goalSeek((x) => probe.read(probe.set([changing], [x]), target), {
    target: request.value,
    guess: request.guess ?? storedNumber(changing),
    ...(request.min === undefined ? {} : { min: request.min }),
    ...(request.max === undefined ? {} : { max: request.max }),
    ...(request.tolerance === undefined ? {} : { tolerance: request.tolerance }),
    ...(request.maxEvaluations === undefined ? {} : { maxEvaluations: request.maxEvaluations }),
    ...(request.method === undefined ? {} : { method: request.method }),
  });

  const applied = options.apply === true && result.converged;
  if (applied) applyValues(workbook, [changing], [result.x]);
  return { ...result, target: labelOf(target), changing: labelOf(changing), applied };
}

// ---------------------------------------------------------------------------
// Solver
// ---------------------------------------------------------------------------

/** A constraint of a Solver model. */
export interface SolverConstraintSpec {
  /** Cell or range on the left-hand side; for `int` and `bin`, the variable cells concerned. */
  cell: string;
  op: Relation | 'int' | 'bin';
  /** A number, or a cell or range holding the right-hand side. Absent for `int` and `bin`. */
  rhs?: number | string;
}

/** A Solver model: what to optimize, by changing what, subject to what. */
export interface SolverModel {
  /** Cell holding the objective, normally a formula. */
  objective: string;
  /** `max` or `min` the objective, or make it reach `value`. */
  goal: 'max' | 'min' | 'value';
  /** The value to reach when `goal` is `value`. */
  value?: number;
  /** Cells or ranges to change; they hold numbers. */
  variables: readonly string[];
  constraints?: readonly SolverConstraintSpec[];
  /** Make variables without an explicit lower bound non-negative, as Excel's option does; `true` by default. */
  nonNegative?: boolean;
  /** `auto` chooses the simplex for a linear model. */
  method?: 'auto' | 'simplex' | 'nonlinear';
  /** Sheet of references that name none. */
  sheet?: string;
  /** Evaluations the nonlinear search may spend. */
  maxEvaluations?: number;
}

/** One constraint as it stands at the answer. */
export interface SolverConstraintReport {
  label: string;
  lhs: number;
  op: Relation;
  rhs: number;
  satisfied: boolean;
  /** How far from binding: positive when there is room, zero when binding, negative when violated. */
  slack: number;
}

/** How a Solver run ended. */
export type SolverStatus = 'optimal' | 'infeasible' | 'unbounded' | 'limit' | 'unsupported';

/** The outcome of {@link solveWorkbook}. */
export interface SolverOutcome {
  status: SolverStatus;
  /** The algorithm that ran. */
  method: 'simplex' | 'nonlinear';
  /** Whether the model was found linear. */
  linear: boolean;
  message: string;
  /** Objective at the answer; `NaN` when there is none. */
  objective: number;
  variables: { cell: string; value: number }[];
  constraints: SolverConstraintReport[];
  /** Recalculations of the workbook performed. */
  calculations: number;
  /** Whether the answer was written into the workbook. */
  applied: boolean;
}

/** A row of the model: left cell, optional right cell, constant right-hand side. */
interface Row {
  label: string;
  lhs: CellAddress;
  rhsCell?: CellAddress;
  rhs: number;
  op: Relation;
}

/**
 * Solves a model by changing cells of a workbook.
 *
 * @param workbook Workbook holding the model; edited only when `apply` is set and an optimum was found.
 * @param model Objective, variables and constraints.
 * @param options `apply` writes the answer into the variable cells and recalculates.
 * @returns The outcome, with the status stated rather than guessed.
 * @throws Error when a reference is invalid, a variable holds a formula, or a constraint is malformed.
 */
export function solveWorkbook(
  workbook: WorkbookModel,
  model: SolverModel,
  options: { apply?: boolean } = {},
): SolverOutcome {
  const [objective, ...extraObjective] = expandReference(workbook, model.objective, model.sheet);
  if (objective === undefined || extraObjective.length > 0) throw new Error('The objective must be a single cell');
  const variables = model.variables.flatMap((text) => expandReference(workbook, text, model.sheet));
  if (variables.length === 0) throw new Error('Solver needs at least one variable cell');
  const indexOfVariable = new Map(variables.map((address, index) => [`${address.sheet.id}\u0000${address.key}`, index]));
  if (indexOfVariable.size !== variables.length) throw new Error('A variable cell is listed twice');
  for (const variable of variables) {
    const cell = variable.sheet.cells.get(variable.key);
    if (cell?.f !== undefined) throw new Error(`Variable ${labelOf(variable)} holds a formula; it must hold a number`);
    if (cell !== undefined && cell.v !== undefined && !Number.isFinite(numberOf(cell.t, cell.v))) {
      throw new Error(`Variable ${labelOf(variable)} does not hold a number`);
    }
  }
  if (model.goal === 'value' && !Number.isFinite(model.value)) throw new Error('A goal of "value" needs the value to reach');

  const n = variables.length;
  const nonNegative = model.nonNegative ?? true;
  const lower = new Array<number>(n).fill(nonNegative ? 0 : Number.NEGATIVE_INFINITY);
  const upper = new Array<number>(n).fill(Number.POSITIVE_INFINITY);
  const integer = new Array<boolean>(n).fill(false);
  const rows: Row[] = [];

  for (const spec of model.constraints ?? []) {
    const left = expandReference(workbook, spec.cell, model.sheet);
    if (spec.op === 'int' || spec.op === 'bin') {
      for (const address of left) {
        const index = indexOfVariable.get(`${address.sheet.id}\u0000${address.key}`);
        if (index === undefined) throw new Error(`${labelOf(address)} is not a variable: only variables can be integer or binary`);
        integer[index] = true;
        if (spec.op === 'bin') {
          lower[index] = Math.max(lower[index]!, 0);
          upper[index] = Math.min(upper[index]!, 1);
        }
      }
      continue;
    }
    const relation: Relation = spec.op;
    const right = typeof spec.rhs === 'string' ? expandReference(workbook, spec.rhs, model.sheet) : undefined;
    if (spec.rhs === undefined || (typeof spec.rhs === 'number' && !Number.isFinite(spec.rhs))) {
      throw new Error(`Constraint on ${spec.cell} needs a right-hand side`);
    }
    if (right !== undefined && right.length !== 1 && right.length !== left.length) {
      throw new Error(`Constraint ${spec.cell} ${spec.op} ${String(spec.rhs)}: the two sides have different sizes`);
    }
    left.forEach((address, index) => {
      const rhsCell = right === undefined ? undefined : right[right.length === 1 ? 0 : index]!;
      const constant = typeof spec.rhs === 'number' ? spec.rhs : 0;
      const variable = indexOfVariable.get(`${address.sheet.id}\u0000${address.key}`);
      // A variable against a constant is intersected into its bounds, which the solvers treat better than a row.
      if (variable !== undefined && rhsCell === undefined) {
        if (relation === '<=' || relation === '=') upper[variable] = Math.min(upper[variable]!, constant);
        if (relation === '>=' || relation === '=') lower[variable] = Math.max(lower[variable]!, constant);
        return;
      }
      rows.push({
        label: `${labelOf(address)} ${relation} ${rhsCell === undefined ? String(constant) : labelOf(rhsCell)}`,
        lhs: address,
        ...(rhsCell === undefined ? {} : { rhsCell }),
        rhs: constant,
        op: relation,
      });
    });
  }

  const probe = new WorkbookProbe(workbook);
  const start = variables.map((address) => storedNumber(address));
  const outputs = (x: readonly number[]): Calculation => probe.set(variables, x);
  const objectiveAt = (x: readonly number[]): number => probe.read(outputs(x), objective);
  const lhsAt = (row: Row, x: readonly number[]): number => {
    const calculation = outputs(x);
    return probe.read(calculation, row.lhs) - (row.rhsCell === undefined ? 0 : probe.read(calculation, row.rhsCell));
  };

  const boundsSatisfied = (x: readonly number[]): boolean => {
    for (let i = 0; i < n; i += 1) {
      const value = x[i]!;
      if (!Number.isFinite(value)) return false;
      const lo = lower[i]!;
      const hi = upper[i]!;
      const tol = 1e-6 * Math.max(1, Number.isFinite(lo) ? Math.abs(lo) : 0, Number.isFinite(hi) ? Math.abs(hi) : 0, Math.abs(value));
      if (Number.isFinite(lo) && value < lo - tol) return false;
      if (Number.isFinite(hi) && value > hi + tol) return false;
      if (integer[i] === true && Math.abs(value - Math.round(value)) > 1e-6) return false;
    }
    return true;
  };

  const finish = (
    initialStatus: SolverStatus,
    method: 'simplex' | 'nonlinear',
    linear: boolean,
    initialMessage: string,
    x: readonly number[],
  ): SolverOutcome => {
    let status = initialStatus;
    let message = initialMessage;
    const hasAnswer = status === 'optimal' || status === 'limit';
    const reports: SolverConstraintReport[] = [];
    let objectiveValue = Number.NaN;
    if (hasAnswer) {
      const calculation = outputs(x);
      objectiveValue = probe.read(calculation, objective);
      for (const row of rows) {
        const actualLhs = probe.read(calculation, row.lhs);
        const actualRhs = row.rhsCell === undefined ? row.rhs : probe.read(calculation, row.rhsCell);
        const finiteSides = Number.isFinite(actualLhs) && Number.isFinite(actualRhs);
        const slack = !finiteSides
          ? Number.NEGATIVE_INFINITY
          : row.op === '<='
            ? actualRhs - actualLhs
            : row.op === '>='
              ? actualLhs - actualRhs
              : -Math.abs(actualLhs - actualRhs);
        const slop = finiteSides ? 1e-6 * Math.max(1, Math.abs(actualRhs), Math.abs(actualLhs)) : 0;
        reports.push({
          label: row.label,
          lhs: actualLhs,
          op: row.op,
          rhs: actualRhs,
          satisfied: finiteSides && slack >= -slop,
          slack: finiteSides && Math.abs(slack) <= slop ? 0 : slack,
        });
      }
      if (status === 'optimal') {
        const goalSatisfied =
          model.goal !== 'value' ||
          (Number.isFinite(objectiveValue) &&
            Math.abs(objectiveValue - model.value!) <= 1e-6 * Math.max(1, Math.abs(model.value!)));
        if (
          !Number.isFinite(objectiveValue) ||
          !boundsSatisfied(x) ||
          !reports.every((entry) => entry.satisfied) ||
          !goalSatisfied
        ) {
          status = 'infeasible';
          message = 'No feasible solution: the candidate does not satisfy the workbook model';
        }
      }
    }
    const applied = options.apply === true && status === 'optimal';
    if (applied) applyValues(workbook, variables, x);
    return {
      status,
      method,
      linear,
      message,
      objective: status === 'optimal' || status === 'limit' ? objectiveValue : Number.NaN,
      variables: variables.map((address, index) => ({
        cell: labelOf(address),
        value: status === 'optimal' || status === 'limit' ? x[index]! : start[index]!,
      })),
      constraints: status === 'optimal' || status === 'limit' ? reports : [],
      calculations: probe.calculations,
      applied,
    };
  };

  const requested = model.method ?? 'auto';
  for (let i = 0; i < n; i += 1) {
    const lo = lower[i]!;
    const hi = upper[i]!;
    const intContradiction =
      integer[i] === true && Number.isFinite(lo) && Number.isFinite(hi) && Math.ceil(lo) > Math.floor(hi);
    if (lo > hi || intContradiction) {
      const method = requested === 'nonlinear' ? 'nonlinear' : 'simplex';
      return finish('infeasible', method, method === 'simplex', 'No feasible solution: variable bounds contradict each other', start);
    }
  }

  const lp = requested === 'nonlinear' ? undefined : measureLinear(n, start, objectiveAt, rows, lhsAt);
  if (requested === 'simplex' && lp === undefined) {
    return finish('unsupported', 'simplex', false, 'The model is not linear: the simplex cannot solve it', start);
  }

  if (lp !== undefined) {
    const constraints: LinearConstraint[] = lp.rows.map((row, index) => ({ a: row.a, op: rows[index]!.op, b: rows[index]!.rhs - row.constant }));
    let c = lp.objective.a;
    let constant = lp.objective.constant;
    let sense: 'max' | 'min' = model.goal === 'max' ? 'max' : 'min';
    if (model.goal === 'value') {
      // Reaching a value is a feasibility problem: an equality row and nothing to optimize.
      constraints.push({ a: lp.objective.a, op: '=', b: model.value! - lp.objective.constant });
      c = new Array<number>(n).fill(0);
      constant = 0;
      sense = 'min';
    }
    const solved = solveLinearProgram({ sense, c, constant, constraints, lower, upper, integer });
    if (solved.status === 'optimal') {
      if (agreesWithLinear(lp, solved.x, objectiveAt, rows, lhsAt)) {
        return finish(
          'optimal',
          'simplex',
          true,
          `Optimal solution found by the simplex (${solved.iterations} pivots${solved.nodes > 1 ? `, ${solved.nodes} nodes` : ''})`,
          solved.x,
        );
      }
      if (requested === 'simplex') {
        return finish('unsupported', 'simplex', false, 'The model is not linear: the simplex cannot solve it', start);
      }
      // The real workbook disagreed with the affine model at the LP solution: fall through to nonlinear.
    } else if (solved.status === 'unbounded') {
      const probeDir = model.goal === 'max' ? 1 : -1;
      const farPoint = lower.map((lo, i) => {
        const dir = lp.objective.a[i]! * probeDir >= 0 ? 1 : -1;
        return Math.min(upper[i]!, Math.max(lo, dir * 100));
      });
      if (agreesWithLinear(lp, farPoint, objectiveAt, rows, lhsAt)) {
        return finish('unbounded', 'simplex', true, 'The objective is unbounded: add a constraint', start);
      }
      if (requested === 'simplex') {
        return finish('unsupported', 'simplex', false, 'The model is not linear: the simplex cannot solve it', start);
      }
      // The model changed slope away from the origin: fall through to nonlinear.
    } else {
      const failures = {
        infeasible: ['infeasible', 'No feasible solution: the constraints contradict each other'],
        'iteration-limit': ['limit', 'The simplex stopped at its iteration limit'],
      } as const;
      const [status, message] = failures[solved.status as keyof typeof failures];
      const candidate = solved.status === 'iteration-limit' && solved.x.length === n ? solved.x : start;
      return finish(status, 'simplex', true, message, candidate);
    }
  }

  if (integer.some(Boolean)) {
    return finish('unsupported', 'nonlinear', false, 'Integer and binary variables are only supported for linear models', start);
  }
  const wanted = model.value ?? 0;
  const solved = solveNonlinear(
    {
      sense: model.goal === 'max' ? 'max' : 'min',
      f: model.goal === 'value' ? (x) => (objectiveAt(x) - wanted) ** 2 : objectiveAt,
      x0: start,
      lower,
      upper,
      constraints: rows.map((row) => ({ g: (x: readonly number[]) => lhsAt(row, x), op: row.op, b: row.rhs })),
    },
    model.maxEvaluations === undefined ? {} : { maxEvaluations: model.maxEvaluations },
  );
  if (model.goal === 'value' && solved.status === 'optimal' && Math.abs(objectiveAt(solved.x) - wanted) > 1e-6 * Math.max(1, Math.abs(wanted))) {
    return finish('infeasible', 'nonlinear', false, 'The value could not be reached from these variables', start);
  }
  if (solved.status === 'optimal') {
    return finish('optimal', 'nonlinear', false, `Local optimum found by the nonlinear search (${solved.evaluations} evaluations)`, solved.x);
  }
  if (solved.status === 'infeasible') {
    return finish('infeasible', 'nonlinear', false, 'No feasible point found: the constraints may contradict each other', start);
  }
  return finish('limit', 'nonlinear', false, 'The nonlinear search stopped at its evaluation limit', solved.x);
}

/** The linear form of the model, when it has one. */
interface LinearForm {
  objective: { a: number[]; constant: number };
  rows: { a: number[]; constant: number }[];
}

function agreesWithLinear(
  lp: LinearForm,
  x: readonly number[],
  objectiveAt: (x: readonly number[]) => number,
  rows: readonly Row[],
  lhsAt: (row: Row, x: readonly number[]) => number,
): boolean {
  const predictedObjective = lp.objective.constant + lp.objective.a.reduce((total, slope, index) => total + slope * x[index]!, 0);
  const actualObjective = objectiveAt(x);
  if (
    !Number.isFinite(actualObjective) ||
    Math.abs(actualObjective - predictedObjective) > 1e-5 * Math.max(1, Math.abs(predictedObjective), Math.abs(actualObjective))
  ) {
    return false;
  }
  for (let index = 0; index < rows.length; index += 1) {
    const predicted = lp.rows[index]!.constant + lp.rows[index]!.a.reduce((total, slope, i) => total + slope * x[i]!, 0);
    const actual = lhsAt(rows[index]!, x);
    if (!Number.isFinite(actual) || Math.abs(actual - predicted) > 1e-5 * Math.max(1, Math.abs(predicted), Math.abs(actual))) {
      return false;
    }
  }
  return true;
}

/**
 * Measures whether the model is linear, and if so reads its coefficients.
 *
 * @param n Number of variables.
 * @param start Starting variable values.
 * @param objectiveAt Objective as a function of the variables.
 * @param rows Constraint rows.
 * @param lhsAt Left side of a row as a function of the variables.
 * @returns The coefficients, or `undefined` when one output is not an affine function of the variables.
 */
function measureLinear(
  n: number,
  start: readonly number[],
  objectiveAt: (x: readonly number[]) => number,
  rows: readonly Row[],
  lhsAt: (row: Row, x: readonly number[]) => number,
): LinearForm | undefined {
  const functions: ((x: readonly number[]) => number)[] = [objectiveAt, ...rows.map((row) => (x: readonly number[]) => lhsAt(row, x))];
  const origin = new Array<number>(n).fill(0);
  const base = functions.map((fn) => fn(origin));
  if (base.some((value) => !Number.isFinite(value))) return undefined;

  const slopes: number[][] = functions.map(() => new Array<number>(n).fill(0));
  for (let index = 0; index < n; index += 1) {
    const unit = origin.slice();
    unit[index] = 1;
    for (const [at, fn] of functions.entries()) {
      const value = fn(unit);
      if (!Number.isFinite(value)) return undefined;
      slopes[at]![index] = value - base[at]!;
    }
  }

  // Test off-axis points plus the starting point: an affine function agrees at all of them.
  const probes: number[][] = [0.37, 1.91, -2.43].map((offset) =>
    origin.map((_, index) => offset * (index + 1) + (index % 2 === 0 ? 0.5 : -0.25)),
  );
  if (start.some((value) => Number.isFinite(value) && value !== 0)) {
    probes.push(start.map((value) => (Number.isFinite(value) ? value : 0)));
  }
  for (const point of probes) {
    for (const [at, fn] of functions.entries()) {
      const expected = base[at]! + slopes[at]!.reduce((total, slope, index) => total + slope * point[index]!, 0);
      const actual = fn(point);
      if (!Number.isFinite(actual) || Math.abs(actual - expected) > 1e-7 * (1 + Math.abs(expected))) return undefined;
    }
  }
  return {
    objective: { a: slopes[0]!, constant: base[0]! },
    rows: rows.map((_, index) => ({ a: slopes[index + 1]!, constant: base[index + 1]! })),
  };
}

// ---------------------------------------------------------------------------
// Solver model persistence (Excel-compatible hidden solver_* defined names)
// and Answer / Sensitivity report sheet generation (Palier 3)
// ---------------------------------------------------------------------------

const SOLVER_REL_TO_CODE: Record<SolverConstraintSpec['op'], string> = {
  '<=': '1',
  '=': '2',
  '>=': '3',
  int: '4',
  bin: '5',
};

const SOLVER_CODE_TO_REL: Record<string, SolverConstraintSpec['op']> = {
  '1': '<=',
  '2': '=',
  '3': '>=',
  '4': 'int',
  '5': 'bin',
};

/**
 * Persists a {@link SolverModel} into sheet-scoped hidden `solver_*` defined
 * names compatible with Excel's Solver add-in convention so it round-trips
 * natively through `.xlsx` files.
 *
 * @param workbook Workbook to update.
 * @param sheetName Worksheet owning the Solver model.
 * @param model Solver configuration to save.
 */
export function saveSolverModelToWorkbook(
  workbook: WorkbookModel,
  sheetName: string,
  model: SolverModel,
): void {
  const sheet = sheetByName(workbook, sheetName);
  if (sheet === undefined) throw new Error(`Unknown sheet "${sheetName}"`);

  // Strip previous solver_* defined names on this worksheet.
  workbook.definedNames = workbook.definedNames.filter(
    (entry) => !(entry.sheetId === sheet.id && entry.name.toLowerCase().startsWith('solver_')),
  );

  const push = (name: string, refersTo: string): void => {
    workbook.definedNames.push({
      name,
      refersTo,
      sheetId: sheet.id,
      hidden: true,
    });
  };

  const goalCode = model.goal === 'max' ? '1' : model.goal === 'min' ? '2' : '3';
  const methodCode = model.method === 'simplex' ? '2' : model.method === 'nonlinear' ? '1' : '0';
  const constraints = model.constraints ?? [];

  push('solver_opt', model.objective.trim());
  push('solver_adj', model.variables.map((v) => v.trim()).filter((v) => v !== '').join(','));
  push('solver_typ', goalCode);
  if (model.goal === 'value' && model.value !== undefined && Number.isFinite(model.value)) {
    push('solver_val', String(model.value));
  }
  push('solver_neg', model.nonNegative === false ? '2' : '1');
  push('solver_eng', methodCode);
  push('solver_num', String(constraints.length));

  constraints.forEach((constraint, idx) => {
    const n = idx + 1;
    push(`solver_lhs${String(n)}`, constraint.cell.trim());
    push(`solver_rel${String(n)}`, SOLVER_REL_TO_CODE[constraint.op]);
    if (constraint.rhs !== undefined && constraint.op !== 'int' && constraint.op !== 'bin') {
      push(`solver_rhs${String(n)}`, String(constraint.rhs).trim());
    }
  });
}

/**
 * Loads a previously persisted {@link SolverModel} from a worksheet's hidden
 * `solver_*` defined names.
 *
 * @param workbook Workbook to inspect.
 * @param sheetName Worksheet owning the Solver model.
 * @returns The loaded Solver model, or `undefined` when none is saved.
 */
export function loadSolverModelFromWorkbook(
  workbook: WorkbookModel,
  sheetName: string,
): SolverModel | undefined {
  const sheet = sheetByName(workbook, sheetName);
  if (sheet === undefined) return undefined;

  const byName = new Map<string, string>();
  for (const entry of workbook.definedNames) {
    if (entry.sheetId !== sheet.id) continue;
    const lower = entry.name.toLowerCase();
    if (!lower.startsWith('solver_')) continue;
    byName.set(lower, entry.refersTo.replace(/^=/, '').trim());
  }

  const objective = byName.get('solver_opt');
  const adj = byName.get('solver_adj');
  if (objective === undefined || objective === '' || adj === undefined || adj === '') return undefined;

  const variables = adj
    .split(',')
    .map((part) => part.trim())
    .filter((part) => part !== '');
  if (variables.length === 0) return undefined;

  const typ = byName.get('solver_typ') ?? '1';
  const goal: SolverModel['goal'] = typ === '2' ? 'min' : typ === '3' ? 'value' : 'max';
  const rawVal = byName.get('solver_val');
  const parsedVal = rawVal !== undefined ? Number(rawVal) : Number.NaN;
  const nonNegative = (byName.get('solver_neg') ?? '1') !== '2';
  const eng = byName.get('solver_eng') ?? '0';
  const method: SolverModel['method'] = eng === '2' ? 'simplex' : eng === '1' ? 'nonlinear' : 'auto';

  const count = Number.parseInt(byName.get('solver_num') ?? '0', 10);
  const constraints: SolverConstraintSpec[] = [];
  if (Number.isFinite(count) && count > 0) {
    for (let n = 1; n <= count; n += 1) {
      const lhs = byName.get(`solver_lhs${String(n)}`);
      const relCode = byName.get(`solver_rel${String(n)}`);
      const op = relCode === undefined ? undefined : SOLVER_CODE_TO_REL[relCode];
      if (lhs === undefined || lhs === '' || op === undefined) continue;
      const rhsRaw = byName.get(`solver_rhs${String(n)}`);
      if (op === 'int' || op === 'bin' || rhsRaw === undefined) {
        constraints.push({ cell: lhs, op });
      } else {
        const rhsNum = Number(rhsRaw);
        constraints.push({ cell: lhs, op, rhs: rhsRaw !== '' && Number.isFinite(rhsNum) ? rhsNum : rhsRaw });
      }
    }
  }

  return {
    objective,
    goal,
    ...(goal === 'value' && Number.isFinite(parsedVal) ? { value: parsedVal } : {}),
    variables,
    ...(constraints.length > 0 ? { constraints } : {}),
    nonNegative,
    method,
    sheet: sheet.name,
  };
}

/** Options of {@link createSolverReportSheet}. */
export interface SolverReportOptions {
  /** Base worksheet name; deduplicated automatically when taken. */
  sheetName?: string;
  /** Locale for section labels (`'fr'` or `'en'`). */
  locale?: 'fr' | 'en';
}

/**
 * Generates a formatted Answer & Sensitivity Report worksheet summarizing a
 * {@link SolverOutcome} (objective, variable values, constraints binding status & slack).
 *
 * @param workbook Workbook receiving the report worksheet.
 * @param model Solver configuration that was solved.
 * @param outcome Result returned by {@link solveWorkbook}.
 * @param options Optional sheet base name and locale.
 * @returns The newly added report worksheet.
 */
export function createSolverReportSheet(
  workbook: WorkbookModel,
  model: SolverModel,
  outcome: SolverOutcome,
  options: SolverReportOptions = {},
): SheetModel {
  const isFr = (options.locale ?? 'fr') === 'fr';
  const baseName = (options.sheetName ?? (isFr ? 'Rapport Solveur' : 'Solver Report')).slice(0, 26);
  const existing = new Set(workbook.sheets.map((s) => s.name.toLowerCase()));
  let finalName = baseName;
  let suffix = 2;
  while (existing.has(finalName.toLowerCase())) {
    finalName = `${baseName} ${String(suffix)}`;
    suffix += 1;
  }

  const sheet = addSheet(workbook, finalName);
  const putRow = (rowIndex: number, values: readonly (string | number)[], bold = false, fillColor?: string): void => {
    values.forEach((val, colIndex) => {
      setCellValue(sheet, toCellKey({ row: rowIndex, col: colIndex }), val);
    });
    if (bold || fillColor !== undefined) {
      const range = parseRange(
        `${toCellKey({ row: rowIndex, col: 0 })}:${toCellKey({ row: rowIndex, col: Math.max(0, values.length - 1) })}`,
      );
      if (range !== undefined) {
        applyStyleToRange(workbook, sheet, range, {
          ...(bold ? { font: { bold: true } } : {}),
          ...(fillColor === undefined ? {} : { fill: { pattern: 'solid', fgColor: fillColor } }),
        });
      }
    }
  };

  let row = 0;
  putRow(row, [isFr ? 'Rapport de reponse et sensibilite - Solveur CellForge' : 'CellForge Solver Answer & Sensitivity Report'], true, 'FFE2E8F0');
  row += 2;

  putRow(row, [isFr ? 'Parametre' : 'Parameter', isFr ? 'Valeur' : 'Value'], true, 'FFF1F5F9');
  row += 1;
  putRow(row, [isFr ? 'Statut' : 'Status', outcome.status]);
  row += 1;
  putRow(row, [isFr ? 'Methode' : 'Method', outcome.method]);
  row += 1;
  putRow(row, [isFr ? 'Modele lineaire' : 'Linear model', outcome.linear ? (isFr ? 'Oui' : 'Yes') : (isFr ? 'Non' : 'No')]);
  row += 1;
  putRow(row, [isFr ? 'Recalculs' : 'Calculations', outcome.calculations]);
  row += 1;
  putRow(row, [isFr ? 'Diagnostic' : 'Message', outcome.message]);
  row += 2;

  putRow(row, [isFr ? 'Cellule objectif' : 'Objective Cell', isFr ? 'But' : 'Goal', isFr ? 'Valeur finale' : 'Final Value'], true, 'FFF1F5F9');
  row += 1;
  putRow(row, [model.objective, model.goal, Number.isFinite(outcome.objective) ? outcome.objective : 'N/A']);
  row += 2;

  putRow(row, [isFr ? 'Cellule variable' : 'Variable Cell', isFr ? 'Valeur finale' : 'Final Value'], true, 'FFF1F5F9');
  row += 1;
  for (const variable of outcome.variables) {
    putRow(row, [variable.cell, variable.value]);
    row += 1;
  }
  row += 1;

  putRow(
    row,
    [
      isFr ? 'Contrainte' : 'Constraint',
      isFr ? 'Valeur' : 'Cell Value',
      isFr ? 'Operateur' : 'Relation',
      isFr ? 'Borne' : 'Limit',
      isFr ? 'Etat' : 'Status',
      isFr ? 'Marge (Slack)' : 'Slack',
    ],
    true,
    'FFF1F5F9',
  );
  row += 1;
  for (const constraint of outcome.constraints) {
    const binding = constraint.satisfied && Math.abs(constraint.slack) <= 1e-6;
    const statusText = !constraint.satisfied
      ? isFr
        ? 'Violee'
        : 'Violated'
      : binding
        ? isFr
          ? 'Liee (Binding)'
          : 'Binding'
        : isFr
          ? 'Non liee'
          : 'Not Binding';
    putRow(row, [constraint.label, constraint.lhs, constraint.op, constraint.rhs, statusText, constraint.slack]);
    row += 1;
  }

  sheet.colWidths.set(0, 26);
  sheet.colWidths.set(1, 18);
  sheet.colWidths.set(2, 14);
  sheet.colWidths.set(3, 14);
  sheet.colWidths.set(4, 18);
  sheet.colWidths.set(5, 16);
  return sheet;
}
