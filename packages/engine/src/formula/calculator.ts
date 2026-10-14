/**
 * Calculates the formulas of a workbook model, spills included.
 *
 * A formula that yields an array fills the cells below and to the right of its
 * own — its spill range — as Excel's dynamic arrays do. The cell holding the
 * formula is the anchor. The spill is refused with `#SPILL!`, and only the anchor
 * shows it, when a cell in the way holds a constant or a formula of its own, when
 * another spill got there first, or when it would run off the sheet.
 *
 * Cells are calculated on demand, so a reference to a cell calculates it first and a
 * cycle is caught and reported as `#CALC!`. Reading a cell inside a spill needs the
 * anchor, which the model names from a previous calculation (`D` and the range in
 * `F`); a spill that is new has no such trace, so a reference that read a cell as
 * blank and was then found to be inside one makes the calculation run again with
 * that spill known.
 */

import {
  MAX_COLUMN_INDEX,
  MAX_ROW_INDEX,
  forEachCellInRange,
  formatRangeA1,
  parseCellKey,
  parseRange,
  toCellKey,
  type CellKey,
  type CellModel,
  type CellRef,
  type SheetModel,
  type WorkbookModel,
} from '@cellforge/model';

import type { ComputedCell } from '../ports.js';
import { evaluate, type EvalContext, type Host } from './evaluate.js';
import { FormulaSyntaxError, parseFormula, type Node } from './parser.js';
import {
  arrayOf,
  error,
  formatNumber,
  isArray,
  isError,
  isLambda,
  toRows,
  type Item,
  type Value,
} from './values.js';

/** A formula that could not be calculated, and why. */
export interface CalculationFailure {
  sheetId: string;
  key: CellKey;
  reason: string;
}

/** The outcome of calculating a workbook. The model is not touched: see {@link applyCalculation}. */
export interface Calculation {
  /** Every formula cell and every cell a spill filled, by worksheet and cell. */
  readonly cells: Map<string, Map<CellKey, ComputedCell>>;
  /** Formulas that do not parse. Their cells show `#NAME?`. */
  readonly failures: CalculationFailure[];
  /** Cells an earlier spill held that none reaches any more, by worksheet. */
  readonly released: Map<string, Set<CellKey>>;
}

interface Claim {
  readonly sheetId: string;
  readonly anchor: CellKey;
  readonly origin: CellRef;
  readonly rows: Item[][];
  /** `true` for a dynamic array, `false` for a legacy array formula over a fixed range. */
  readonly dynamic: boolean;
}

const MAX_PASSES = 6;

/** A cell's identity across worksheets. */
function idOf(sheetId: string, key: CellKey): string {
  return `${sheetId}\u0000${key}`;
}

function splitId(id: string): { sheetId: string; key: CellKey } {
  const at = id.indexOf('\u0000');
  return { sheetId: id.slice(0, at), key: id.slice(at + 1) };
}

/** The item a stored cell holds. */
function constantOf(cell: CellModel): Item {
  if (cell.t === 'z' || cell.v === undefined) return null;
  if (cell.t === 'e') return typeof cell.v === 'string' ? error(cell.v as never) : null;
  return cell.v;
}

/**
 * Describes an item as the cell it would be.
 *
 * @param sheetId Worksheet of the cell.
 * @param key Cell key.
 * @param item Item to describe.
 * @returns The computed cell; a blank result is `0`, as when a formula points at an empty cell.
 */
function describeItem(sheetId: string, key: CellKey, item: Item): ComputedCell {
  if (isError(item)) return { sheetId, key, type: 'e', value: item.code, display: item.code };
  if (item === null) return { sheetId, key, type: 'n', value: 0, display: '0' };
  if (typeof item === 'number') return { sheetId, key, type: 'n', value: item, display: formatNumber(item) };
  if (typeof item === 'boolean') return { sheetId, key, type: 'b', value: item, display: item ? 'TRUE' : 'FALSE' };
  return { sheetId, key, type: 's', value: item, display: item };
}

class Pass {
  readonly #calculator: WorkbookCalculator;
  readonly #hints: Map<string, string>;
  readonly #values = new Map<string, Item>();
  readonly #running = new Set<string>();
  readonly claims = new Map<string, Claim>();
  readonly owners = new Map<string, string>();
  readonly readBlank = new Set<string>();
  readonly failures: CalculationFailure[] = [];
  /** Formulas that produced an array and found no room for it. */
  readonly blocked = new Set<string>();
  readonly #trees = new Map<string, Node | FormulaSyntaxError>();

  constructor(calculator: WorkbookCalculator, hints: Map<string, string>) {
    this.#calculator = calculator;
    this.#hints = hints;
  }

  get host(): Host {
    return {
      sheetId: (name) => this.#calculator.sheetByName(name)?.id,
      range: (sheetId, from, to) => this.#range(sheetId, from, to),
      spill: (sheetId, anchor) => this.#spillOf(sheetId, anchor),
    };
  }

  context(sheetId: string): EvalContext {
    return { host: this.host, sheetId, scope: new Map(), state: { depth: 0 } };
  }

  /** Parses a formula once, however many cells use it. */
  parse(formula: string): Node | FormulaSyntaxError {
    let tree = this.#trees.get(formula);
    if (tree === undefined) {
      try {
        tree = parseFormula(formula);
      } catch (caught) {
        if (!(caught instanceof FormulaSyntaxError)) throw caught;
        tree = caught;
      }
      this.#trees.set(formula, tree);
    }
    return tree;
  }

  #range(sheetId: string, from: CellRef, to: CellRef): Value {
    if (from.row === to.row && from.col === to.col) return this.#item(sheetId, from);
    const rows: Item[][] = [];
    for (let row = from.row; row <= to.row; row += 1) {
      const line: Item[] = [];
      for (let col = from.col; col <= to.col; col += 1) line.push(this.#item(sheetId, { row, col }));
      rows.push(line);
    }
    return { kind: 'array', rows };
  }

  #spillOf(sheetId: string, anchor: CellRef): Value {
    const key = toCellKey(anchor);
    const sheet = this.#calculator.sheetById(sheetId);
    if (sheet?.cells.get(key)?.f === undefined) return error('#REF!');
    this.settle(idOf(sheetId, key));
    const claim = this.claims.get(idOf(sheetId, key));
    if (claim === undefined) return error('#REF!');
    return arrayOf(claim.rows.map((row) => [...row]));
  }

  #fromClaim(id: string, claimId: string): Item {
    const claim = this.claims.get(claimId);
    const at = parseCellKey(splitId(id).key);
    if (claim === undefined || at === undefined) return null;
    return claim.rows[at.row - claim.origin.row]?.[at.col - claim.origin.col] ?? null;
  }

  #item(sheetId: string, ref: CellRef): Item {
    const sheet = this.#calculator.sheetById(sheetId);
    if (sheet === undefined) return error('#REF!');
    const key = toCellKey(ref);
    const id = idOf(sheetId, key);

    const owner = this.owners.get(id);
    if (owner !== undefined) return this.#fromClaim(id, owner);

    // The model remembers which anchor filled this cell last time: it has to run first.
    const hinted = this.#hints.get(id);
    if (hinted !== undefined && hinted !== id) {
      // The anchor is being calculated, and is asking for what it would fill: a cycle.
      if (this.#running.has(hinted)) return error('#CALC!');
      this.settle(hinted);
      const found = this.owners.get(id);
      return found === undefined ? null : this.#fromClaim(id, found);
    }

    const cell = sheet.cells.get(key);
    if (cell === undefined || cell.t === 'z') {
      this.readBlank.add(id);
      return null;
    }
    if (cell.f !== undefined) return this.settle(id);
    return constantOf(cell);
  }

  /** Calculates the formula in a cell, once, and gives its value (the first cell of an array). */
  settle(id: string): Item {
    const known = this.#values.get(id);
    if (known !== undefined) return known;
    if (this.#running.has(id)) return error('#CALC!');
    const { sheetId, key } = splitId(id);
    const sheet = this.#calculator.sheetById(sheetId);
    const cell = sheet?.cells.get(key);
    if (sheet === undefined || cell === undefined || cell.f === undefined) return null;

    this.#running.add(id);
    try {
      const tree = this.parse(cell.f);
      if (tree instanceof FormulaSyntaxError) {
        this.failures.push({ sheetId, key, reason: tree.message });
        return this.#store(id, error('#NAME?'));
      }
      return this.#place(id, sheet, key, cell, evaluate(tree, this.context(sheetId)));
    } finally {
      this.#running.delete(id);
    }
  }

  #store(id: string, item: Item): Item {
    this.#values.set(id, item);
    return item;
  }

  #place(id: string, sheet: SheetModel, key: CellKey, cell: CellModel, value: Value): Item {
    if (isLambda(value)) return this.#store(id, error('#CALC!'));
    if (!isArray(value) || (value.rows.length === 1 && value.rows[0]?.length === 1)) {
      return this.#store(id, isArray(value) ? (value.rows[0]?.[0] ?? null) : value);
    }

    const origin = parseCellKey(key);
    if (origin === undefined) return this.#store(id, error('#REF!'));

    // A legacy array formula fills the range it was entered over, no more and no less.
    const fixed = cell.F !== undefined && cell.D !== true ? parseRange(cell.F) : undefined;
    if (fixed !== undefined) {
      const height = fixed.end.row - fixed.start.row + 1;
      const width = fixed.end.col - fixed.start.col + 1;
      const rows = Array.from({ length: height }, (_, r) =>
        Array.from({ length: width }, (_, c) => value.rows[r]?.[c] ?? error('#N/A')),
      );
      return this.#claim(id, sheet.id, key, { row: fixed.start.row, col: fixed.start.col }, rows, false);
    }

    const height = value.rows.length;
    const width = value.rows[0]?.length ?? 0;
    const last = { row: origin.row + height - 1, col: origin.col + width - 1 };
    if (last.row > MAX_ROW_INDEX || last.col > MAX_COLUMN_INDEX || this.#blocked(sheet, id, origin, last)) {
      this.blocked.add(id);
      return this.#store(id, error('#SPILL!'));
    }
    return this.#claim(id, sheet.id, key, origin, value.rows, true);
  }

  /** Whether something other than an earlier spill lies in the way of a new one. */
  #blocked(sheet: SheetModel, anchorId: string, from: CellRef, to: CellRef): boolean {
    let blocked = false;
    forEachCellInRange({ start: from, end: to }, (ref) => {
      const key = toCellKey(ref);
      const id = idOf(sheet.id, key);
      if (id === anchorId) return;
      const owner = this.owners.get(id);
      const existing = sheet.cells.get(key);
      const constant = existing !== undefined && existing.t !== 'z' && existing.v !== undefined && !this.#hints.has(id);
      if ((owner !== undefined && owner !== anchorId) || existing?.f !== undefined || constant) {
        blocked = true;
        return false;
      }
      return undefined;
    });
    return blocked;
  }

  #claim(id: string, sheetId: string, key: CellKey, origin: CellRef, rows: Item[][], dynamic: boolean): Item {
    this.claims.set(id, { sheetId, anchor: key, origin, rows, dynamic });
    const height = rows.length;
    const width = rows[0]?.length ?? 0;
    for (let r = 0; r < height; r += 1) {
      for (let c = 0; c < width; c += 1) {
        const spilled = idOf(sheetId, toCellKey({ row: origin.row + r, col: origin.col + c }));
        if (spilled !== id) this.owners.set(spilled, id);
      }
    }
    // For a fixed range the anchor is its first cell, which `rows` starts with.
    const anchor = parseCellKey(key);
    const first = anchor === undefined ? undefined : rows[anchor.row - origin.row]?.[anchor.col - origin.col];
    return this.#store(id, first ?? null);
  }
}

/** Calculates the formulas of one workbook. */
export class WorkbookCalculator {
  readonly #workbook: WorkbookModel;
  readonly #byId = new Map<string, SheetModel>();
  readonly #byName = new Map<string, SheetModel>();

  /**
   * @param workbook Workbook to calculate; it is read, never written.
   */
  constructor(workbook: WorkbookModel) {
    this.#workbook = workbook;
    for (const sheet of workbook.sheets) {
      this.#byId.set(sheet.id, sheet);
      this.#byName.set(sheet.name.toLocaleLowerCase(), sheet);
    }
  }

  /**
   * @param id Worksheet identifier.
   * @returns The worksheet, if there is one.
   */
  sheetById(id: string): SheetModel | undefined {
    return this.#byId.get(id);
  }

  /**
   * @param name Worksheet name, without regard to case.
   * @returns The worksheet, if there is one.
   */
  sheetByName(name: string): SheetModel | undefined {
    return this.#byName.get(name.toLocaleLowerCase());
  }

  /** Which anchor filled which cell last time, as the model records it. */
  #remembered(): Map<string, string> {
    const hints = new Map<string, string>();
    for (const sheet of this.#workbook.sheets) {
      for (const [key, cell] of sheet.cells) {
        if (cell.f === undefined || cell.F === undefined) continue;
        const range = parseRange(cell.F);
        if (range === undefined) continue;
        const anchor = idOf(sheet.id, key);
        forEachCellInRange(range, (ref) => {
          const spilled = idOf(sheet.id, toCellKey(ref));
          // A cell with a formula of its own is nobody's spill.
          if (spilled !== anchor && sheet.cells.get(toCellKey(ref))?.f === undefined) hints.set(spilled, anchor);
        });
      }
    }
    return hints;
  }

  /** Every formula cell, in reading order, which is also the order spills claim their room. */
  #formulaCells(): string[] {
    const ids: string[] = [];
    for (const sheet of this.#workbook.sheets) {
      const keys: { key: CellKey; row: number; col: number }[] = [];
      for (const [key, cell] of sheet.cells) {
        if (cell.f === undefined) continue;
        const at = parseCellKey(key);
        if (at !== undefined) keys.push({ key, row: at.row, col: at.col });
      }
      keys.sort((a, b) => a.row - b.row || a.col - b.col);
      ids.push(...keys.map(({ key }) => idOf(sheet.id, key)));
    }
    return ids;
  }

  #run(): { pass: Pass; remembered: Map<string, string> } {
    const remembered = this.#remembered();
    let hints = new Map(remembered);
    let pass = new Pass(this, hints);
    for (let attempt = 1; ; attempt += 1) {
      pass = new Pass(this, hints);
      for (const id of this.#formulaCells()) pass.settle(id);
      // A spill that read as blank before it was known: run again knowing it.
      const late = [...pass.owners].filter(([cell]) => pass.readBlank.has(cell) && !hints.has(cell));
      if (late.length === 0 || attempt >= MAX_PASSES) break;
      hints = new Map(hints);
      for (const [cell, anchor] of late) hints.set(cell, anchor);
    }
    return { pass, remembered };
  }

  /**
   * Calculates every formula of the workbook.
   *
   * @returns The computed cells, the formulas that do not parse, and the cells
   *   an earlier spill no longer reaches.
   */
  calculate(): Calculation {
    const { pass, remembered } = this.#run();
    const cells = new Map<string, Map<CellKey, ComputedCell>>();
    const into = (sheetId: string): Map<CellKey, ComputedCell> => {
      let map = cells.get(sheetId);
      if (map === undefined) {
        map = new Map();
        cells.set(sheetId, map);
      }
      return map;
    };

    for (const id of this.#formulaCells()) {
      const { sheetId, key } = splitId(id);
      const cell = this.#byId.get(sheetId)?.cells.get(key);
      const computed = describeItem(sheetId, key, pass.settle(id));
      if (cell?.f !== undefined) computed.formula = cell.f;
      const claim = pass.claims.get(id);
      // A formula that gave an array and found no room is still a dynamic one: it is
      // recorded with its own cell as range, as Excel writes it.
      if (pass.blocked.has(id)) computed.spill = key;
      if (claim?.dynamic === true) {
        const rows = claim.rows.length;
        const cols = claim.rows[0]?.length ?? 0;
        computed.spill = formatRangeA1({
          start: claim.origin,
          end: { row: claim.origin.row + rows - 1, col: claim.origin.col + cols - 1 },
        });
      }
      into(sheetId).set(key, computed);
    }

    for (const [id, claim] of pass.claims) {
      for (let r = 0; r < claim.rows.length; r += 1) {
        for (let c = 0; c < (claim.rows[r]?.length ?? 0); c += 1) {
          const key = toCellKey({ row: claim.origin.row + r, col: claim.origin.col + c });
          if (idOf(claim.sheetId, key) === id) continue;
          const spilled = describeItem(claim.sheetId, key, claim.rows[r]?.[c] ?? null);
          spilled.spilledFrom = claim.anchor;
          into(claim.sheetId).set(key, spilled);
        }
      }
    }

    const released = new Map<string, Set<CellKey>>();
    for (const cell of remembered.keys()) {
      if (pass.owners.has(cell)) continue;
      const { sheetId, key } = splitId(cell);
      let set = released.get(sheetId);
      if (set === undefined) {
        set = new Set();
        released.set(sheetId, set);
      }
      set.add(key);
    }
    return { cells, failures: pass.failures, released };
  }

  /**
   * Evaluates a formula against the workbook without storing it.
   *
   * @param sheetId Worksheet the formula is typed on.
   * @param formula Formula text, with or without `=`.
   * @param at Cell it is typed into; defaults to `A1`.
   * @returns The value as the cell it would be. An array reports its first cell and
   *   the range it would spill into, without checking what is in the way.
   * @throws FormulaSyntaxError when the formula does not parse.
   * @throws Error when the worksheet does not exist.
   */
  evaluate(sheetId: string, formula: string, at: CellRef = { row: 0, col: 0 }): ComputedCell {
    if (!this.#byId.has(sheetId)) throw new Error(`Unknown worksheet: ${sheetId}`);
    const tree = parseFormula(formula);
    const { pass } = this.#run();
    const value = evaluate(tree, pass.context(sheetId));
    const key = toCellKey(at);
    const rows = isLambda(value) ? [[error('#CALC!') as Item]] : toRows(value);
    const computed = describeItem(sheetId, key, rows[0]?.[0] ?? null);
    computed.formula = formula.startsWith('=') ? formula.slice(1) : formula;
    const height = rows.length;
    const width = rows[0]?.length ?? 0;
    if (height * width > 1) {
      computed.spill = formatRangeA1({ start: at, end: { row: at.row + height - 1, col: at.col + width - 1 } });
    }
    return computed;
  }
}

/**
 * Calculates a workbook.
 *
 * @param workbook Workbook to calculate; it is not modified.
 * @returns The calculation.
 */
export function calculateWorkbook(workbook: WorkbookModel): Calculation {
  return new WorkbookCalculator(workbook).calculate();
}

/** Empties a cell a spill left behind, keeping the format it was given. */
function clearValue(sheet: SheetModel, key: CellKey, cell: CellModel): void {
  const style = cell.s === 0 ? undefined : cell.s;
  if (style === undefined && cell.z === undefined) sheet.cells.delete(key);
  else sheet.cells.set(key, { t: 'z', ...(style === undefined ? {} : { s: style }), ...(cell.z === undefined ? {} : { z: cell.z }) });
}

/**
 * Writes a calculation into the model.
 *
 * A formula cell takes its value; the anchor of a dynamic array is marked `D` with
 * the spill range in `F`, which is what a file records; each cell the spill filled
 * holds its value, as Excel stores them; a cell an earlier spill held and nothing
 * reaches now is emptied. A dynamic formula whose result is a single value, or a
 * `#SPILL!`, keeps `D` and takes its own cell as its range.
 *
 * A cell that held a constant where an earlier spill had been is *not* told apart
 * from the spill's stale value; edit the cell in the grid, which does tell them
 * apart, rather than the model underneath.
 *
 * @param workbook Workbook to update.
 * @param calculation Result of {@link calculateWorkbook}.
 */
export function applyCalculation(workbook: WorkbookModel, calculation: Calculation): void {
  for (const sheet of workbook.sheets) {
    for (const key of calculation.released.get(sheet.id) ?? []) {
      const cell = sheet.cells.get(key);
      if (cell !== undefined && cell.f === undefined) clearValue(sheet, key, cell);
    }

    for (const [key, computed] of calculation.cells.get(sheet.id) ?? []) {
      const cell = sheet.cells.get(key);
      const type = cell?.t === 'd' && computed.type === 'n' ? 'd' : computed.type;

      if (computed.spilledFrom !== undefined) {
        const next: CellModel = { t: type };
        if (computed.value !== undefined) next.v = computed.value;
        if (cell?.s !== undefined && cell.s !== 0) next.s = cell.s;
        if (cell?.z !== undefined) next.z = cell.z;
        sheet.cells.set(key, next);
        continue;
      }
      if (cell === undefined) continue;

      const next: CellModel = { ...cell, t: type };
      if (computed.value === undefined) delete next.v;
      else next.v = computed.value;
      if (computed.spill !== undefined) {
        next.F = computed.spill;
        next.D = true;
      } else if (cell.D === true) {
        next.F = key;
      }
      sheet.cells.set(key, next);
    }
  }
}
