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
  expandStructuredReferences,
  forEachCellInRange,
  formatRangeA1,
  parseCellKey,
  parseRange,
  toCellKey,
  type CellKey,
  type CellModel,
  type CellRef,
  type DefinedNameModel,
  type SheetModel,
  type WorkbookModel,
} from '@cellforge/model';

import type { ComputedCell } from '../ports.js';
import { evaluate, type EvalContext, type Host } from './evaluate.js';
import { FormulaSyntaxError, parseFormula, type Node } from './parser.js';
import {
  MAX_ARRAY_CELLS,
  arrayOf,
  error,
  formatNumber,
  isArray,
  isError,
  isLambda,
  isMultiCellArray,
  itemAt,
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
const DIRECT_DEP_THRESHOLD = 64;
const RUN_INTERNAL = Symbol('WorkbookCalculator.run');
const EMPTY_RELEASED: Map<string, Set<CellKey>> = new Map();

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
  readonly #confirmedHints: Map<string, string>;
  readonly #remembered: Map<string, string>;
  readonly #values = new Map<string, Item>();
  readonly #running = new Set<string>();
  readonly #resolvingNames = new Set<string>();
  readonly #dynamicResults = new Set<string>();
  readonly claims = new Map<string, Claim>();
  readonly owners = new Map<string, string>();
  readonly readBlank = new Set<string>();
  readonly failures: CalculationFailure[] = [];
  /** Formulas that produced an array and found no room for it. */
  readonly blocked = new Set<string>();
  readonly #trees = new Map<string, Node | FormulaSyntaxError>();

  constructor(
    calculator: WorkbookCalculator,
    hints: Map<string, string>,
    confirmedHints: Map<string, string>,
    remembered: Map<string, string>,
  ) {
    this.#calculator = calculator;
    this.#hints = hints;
    this.#confirmedHints = confirmedHints;
    this.#remembered = remembered;
  }

  get values(): ReadonlyMap<string, Item> {
    return this.#values;
  }

  get host(): Host {
    return {
      sheetId: (name) => this.#calculator.sheetByName(name)?.id,
      range: (sheetId, from, to) => this.#range(sheetId, from, to),
      spill: (sheetId, anchor) => this.#spillOf(sheetId, anchor),
      resolveName: (sheetId, name, at) => this.#resolveName(sheetId, name, at),
      sheetRange: (startName, endName) => this.#calculator.sheetRangeIds(startName, endName),
      usedBounds: (sheetId) => this.#calculator.usedBounds(sheetId),
      cellFormula: (sheetId, ref) => this.#calculator.cellFormula(sheetId, ref),
    };
  }

  context(sheetId: string, at?: CellRef): EvalContext {
    return {
      host: this.host,
      sheetId,
      ...(at === undefined ? {} : { at }),
      scope: new Map(),
      state: { depth: 0, steps: 0 },
    };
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

  #resolveName(sheetId: string, upperName: string, at?: CellRef): Value | undefined {
    const def = this.#calculator.definedName(sheetId, upperName);
    if (def === undefined) return undefined;
    const key = `${def.sheetId ?? ''}\u0000${upperName}`;
    if (this.#resolvingNames.has(key)) return error('#CALC!');
    const evalSheetId = def.sheetId ?? sheetId;
    const evalSheet = this.#calculator.sheetById(evalSheetId);
    const expanded = this.#calculator.expandFormula(def.refersTo, evalSheet, at);
    const tree = this.parse(expanded);
    if (tree instanceof FormulaSyntaxError) return error('#NAME?');
    this.#resolvingNames.add(key);
    try {
      return evaluate(tree, this.context(evalSheetId, at));
    } finally {
      this.#resolvingNames.delete(key);
    }
  }

  #range(sheetId: string, from: CellRef, to: CellRef): Value {
    if (from.row === to.row && from.col === to.col) {
      return { kind: 'array', rows: [[this.#item(sheetId, from)]], singleRef: true };
    }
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
    const cell = sheet?.cells.get(key);
    if (cell?.f === undefined) return error('#REF!');
    const id = idOf(sheetId, key);
    const settled = this.settle(id);
    const claim = this.claims.get(id);
    if (claim !== undefined) return arrayOf(claim.rows.map((row) => [...row]));
    if (isError(settled)) return settled;
    if (this.#dynamicResults.has(id) || cell.D === true || cell.F !== undefined) {
      return arrayOf([[settled]]);
    }
    return error('#REF!');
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

    // The model or an earlier pass remembers which anchor filled this cell: it has to run first.
    const hinted = this.#hints.get(id);
    if (hinted !== undefined && hinted !== id) {
      if (this.#running.has(hinted)) {
        // A confirmed spill in the current calculation is a genuine cycle; a stale remembered
        // hint whose formula may no longer spill is read as blank first and rechecked if it does.
        if (this.#confirmedHints.get(id) === hinted) return error('#CALC!');
        this.readBlank.add(id);
        return null;
      }
      this.settle(hinted);
      const found = this.owners.get(id);
      if (found !== undefined) return this.#fromClaim(id, found);
      this.readBlank.add(id);
      return null;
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
      const at = parseCellKey(key);
      const expanded = this.#calculator.expandFormula(cell.f, sheet, at);
      const tree = this.parse(expanded);
      if (tree instanceof FormulaSyntaxError) {
        this.failures.push({ sheetId, key, reason: tree.message });
        return this.#store(id, error('#NAME?'));
      }
      return this.#place(id, sheet, key, cell, evaluate(tree, this.context(sheetId, at)));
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
    if (isArray(value) && value.singleRef !== true) this.#dynamicResults.add(id);

    // A legacy array formula fills the range it was entered over, broadcasting scalars/vectors and padding with `#N/A`.
    const fixed = cell.F !== undefined && cell.D !== true ? parseRange(cell.F) : undefined;
    if (fixed !== undefined) {
      const height = fixed.end.row - fixed.start.row + 1;
      const width = fixed.end.col - fixed.start.col + 1;
      if (height * width > MAX_ARRAY_CELLS) return this.#store(id, error('#NUM!'));
      if (height * width === 1) {
        return this.#store(id, isArray(value) ? (value.rows[0]?.[0] ?? null) : value);
      }
      const source = toRows(value);
      const rows = Array.from({ length: height }, (_, r) =>
        Array.from({ length: width }, (_, c) => itemAt(source, r, c) ?? error('#N/A')),
      );
      return this.#claim(id, sheet.id, key, { row: fixed.start.row, col: fixed.start.col }, rows, false);
    }

    if (!isMultiCellArray(value)) {
      return this.#store(id, isArray(value) ? (value.rows[0]?.[0] ?? null) : value);
    }

    const origin = parseCellKey(key);
    if (origin === undefined) return this.#store(id, error('#REF!'));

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
      const constant = existing !== undefined && existing.t !== 'z' && existing.v !== undefined && !this.#remembered.has(id);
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
  readonly #globalNames = new Map<string, DefinedNameModel>();
  readonly #sheetNames = new Map<string, Map<string, DefinedNameModel>>();

  /**
   * @param workbook Workbook to calculate; it is read, never written.
   */
  constructor(workbook: WorkbookModel) {
    this.#workbook = workbook;
    for (const sheet of workbook.sheets) {
      this.#byId.set(sheet.id, sheet);
      this.#byName.set(sheet.name.toLowerCase(), sheet);
    }
    for (const defined of workbook.definedNames) {
      const key = defined.name.toUpperCase();
      if (defined.sheetId === undefined) {
        this.#globalNames.set(key, defined);
      } else {
        let map = this.#sheetNames.get(defined.sheetId);
        if (map === undefined) {
          map = new Map();
          this.#sheetNames.set(defined.sheetId, map);
        }
        map.set(key, defined);
      }
    }
  }

  /**
   * Resolves a defined name in the given worksheet scope (sheet-scoped before workbook-scoped).
   *
   * @param sheetId Current worksheet identifier.
   * @param upperName Upper-cased defined name.
   * @returns The defined name entry, if any.
   */
  definedName(sheetId: string, upperName: string): DefinedNameModel | undefined {
    return this.#sheetNames.get(sheetId)?.get(upperName) ?? this.#globalNames.get(upperName);
  }

  /**
   * Rewrites structured table references (`Table1[Col]`, `[@Col]`) into A1 ranges
   * when brackets are present in the formula.
   *
   * @param formula Formula text, with or without leading `=`.
   * @param sheet Worksheet containing the formula, if known.
   * @param at Cell coordinates for row-relative specifiers (`[@Col]`), if known.
   * @returns Formula with resolvable structured references expanded to A1.
   */
  expandFormula(formula: string, sheet?: SheetModel, at?: CellRef): string {
    if (!formula.includes('[')) return formula;
    return expandStructuredReferences(this.#workbook, formula, {
      ...(sheet === undefined ? {} : { sheet }),
      ...(at === undefined ? {} : { row: at.row, col: at.col }),
    });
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
    return this.#byName.get(name.toLowerCase());
  }

  /** Resolves a contiguous 3D sheet span (`Sheet1:Sheet3`) to worksheet IDs in tab order. */
  sheetRangeIds(startName: string, endName: string): string[] | undefined {
    const startIdx = this.#workbook.sheets.findIndex(
      (s) => s.name.toLowerCase() === startName.toLowerCase(),
    );
    const endIdx = this.#workbook.sheets.findIndex(
      (s) => s.name.toLowerCase() === endName.toLowerCase(),
    );
    if (startIdx < 0 || endIdx < 0) return undefined;
    const lo = Math.min(startIdx, endIdx);
    const hi = Math.max(startIdx, endIdx);
    return this.#workbook.sheets.slice(lo, hi + 1).map((s) => s.id);
  }

  /** Computes the highest populated row/column of a worksheet for clamping `A:A` / `1:1`. */
  usedBounds(sheetId: string): { maxRow: number; maxCol: number } {
    const sheet = this.#byId.get(sheetId);
    if (sheet === undefined || sheet.cells.size === 0) return { maxRow: 0, maxCol: 0 };
    let maxRow = 0;
    let maxCol = 0;
    for (const key of sheet.cells.keys()) {
      const ref = parseCellKey(key);
      if (ref === undefined) continue;
      if (ref.row > maxRow) maxRow = ref.row;
      if (ref.col > maxCol) maxCol = ref.col;
    }
    return { maxRow, maxCol };
  }

  /** Returns the raw formula string stored in `(sheetId, ref)`, when present. */
  cellFormula(sheetId: string, ref: CellRef): string | undefined {
    return this.#byId.get(sheetId)?.cells.get(toCellKey(ref))?.f;
  }

  /** Which anchor filled which cell last time, as the model records it. */
  #remembered(): Map<string, string> {
    const hints = new Map<string, string>();
    for (const sheet of this.#workbook.sheets) {
      for (const [key, cell] of sheet.cells) {
        if (cell.f === undefined || cell.F === undefined) continue;
        const range = parseRange(cell.F);
        if (range === undefined) continue;
        const count = (range.end.row - range.start.row + 1) * (range.end.col - range.start.col + 1);
        if (count > MAX_ARRAY_CELLS) continue;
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

  [RUN_INTERNAL](): { pass: Pass; remembered: Map<string, string>; formulaIds: string[] } {
    const formulaIds = this.#formulaCells();
    const { pass, remembered } = this.#run(formulaIds);
    return { pass, remembered, formulaIds };
  }

  #run(formulaIds: readonly string[] = this.#formulaCells()): { pass: Pass; remembered: Map<string, string> } {
    const remembered = this.#remembered();
    let hints = new Map(remembered);
    let confirmedHints = new Map<string, string>();
    for (let attempt = 1; ; attempt += 1) {
      const pass = new Pass(this, hints, confirmedHints, remembered);
      for (const id of formulaIds) pass.settle(id);
      // A spill that read as blank before its current owner was known: run again knowing it.
      const late = [...pass.owners].filter(
        ([cell, anchor]) => pass.readBlank.has(cell) && confirmedHints.get(cell) !== anchor,
      );
      if (late.length === 0) return { pass, remembered };
      if (attempt >= MAX_PASSES) {
        const reported = new Set<string>();
        for (const [, anchor] of late) {
          if (reported.has(anchor)) continue;
          reported.add(anchor);
          const { sheetId, key } = splitId(anchor);
          pass.failures.push({
            sheetId,
            key,
            reason: `Spill dependencies did not converge within ${MAX_PASSES} passes`,
          });
        }
        return { pass, remembered };
      }
      hints = new Map(hints);
      confirmedHints = new Map(confirmedHints);
      for (const [cell, anchor] of late) {
        hints.set(cell, anchor);
        confirmedHints.set(cell, anchor);
      }
    }
  }

  /**
   * Calculates every formula of the workbook.
   *
   * @returns The computed cells, the formulas that do not parse, and the cells
   *   an earlier spill no longer reaches.
   */
  calculate(): Calculation {
    const { pass, remembered, formulaIds } = this[RUN_INTERNAL]();
    const cells = new Map<string, Map<CellKey, ComputedCell>>();
    const into = (sheetId: string): Map<CellKey, ComputedCell> => {
      let map = cells.get(sheetId);
      if (map === undefined) {
        map = new Map();
        cells.set(sheetId, map);
      }
      return map;
    };

    for (const id of formulaIds) {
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
    const sheet = this.#byId.get(sheetId);
    if (sheet === undefined) throw new Error(`Unknown worksheet: ${sheetId}`);
    const expanded = this.expandFormula(formula, sheet, at);
    const tree = parseFormula(expanded);
    const { pass } = this.#run();
    const value = evaluate(tree, pass.context(sheetId, at));
    const key = toCellKey(at);
    const rows = isLambda(value) ? [[error('#CALC!') as Item]] : toRows(value);
    const formulaText = formula.startsWith('=') ? formula.slice(1) : formula;
    const height = rows.length;
    const width = rows[0]?.length ?? 0;
    if (height * width > 1) {
      const lastRow = at.row + height - 1;
      const lastCol = at.col + width - 1;
      if (lastRow > MAX_ROW_INDEX || lastCol > MAX_COLUMN_INDEX) {
        const spillError = describeItem(sheetId, key, error('#SPILL!'));
        spillError.formula = formulaText;
        spillError.spill = key;
        return spillError;
      }
      const computed = describeItem(sheetId, key, rows[0]?.[0] ?? null);
      computed.formula = formulaText;
      computed.spill = formatRangeA1({ start: at, end: { row: lastRow, col: lastCol } });
      return computed;
    }
    const computed = describeItem(sheetId, key, rows[0]?.[0] ?? null);
    computed.formula = formulaText;
    return computed;
  }
}

/** A single cell whose value changed before an incremental recalculation. */
export interface IncrementalChange {
  readonly sheetId: string;
  readonly key: CellKey;
}

interface RangeDependent {
  readonly from: CellRef;
  readonly to: CellRef;
  readonly formulaId: string;
}

/**
 * Dependency-tracked recalculator over a workbook whose formula graph stays fixed
 * while constant cells change (such as Goal Seek and Solver probes).
 *
 * The first calculation builds the reverse dependency graph and caches parsed ASTs
 * and scalar values. Subsequent {@link recalculate} calls only evaluate the
 * transitive closure of formula cells depending on the changed cells. Workbooks
 * containing dynamic spills or legacy array formulas safely fall back to full
 * recalculation.
 */
export class IncrementalWorkbookCalculator {
  readonly #workbook: WorkbookModel;
  #calculator: WorkbookCalculator | undefined;
  #initialized = false;
  #incrementalCapable = false;
  #formulaIds = new Set<string>();
  #astCache = new Map<string, Node | FormulaSyntaxError>();
  #nameAstCache = new Map<string, Node | FormulaSyntaxError>();
  #cellDependents = new Map<string, Set<string>>();
  #rangeDependents = new Map<string, RangeDependent[]>();
  #cachedValues = new Map<string, Item>();
  #cachedCells = new Map<string, Map<CellKey, ComputedCell>>();
  #cachedFailures: CalculationFailure[] = [];
  #lastEvaluatedFormulas = 0;
  #totalEvaluatedFormulas = 0;
  #lastMode: 'full' | 'incremental' = 'full';

  /**
   * @param workbook Workbook to calculate repeatedly as constant inputs vary.
   */
  constructor(workbook: WorkbookModel) {
    this.#workbook = workbook;
  }

  /** Number of formula cells evaluated by the most recent calculation call. */
  get lastEvaluatedFormulas(): number {
    return this.#lastEvaluatedFormulas;
  }

  /** Total number of formula cell evaluations across the session's lifetime. */
  get totalEvaluatedFormulas(): number {
    return this.#totalEvaluatedFormulas;
  }

  /** Whether the most recent call ran incrementally or via a full pass. */
  get lastMode(): 'full' | 'incremental' {
    return this.#lastMode;
  }

  /** Drops the cached dependency graph and forces a full rebuild on the next call. */
  invalidate(): void {
    this.#initialized = false;
    this.#incrementalCapable = false;
    this.#calculator = undefined;
    this.#formulaIds.clear();
    this.#astCache.clear();
    this.#nameAstCache.clear();
    this.#cellDependents.clear();
    this.#rangeDependents.clear();
    this.#cachedValues.clear();
    this.#cachedCells.clear();
    this.#cachedFailures = [];
  }

  /**
   * Recalculates the workbook after the given constant cells changed.
   *
   * @param changes Cells whose values changed since the previous calculation.
   *   When omitted or before initialization, a full calculation builds the cache.
   * @returns Immutable snapshot of the calculated workbook.
   */
  recalculate(changes?: readonly IncrementalChange[]): Calculation {
    if (!this.#initialized || !this.#incrementalCapable || changes === undefined) {
      return this.#rebuild();
    }
    const calculator = this.#calculator!;
    const dirty = this.#collectDirty(changes);
    if (dirty.size === 0) {
      this.#lastEvaluatedFormulas = 0;
      this.#lastMode = 'incremental';
      return {
        cells: this.#cachedCells,
        failures: this.#cachedFailures,
        released: EMPTY_RELEASED,
      };
    }

    const freshValues = new Map<string, Item>();
    const running = new Set<string>();
    const resolvingNames = new Set<string>();
    let fellBackToSpill = false;

    const readItem = (sheetId: string, ref: CellRef): Item => {
      const sheet = calculator.sheetById(sheetId);
      if (sheet === undefined) return error('#REF!');
      const key = toCellKey(ref);
      const id = idOf(sheetId, key);
      if (dirty.has(id)) return settleDirty(id);
      if (this.#formulaIds.has(id)) return this.#cachedValues.get(id) ?? null;
      const cell = sheet.cells.get(key);
      if (cell === undefined || cell.t === 'z') return null;
      return constantOf(cell);
    };

    const resolveName = (sheetId: string, upperName: string, at?: CellRef): Value | undefined => {
      const def = calculator.definedName(sheetId, upperName);
      if (def === undefined) return undefined;
      const nameKey = `${def.sheetId ?? ''}\u0000${upperName}`;
      if (resolvingNames.has(nameKey)) return error('#CALC!');
      const evalSheetId = def.sheetId ?? sheetId;
      const evalSheet = calculator.sheetById(evalSheetId);
      const expanded = calculator.expandFormula(def.refersTo, evalSheet, at);
      let tree = this.#nameAstCache.get(expanded);
      if (tree === undefined) {
        try {
          tree = parseFormula(expanded);
        } catch (caught) {
          if (!(caught instanceof FormulaSyntaxError)) throw caught;
          tree = caught;
        }
        this.#nameAstCache.set(expanded, tree);
      }
      if (tree instanceof FormulaSyntaxError) return error('#NAME?');
      resolvingNames.add(nameKey);
      try {
        return evaluate(tree, {
          host,
          sheetId: evalSheetId,
          ...(at === undefined ? {} : { at }),
          scope: new Map(),
          state: { depth: 0, steps: 0 },
        });
      } finally {
        resolvingNames.delete(nameKey);
      }
    };

    const host: Host = {
      sheetId: (name) => calculator.sheetByName(name)?.id,
      range: (sheetId, from, to) => {
        if (from.row === to.row && from.col === to.col) {
          return { kind: 'array', rows: [[readItem(sheetId, from)]], singleRef: true };
        }
        const rows: Item[][] = [];
        for (let row = from.row; row <= to.row; row += 1) {
          const line: Item[] = [];
          for (let col = from.col; col <= to.col; col += 1) line.push(readItem(sheetId, { row, col }));
          rows.push(line);
        }
        return { kind: 'array', rows };
      },
      spill: () => {
        fellBackToSpill = true;
        return error('#REF!');
      },
      resolveName,
      sheetRange: (startName, endName) => calculator.sheetRangeIds(startName, endName),
      usedBounds: (sheetId) => calculator.usedBounds(sheetId),
      cellFormula: (sheetId, ref) => calculator.cellFormula(sheetId, ref),
    };

    const settleDirty = (id: string): Item => {
      const known = freshValues.get(id);
      if (known !== undefined) return known;
      if (running.has(id)) return error('#CALC!');
      const { sheetId, key } = splitId(id);
      const tree = this.#astCache.get(id);
      if (tree === undefined) return null;
      if (tree instanceof FormulaSyntaxError) {
        const err = error('#NAME?');
        freshValues.set(id, err);
        return err;
      }
      running.add(id);
      try {
        const at = parseCellKey(key);
        const value = evaluate(tree, {
          host,
          sheetId,
          ...(at === undefined ? {} : { at }),
          scope: new Map(),
          state: { depth: 0, steps: 0 },
        });
        if (isMultiCellArray(value)) {
          fellBackToSpill = true;
          return error('#SPILL!');
        }
        const item: Item = isLambda(value)
          ? error('#CALC!')
          : isArray(value)
            ? (value.rows[0]?.[0] ?? null)
            : value;
        freshValues.set(id, item);
        return item;
      } finally {
        running.delete(id);
      }
    };

    for (const id of dirty) {
      settleDirty(id);
      if (fellBackToSpill) {
        this.#incrementalCapable = false;
        return this.#rebuild();
      }
    }

    const nextCells = new Map(this.#cachedCells);
    const clonedSheets = new Set<string>();
    for (const [id, item] of freshValues) {
      this.#cachedValues.set(id, item);
      const { sheetId, key } = splitId(id);
      let sheetMap = nextCells.get(sheetId);
      if (!clonedSheets.has(sheetId)) {
        sheetMap = new Map(sheetMap);
        nextCells.set(sheetId, sheetMap);
        clonedSheets.add(sheetId);
      }
      const formula = calculator.sheetById(sheetId)?.cells.get(key)?.f;
      const computed = describeItem(sheetId, key, item);
      if (formula !== undefined) computed.formula = formula;
      sheetMap!.set(key, computed);
    }
    this.#cachedCells = nextCells;
    this.#lastEvaluatedFormulas = dirty.size;
    this.#totalEvaluatedFormulas += dirty.size;
    this.#lastMode = 'incremental';
    return {
      cells: this.#cachedCells,
      failures: this.#cachedFailures,
      released: EMPTY_RELEASED,
    };
  }

  #rebuild(): Calculation {
    const calculator = new WorkbookCalculator(this.#workbook);
    const { pass, remembered, formulaIds } = calculator[RUN_INTERNAL]();
    const cells = new Map<string, Map<CellKey, ComputedCell>>();
    const into = (sheetId: string): Map<CellKey, ComputedCell> => {
      let map = cells.get(sheetId);
      if (map === undefined) {
        map = new Map();
        cells.set(sheetId, map);
      }
      return map;
    };

    for (const id of formulaIds) {
      const { sheetId, key } = splitId(id);
      const cell = calculator.sheetById(sheetId)?.cells.get(key);
      const computed = describeItem(sheetId, key, pass.settle(id));
      if (cell?.f !== undefined) computed.formula = cell.f;
      const claim = pass.claims.get(id);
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

    this.#calculator = calculator;
    this.#initialized = true;
    this.#lastEvaluatedFormulas = formulaIds.length;
    this.#totalEvaluatedFormulas += formulaIds.length;
    this.#lastMode = 'full';

    const hasArraysOrSpills =
      pass.claims.size > 0 || pass.blocked.size > 0 || remembered.size > 0 || released.size > 0;
    if (hasArraysOrSpills) {
      this.#incrementalCapable = false;
      return { cells, failures: pass.failures, released };
    }

    this.#formulaIds = new Set(formulaIds);
    this.#astCache.clear();
    this.#nameAstCache.clear();
    this.#cellDependents.clear();
    this.#rangeDependents.clear();
    this.#cachedValues = new Map(pass.values);
    this.#cachedCells = cells;
    this.#cachedFailures = pass.failures;

    let capable = true;
    for (const id of formulaIds) {
      const { sheetId, key } = splitId(id);
      const sheet = calculator.sheetById(sheetId);
      const cell = sheet?.cells.get(key);
      if (sheet === undefined || cell?.f === undefined) continue;
      if (cell.F !== undefined || cell.D === true) {
        capable = false;
        break;
      }
      const at = parseCellKey(key);
      const expanded = calculator.expandFormula(cell.f, sheet, at);
      const tree = pass.parse(expanded);
      this.#astCache.set(id, tree);
      if (tree instanceof FormulaSyntaxError) continue;
      if (!this.#collectNodeDependencies(tree, sheetId, id, calculator, at, new Set(), new Set())) {
        capable = false;
        break;
      }
    }
    this.#incrementalCapable = capable;
    return { cells, failures: pass.failures, released };
  }

  #addDirectDependent(depId: string, formulaId: string): void {
    let set = this.#cellDependents.get(depId);
    if (set === undefined) {
      set = new Set();
      this.#cellDependents.set(depId, set);
    }
    set.add(formulaId);
  }

  #collectNodeDependencies(
    node: Node,
    sheetId: string,
    formulaId: string,
    calculator: WorkbookCalculator,
    at: CellRef | undefined,
    shadowed: ReadonlySet<string>,
    visitedNames: ReadonlySet<string>,
  ): boolean {
    switch (node.t) {
      case 'num':
      case 'str':
      case 'bool':
      case 'err':
        return true;
      case 'ref': {
        if (node.endSheet !== undefined || node.wholeCol === true || node.wholeRow === true) {
          return false;
        }
        const targetSheetId = node.sheet === undefined ? sheetId : calculator.sheetByName(node.sheet)?.id;
        if (targetSheetId === undefined) return true;
        const count = (node.to.row - node.from.row + 1) * (node.to.col - node.from.col + 1);
        if (count <= DIRECT_DEP_THRESHOLD) {
          for (let r = node.from.row; r <= node.to.row; r += 1) {
            for (let c = node.from.col; c <= node.to.col; c += 1) {
              this.#addDirectDependent(idOf(targetSheetId, toCellKey({ row: r, col: c })), formulaId);
            }
          }
        } else {
          let list = this.#rangeDependents.get(targetSheetId);
          if (list === undefined) {
            list = [];
            this.#rangeDependents.set(targetSheetId, list);
          }
          list.push({ from: node.from, to: node.to, formulaId });
        }
        return true;
      }
      case 'spill':
        return false;
      case 'name': {
        if (shadowed.has(node.name)) return true;
        return this.#collectDefinedNameDependencies(node.name, sheetId, formulaId, calculator, at, visitedNames);
      }
      case 'unary':
      case 'percent':
        return this.#collectNodeDependencies(node.arg, sheetId, formulaId, calculator, at, shadowed, visitedNames);
      case 'binary':
        return (
          this.#collectNodeDependencies(node.left, sheetId, formulaId, calculator, at, shadowed, visitedNames) &&
          this.#collectNodeDependencies(node.right, sheetId, formulaId, calculator, at, shadowed, visitedNames)
        );
      case 'array':
        for (const row of node.rows) {
          for (const elem of row) {
            if (!this.#collectNodeDependencies(elem, sheetId, formulaId, calculator, at, shadowed, visitedNames)) {
              return false;
            }
          }
        }
        return true;
      case 'invoke':
        if (!this.#collectNodeDependencies(node.callee, sheetId, formulaId, calculator, at, shadowed, visitedNames)) {
          return false;
        }
        for (const arg of node.args) {
          if (arg !== null && !this.#collectNodeDependencies(arg, sheetId, formulaId, calculator, at, shadowed, visitedNames)) {
            return false;
          }
        }
        return true;
      case 'call': {
        if (
          node.name === 'ANCHORARRAY' ||
          node.name === 'INDIRECT' ||
          node.name === 'OFFSET' ||
          node.name === 'TODAY' ||
          node.name === 'NOW' ||
          node.name === 'RAND' ||
          node.name === 'RANDBETWEEN'
        ) {
          return false;
        }
        if (node.name === 'LET') {
          const nextShadowed = new Set(shadowed);
          for (let i = 0; i < node.args.length - 1; i += 2) {
            const expr = node.args[i + 1];
            if (expr !== null && expr !== undefined) {
              if (!this.#collectNodeDependencies(expr, sheetId, formulaId, calculator, at, nextShadowed, visitedNames)) {
                return false;
              }
            }
            const nameNode = node.args[i];
            if (nameNode !== null && nameNode !== undefined && nameNode.t === 'name') {
              nextShadowed.add(nameNode.name);
            }
          }
          const body = node.args[node.args.length - 1];
          return (
            body === null ||
            body === undefined ||
            this.#collectNodeDependencies(body, sheetId, formulaId, calculator, at, nextShadowed, visitedNames)
          );
        }
        if (node.name === 'LAMBDA') {
          const nextShadowed = new Set(shadowed);
          for (let i = 0; i < node.args.length - 1; i += 1) {
            const param = node.args[i];
            if (param !== null && param !== undefined && param.t === 'name') nextShadowed.add(param.name);
          }
          const body = node.args[node.args.length - 1];
          return (
            body === null ||
            body === undefined ||
            this.#collectNodeDependencies(body, sheetId, formulaId, calculator, at, nextShadowed, visitedNames)
          );
        }
        if (!shadowed.has(node.name)) {
          if (!this.#collectDefinedNameDependencies(node.name, sheetId, formulaId, calculator, at, visitedNames)) {
            return false;
          }
        }
        for (const arg of node.args) {
          if (arg !== null && !this.#collectNodeDependencies(arg, sheetId, formulaId, calculator, at, shadowed, visitedNames)) {
            return false;
          }
        }
        return true;
      }
    }
  }

  #collectDefinedNameDependencies(
    upperName: string,
    sheetId: string,
    formulaId: string,
    calculator: WorkbookCalculator,
    at: CellRef | undefined,
    visitedNames: ReadonlySet<string>,
  ): boolean {
    const def = calculator.definedName(sheetId, upperName);
    if (def === undefined) return true;
    const key = `${def.sheetId ?? ''}\u0000${upperName}`;
    if (visitedNames.has(key)) return true;
    const evalSheetId = def.sheetId ?? sheetId;
    const evalSheet = calculator.sheetById(evalSheetId);
    const expanded = calculator.expandFormula(def.refersTo, evalSheet, at);
    let tree = this.#nameAstCache.get(expanded);
    if (tree === undefined) {
      try {
        tree = parseFormula(expanded);
      } catch (caught) {
        if (!(caught instanceof FormulaSyntaxError)) throw caught;
        tree = caught;
      }
      this.#nameAstCache.set(expanded, tree);
    }
    if (tree instanceof FormulaSyntaxError) return true;
    const nextVisited = new Set(visitedNames);
    nextVisited.add(key);
    return this.#collectNodeDependencies(tree, evalSheetId, formulaId, calculator, at, new Set(), nextVisited);
  }

  #collectDirty(changes: readonly IncrementalChange[]): Set<string> {
    const dirty = new Set<string>();
    const queue: string[] = [];
    const seen = new Set<string>();
    for (const change of changes) {
      const id = idOf(change.sheetId, change.key);
      if (seen.has(id)) continue;
      seen.add(id);
      queue.push(id);
      if (this.#formulaIds.has(id)) dirty.add(id);
    }
    for (let head = 0; head < queue.length; head += 1) {
      const current = queue[head]!;
      const direct = this.#cellDependents.get(current);
      if (direct !== undefined) {
        for (const dep of direct) {
          if (!dirty.has(dep)) {
            dirty.add(dep);
            if (!seen.has(dep)) {
              seen.add(dep);
              queue.push(dep);
            }
          }
        }
      }
      const { sheetId, key } = splitId(current);
      const ranges = this.#rangeDependents.get(sheetId);
      if (ranges !== undefined && ranges.length > 0) {
        const ref = parseCellKey(key);
        if (ref !== undefined) {
          for (const entry of ranges) {
            if (
              !dirty.has(entry.formulaId) &&
              ref.row >= entry.from.row &&
              ref.row <= entry.to.row &&
              ref.col >= entry.from.col &&
              ref.col <= entry.to.col
            ) {
              dirty.add(entry.formulaId);
              if (!seen.has(entry.formulaId)) {
                seen.add(entry.formulaId);
                queue.push(entry.formulaId);
              }
            }
          }
        }
      }
    }
    return dirty;
  }
}

/**
 * Builds an incremental dependency-tracked recalculator over a workbook.
 *
 * @param workbook Workbook to recalculate repeatedly as constant inputs change.
 * @returns A fresh {@link IncrementalWorkbookCalculator}.
 */
export function createIncrementalCalculator(workbook: WorkbookModel): IncrementalWorkbookCalculator {
  return new IncrementalWorkbookCalculator(workbook);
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

/** Empties a cell a spill left behind, keeping the format and hyperlink it was given. */
function clearValue(sheet: SheetModel, key: CellKey, cell: CellModel): void {
  const style = cell.s === 0 ? undefined : cell.s;
  if (style === undefined && cell.z === undefined && cell.l === undefined) {
    sheet.cells.delete(key);
  } else {
    sheet.cells.set(key, {
      t: 'z',
      ...(style === undefined ? {} : { s: style }),
      ...(cell.z === undefined ? {} : { z: cell.z }),
      ...(cell.l === undefined ? {} : { l: cell.l }),
    });
  }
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
        if (cell?.l !== undefined) next.l = cell.l;
        sheet.cells.set(key, next);
        continue;
      }
      if (cell === undefined) continue;

      const next: CellModel = { ...cell, t: type, v: computed.value };
      delete next.w;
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
