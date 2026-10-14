/**
 * Linear programming: a two-phase simplex for small problems, with integer
 * variables by branch and bound.
 *
 * Dense tableau, Bland's rule (slower than the steepest-edge rules but it cannot
 * cycle), exact enough for the few dozen variables a spreadsheet model has. It is
 * not a production solver: it has no presolve, no sparse storage and no scaling,
 * and `maxIterations` / `maxNodes` exist to say so rather than to loop.
 */

/** Direction of a constraint. */
export type Relation = '<=' | '>=' | '=';

/** One linear constraint: `a · x  op  b`. */
export interface LinearConstraint {
  a: readonly number[];
  op: Relation;
  b: number;
}

/** A linear program over `c.length` variables. */
export interface LinearProgram {
  sense: 'max' | 'min';
  /** Objective coefficients. */
  c: readonly number[];
  /** Constant added to the objective. */
  constant?: number;
  constraints: readonly LinearConstraint[];
  /** Lower bound of each variable; `0` when absent, `-Infinity` for none. */
  lower?: readonly number[];
  /** Upper bound of each variable; `Infinity` when absent. */
  upper?: readonly number[];
  /** Which variables must take whole values. */
  integer?: readonly boolean[];
}

/** How a solve ended. */
export type LpStatus = 'optimal' | 'infeasible' | 'unbounded' | 'iteration-limit';

/** The outcome of {@link solveLinearProgram}. */
export interface LpResult {
  status: LpStatus;
  /** Values of the variables; meaningful only when `optimal`. */
  x: number[];
  /** Objective value at `x`, constant included. */
  objective: number;
  /** Simplex pivots performed, over every relaxation solved. */
  iterations: number;
  /** Branch-and-bound nodes explored (1 when there is no integer variable). */
  nodes: number;
}

/** Options of {@link solveLinearProgram}. */
export interface LpOptions {
  /** Pivots allowed per relaxation; 10 000 by default. */
  maxIterations?: number;
  /** Branch-and-bound nodes allowed; 5 000 by default. */
  maxNodes?: number;
  /** Numerical tolerance; `1e-9` by default. */
  tolerance?: number;
  /** How far from a whole number an integer variable may sit; `1e-6` by default. */
  integerTolerance?: number;
}

/** How an original variable is rebuilt from the non-negative columns. */
interface Mapping {
  offset: number;
  terms: { column: number; coefficient: number }[];
}

/** Solution of one relaxation. */
interface Relaxation {
  status: LpStatus;
  x: number[];
  iterations: number;
}

/**
 * Solves a linear program.
 *
 * @param problem Objective, constraints, bounds and integrality.
 * @param options Limits and tolerances.
 * @returns The outcome; for integer programs, the best integer solution found.
 * @throws RangeError when a coefficient is not a finite number.
 */
export function solveLinearProgram(problem: LinearProgram, options: LpOptions = {}): LpResult {
  const n = problem.c.length;
  for (const value of [...problem.c, ...problem.constraints.flatMap((row) => [...row.a, row.b])]) {
    if (!Number.isFinite(value)) throw new RangeError('Linear program coefficients must be finite numbers');
  }
  for (const row of problem.constraints) {
    if (row.a.length !== n) throw new RangeError('Every constraint needs one coefficient per variable');
  }
  const constant = problem.constant ?? 0;
  const integer = problem.integer ?? [];
  const tolerance = options.tolerance ?? 1e-9;
  const integerTolerance = options.integerTolerance ?? 1e-6;
  const maxNodes = options.maxNodes ?? 5000;
  const lower0 = Array.from({ length: n }, (_, index) => problem.lower?.[index] ?? 0);
  const upper0 = Array.from({ length: n }, (_, index) => problem.upper?.[index] ?? Number.POSITIVE_INFINITY);
  const objectiveAt = (x: readonly number[]): number => constant + x.reduce((total, value, index) => total + problem.c[index]! * value, 0);

  if (!integer.some(Boolean)) {
    const relaxed = relax(problem, lower0, upper0, options);
    return {
      status: relaxed.status,
      x: relaxed.x,
      objective: relaxed.status === 'optimal' ? objectiveAt(relaxed.x) : Number.NaN,
      iterations: relaxed.iterations,
      nodes: 1,
    };
  }

  // Depth-first branch and bound; the incumbent prunes nodes that cannot beat it.
  const better = (candidate: number, incumbent: number): boolean =>
    problem.sense === 'max' ? candidate > incumbent + tolerance : candidate < incumbent - tolerance;
  let incumbent: { x: number[]; objective: number } | undefined;
  let iterations = 0;
  let nodes = 0;
  let limited = false;
  let unbounded = false;
  const stack: { lower: number[]; upper: number[] }[] = [{ lower: lower0, upper: upper0 }];
  while (stack.length > 0) {
    if (nodes >= maxNodes) {
      limited = true;
      break;
    }
    const node = stack.pop()!;
    nodes += 1;
    const relaxed = relax(problem, node.lower, node.upper, options);
    iterations += relaxed.iterations;
    if (relaxed.status === 'unbounded') {
      unbounded = true;
      break;
    }
    if (relaxed.status === 'iteration-limit') {
      limited = true;
      continue;
    }
    if (relaxed.status !== 'optimal') continue;
    const value = objectiveAt(relaxed.x);
    if (incumbent !== undefined && !better(value, incumbent.objective)) continue;

    const fractional = relaxed.x.findIndex(
      (entry, index) => integer[index] === true && Math.abs(entry - Math.round(entry)) > integerTolerance,
    );
    if (fractional < 0) {
      const rounded = relaxed.x.map((entry, index) => (integer[index] === true ? Math.round(entry) : entry));
      incumbent = { x: rounded, objective: objectiveAt(rounded) };
      continue;
    }
    const split = relaxed.x[fractional]!;
    const down = { lower: [...node.lower], upper: [...node.upper] };
    down.upper[fractional] = Math.floor(split);
    const up = { lower: [...node.lower], upper: [...node.upper] };
    up.lower[fractional] = Math.ceil(split);
    // The branch nearer the relaxed value is explored first: it is popped last-in.
    if (split - Math.floor(split) > 0.5) stack.push(down, up);
    else stack.push(up, down);
  }

  if (unbounded) return { status: 'unbounded', x: [], objective: Number.NaN, iterations, nodes };
  if (incumbent === undefined) {
    return { status: limited ? 'iteration-limit' : 'infeasible', x: [], objective: Number.NaN, iterations, nodes };
  }
  return { status: limited ? 'iteration-limit' : 'optimal', x: incumbent.x, objective: incumbent.objective, iterations, nodes };
}

/**
 * Solves the continuous relaxation under given bounds.
 *
 * @param problem The program; its own bounds are ignored in favour of `lower` and `upper`.
 * @param lower Lower bounds.
 * @param upper Upper bounds.
 * @param options Limits and tolerances.
 * @returns The relaxed solution.
 */
function relax(
  problem: LinearProgram,
  lower: readonly number[],
  upper: readonly number[],
  options: LpOptions,
): Relaxation {
  const tolerance = options.tolerance ?? 1e-9;
  const maxIterations = options.maxIterations ?? 10_000;
  const n = problem.c.length;

  // Every variable becomes one or two non-negative columns.
  const mappings: Mapping[] = [];
  const rows: { coefficients: number[]; op: Relation; rhs: number }[] = [];
  let columns = 0;
  const boundRows: { column: number; limit: number }[] = [];
  for (let index = 0; index < n; index += 1) {
    const low = lower[index]!;
    const high = upper[index]!;
    if (low > high + tolerance) return { status: 'infeasible', x: [], iterations: 0 };
    if (Number.isFinite(low)) {
      mappings.push({ offset: low, terms: [{ column: columns, coefficient: 1 }] });
      if (Number.isFinite(high)) boundRows.push({ column: columns, limit: high - low });
      columns += 1;
    } else if (Number.isFinite(high)) {
      mappings.push({ offset: high, terms: [{ column: columns, coefficient: -1 }] });
      columns += 1;
    } else {
      mappings.push({ offset: 0, terms: [{ column: columns, coefficient: 1 }, { column: columns + 1, coefficient: -1 }] });
      columns += 2;
    }
  }

  for (const constraint of problem.constraints) {
    const coefficients = new Array<number>(columns).fill(0);
    let rhs = constraint.b;
    constraint.a.forEach((a, index) => {
      if (a === 0) return;
      const mapping = mappings[index]!;
      rhs -= a * mapping.offset;
      for (const term of mapping.terms) coefficients[term.column]! += a * term.coefficient;
    });
    rows.push({ coefficients, op: constraint.op, rhs });
  }
  for (const bound of boundRows) {
    const coefficients = new Array<number>(columns).fill(0);
    coefficients[bound.column] = 1;
    rows.push({ coefficients, op: '<=', rhs: bound.limit });
  }

  // The tableau minimizes; a maximization is the same problem with the sign flipped.
  const sign = problem.sense === 'max' ? -1 : 1;
  const cost = new Array<number>(columns).fill(0);
  problem.c.forEach((c, index) => {
    for (const term of mappings[index]!.terms) cost[term.column]! += sign * c * term.coefficient;
  });

  // Right-hand sides are made non-negative, then slack, surplus and artificial columns are added.
  for (const row of rows) {
    if (row.rhs < 0) {
      row.coefficients = row.coefficients.map((value) => -value);
      row.rhs = -row.rhs;
      row.op = row.op === '<=' ? '>=' : row.op === '>=' ? '<=' : '=';
    }
  }
  const slackCount = rows.filter((row) => row.op !== '=').length;
  const artificialCount = rows.filter((row) => row.op !== '<=').length;
  const width = columns + slackCount + artificialCount;
  const tableau: number[][] = [];
  const basis: number[] = [];
  let slack = columns;
  let artificial = columns + slackCount;
  const firstArtificial = artificial;
  for (const row of rows) {
    const line = new Array<number>(width + 1).fill(0);
    row.coefficients.forEach((value, index) => {
      line[index] = value;
    });
    line[width] = row.rhs;
    if (row.op === '<=') {
      line[slack] = 1;
      basis.push(slack);
      slack += 1;
    } else if (row.op === '>=') {
      line[slack] = -1;
      slack += 1;
      line[artificial] = 1;
      basis.push(artificial);
      artificial += 1;
    } else {
      line[artificial] = 1;
      basis.push(artificial);
      artificial += 1;
    }
    tableau.push(line);
  }

  let iterations = 0;
  const run = (reduced: number[], allowed: number): 'optimal' | 'unbounded' | 'iteration-limit' => {
    for (;;) {
      if (iterations >= maxIterations) return 'iteration-limit';
      // Bland: the lowest-numbered column that still improves the objective.
      let entering = -1;
      for (let column = 0; column < allowed; column += 1) {
        if (reduced[column]! < -tolerance) {
          entering = column;
          break;
        }
      }
      if (entering < 0) return 'optimal';
      let leaving = -1;
      let best = Number.POSITIVE_INFINITY;
      for (let index = 0; index < tableau.length; index += 1) {
        const entry = tableau[index]![entering]!;
        if (entry <= tolerance) continue;
        const ratio = tableau[index]![width]! / entry;
        if (ratio < best - tolerance || (Math.abs(ratio - best) <= tolerance && basis[index]! < basis[leaving]!)) {
          best = ratio;
          leaving = index;
        }
      }
      if (leaving < 0) return 'unbounded';
      pivot(tableau, reduced, leaving, entering);
      basis[leaving] = entering;
      iterations += 1;
    }
  };

  // Phase 1: drive the artificial columns to zero.
  if (artificialCount > 0) {
    const reduced = new Array<number>(width + 1).fill(0);
    for (let column = firstArtificial; column < width; column += 1) reduced[column] = 1;
    tableau.forEach((line, index) => {
      if (basis[index]! >= firstArtificial) for (let column = 0; column <= width; column += 1) reduced[column]! -= line[column]!;
    });
    const phase = run(reduced, width);
    if (phase === 'iteration-limit') return { status: 'iteration-limit', x: [], iterations };
    const scale = Math.max(1, ...rows.map((row) => Math.abs(row.rhs)));
    if (-reduced[width]! > 1e-7 * scale) return { status: 'infeasible', x: [], iterations };
    // An artificial column still basic (at zero) is exchanged for a real one, or its row is redundant.
    for (let index = tableau.length - 1; index >= 0; index -= 1) {
      if (basis[index]! < firstArtificial) continue;
      const column = tableau[index]!.slice(0, firstArtificial).findIndex((value) => Math.abs(value) > 1e-7);
      if (column >= 0) {
        pivot(tableau, reduced, index, column);
        basis[index] = column;
      } else {
        tableau.splice(index, 1);
        basis.splice(index, 1);
      }
    }
  }

  // Phase 2: the real objective, over the real columns only.
  const reduced = new Array<number>(width + 1).fill(0);
  cost.forEach((value, index) => {
    reduced[index] = value;
  });
  tableau.forEach((line, index) => {
    const weight = cost[basis[index]!] ?? 0;
    if (weight !== 0) for (let column = 0; column <= width; column += 1) reduced[column]! -= weight * line[column]!;
  });
  const status = run(reduced, firstArtificial);
  if (status !== 'optimal') return { status, x: [], iterations };

  const values = new Array<number>(width).fill(0);
  tableau.forEach((line, index) => {
    values[basis[index]!] = line[width]!;
  });
  const x = mappings.map((mapping) => mapping.offset + mapping.terms.reduce((total, term) => total + term.coefficient * values[term.column]!, 0));
  return { status: 'optimal', x, iterations };
}

/**
 * Pivots the tableau and the reduced-cost row on an entry.
 *
 * @param tableau Constraint rows, right-hand side last.
 * @param reduced Reduced-cost row.
 * @param row Pivot row.
 * @param column Pivot column.
 */
function pivot(tableau: number[][], reduced: number[], row: number, column: number): void {
  const source = tableau[row]!;
  const divisor = source[column]!;
  for (let index = 0; index < source.length; index += 1) source[index]! /= divisor;
  const eliminate = (line: number[]): void => {
    const factor = line[column]!;
    if (factor === 0) return;
    for (let index = 0; index < line.length; index += 1) line[index]! -= factor * source[index]!;
    line[column] = 0;
  };
  tableau.forEach((line, index) => {
    if (index !== row) eliminate(line);
  });
  eliminate(reduced);
}
