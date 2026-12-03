/**
 * Nonlinear programming for small problems: an augmented Lagrangian over a
 * Nelder–Mead search.
 *
 * Nelder–Mead needs no derivatives, which is the point: the objective of a
 * spreadsheet model is "recalculate the workbook and read a cell", a function with
 * no gradient to give. The price is that it finds a **local** optimum, slowly, and
 * well only up to a few dozen variables — hence `starts`, which restarts from
 * other points, and the honest `status` of the result. Constraints are handled by
 * an augmented Lagrangian, which reaches a feasible point without the ill-conditioning
 * of a plain penalty. Whole-valued variables are not supported.
 */

import type { Relation } from './simplex.js';

/** A constraint `g(x) op b`. */
export interface NonlinearConstraint {
  g: (x: readonly number[]) => number;
  op: Relation;
  b: number;
}

/** A problem to solve. */
export interface NonlinearProblem {
  sense: 'max' | 'min';
  f: (x: readonly number[]) => number;
  /** Starting point. */
  x0: readonly number[];
  /** Lower bounds; none when absent. */
  lower?: readonly number[];
  /** Upper bounds; none when absent. */
  upper?: readonly number[];
  constraints?: readonly NonlinearConstraint[];
}

/** How a solve ended. */
export type NlpStatus = 'optimal' | 'infeasible' | 'evaluation-limit';

/** The outcome of {@link solveNonlinear}. */
export interface NlpResult {
  status: NlpStatus;
  x: number[];
  /** Objective at `x`. */
  objective: number;
  /** Largest constraint violation at `x`. */
  violation: number;
  evaluations: number;
}

/** Options of {@link solveNonlinear}. */
export interface NlpOptions {
  /** Evaluations of the objective and constraints together; 20 000 by default. */
  maxEvaluations?: number;
  /** Largest constraint violation accepted as feasible; `1e-6` by default. */
  feasibilityTolerance?: number;
  /** Convergence of the simplex, in the variables and in the objective; `1e-9` by default. */
  tolerance?: number;
  /** Starting points tried: the given one, then points spread inside the bounds; 3 by default. */
  starts?: number;
}

/** Thrown internally when the evaluation budget is spent. */
class BudgetSpent extends Error {}

/** Value standing in for a point where the model cannot be computed. */
const UNDEFINED_POINT = 1e30;

/**
 * Solves a nonlinear program, looking for a local optimum.
 *
 * @param problem Objective, bounds and constraints.
 * @param options Budget and tolerances.
 * @returns The best point found over every start.
 */
export function solveNonlinear(problem: NonlinearProblem, options: NlpOptions = {}): NlpResult {
  const n = problem.x0.length;
  const lower = Array.from({ length: n }, (_, index) => problem.lower?.[index] ?? Number.NEGATIVE_INFINITY);
  const upper = Array.from({ length: n }, (_, index) => problem.upper?.[index] ?? Number.POSITIVE_INFINITY);
  for (let index = 0; index < n; index += 1) {
    const lo = lower[index]!;
    const hi = upper[index]!;
    if (
      Number.isNaN(lo) ||
      Number.isNaN(hi) ||
      lo === Number.POSITIVE_INFINITY ||
      hi === Number.NEGATIVE_INFINITY ||
      lo > hi
    ) {
      return {
        status: 'infeasible',
        x: [...problem.x0],
        objective: Number.NaN,
        violation: Number.POSITIVE_INFINITY,
        evaluations: 0,
      };
    }
  }
  const constraints = problem.constraints ?? [];
  const budget = options.maxEvaluations ?? 20_000;
  const feasibility = options.feasibilityTolerance ?? 1e-6;
  const tolerance = options.tolerance ?? 1e-9;
  const starts = Math.max(1, options.starts ?? 3);
  const direction = problem.sense === 'max' ? -1 : 1;

  let evaluations = 0;
  const project = (x: readonly number[]): number[] =>
    x.map((value, index) => {
      const lo = lower[index]!;
      const hi = upper[index]!;
      if (!Number.isFinite(value)) {
        if (Number.isFinite(lo) && Number.isFinite(hi)) return lo + (hi - lo) / 2;
        if (Number.isFinite(lo)) return lo;
        if (Number.isFinite(hi)) return hi;
        return 0;
      }
      return Math.min(hi, Math.max(lo, value));
    });

  const violationFrom = (res: readonly number[]): number => {
    let worst = 0;
    for (let index = 0; index < res.length; index += 1) {
      const residual = res[index]!;
      if (!Number.isFinite(residual) || residual >= UNDEFINED_POINT) return Number.POSITIVE_INFINITY;
      const v = constraints[index]!.op === '=' ? Math.abs(residual) : Math.max(0, residual);
      if (v > worst) worst = v;
    }
    return worst;
  };

  let best: { x: number[]; rawObjective: number; signedObjective: number; violation: number } | undefined;
  const record = (x: readonly number[], rawObjective: number, violation: number): void => {
    if (!Number.isFinite(rawObjective)) return;
    const signedObjective = direction * rawObjective;
    const incumbent = best;
    const feasible = Number.isFinite(violation) && violation <= feasibility;
    const incumbentFeasible = incumbent !== undefined && Number.isFinite(incumbent.violation) && incumbent.violation <= feasibility;
    const wins =
      incumbent === undefined ||
      (feasible && !incumbentFeasible) ||
      (feasible === incumbentFeasible && (feasible ? signedObjective < incumbent.signedObjective : violation < incumbent.violation));
    if (wins) best = { x: [...x], rawObjective, signedObjective, violation };
  };

  const evaluateRawObjective = (x: readonly number[]): number => {
    if (evaluations >= budget) throw new BudgetSpent();
    evaluations += 1;
    return problem.f(x);
  };

  const residuals = (x: readonly number[]): number[] => {
    if (evaluations >= budget) throw new BudgetSpent();
    // Each constraint is normalized to `c <= 0` (or `c = 0` for an equality).
    return constraints.map((constraint) => {
      if (!Number.isFinite(constraint.b)) return UNDEFINED_POINT;
      const value = constraint.g(x);
      if (!Number.isFinite(value)) return UNDEFINED_POINT;
      const diff = constraint.op === '>=' ? constraint.b - value : value - constraint.b;
      return Number.isFinite(diff) ? diff : UNDEFINED_POINT;
    });
  };

  const objectiveUnconstrained = (x: readonly number[]): number => {
    const raw = evaluateRawObjective(x);
    if (!Number.isFinite(raw)) return UNDEFINED_POINT;
    record(x, raw, 0);
    return direction * raw;
  };

  let limited = false;
  try {
    const seeds = startingPoints(project(problem.x0), lower, upper, starts);
    for (const seed of seeds) {
      augmentedLagrangian(
        seed,
        evaluateRawObjective,
        objectiveUnconstrained,
        residuals,
        violationFrom,
        record,
        direction,
        constraints,
        project,
        lower,
        upper,
        tolerance,
        feasibility,
      );
    }
  } catch (error) {
    if (!(error instanceof BudgetSpent)) throw error;
    limited = true;
  }

  if (best === undefined) {
    const x = project(problem.x0);
    return {
      status: limited ? 'evaluation-limit' : 'infeasible',
      x,
      objective: Number.NaN,
      violation: Number.POSITIVE_INFINITY,
      evaluations,
    };
  }
  const found = best;
  const isFeasible = Number.isFinite(found.violation) && found.violation <= feasibility;
  return {
    status: !isFeasible ? (limited ? 'evaluation-limit' : 'infeasible') : limited ? 'evaluation-limit' : 'optimal',
    x: found.x,
    objective: found.rawObjective,
    violation: found.violation,
    evaluations,
  };
}

/**
 * Chooses the points the search starts from.
 *
 * Deterministic: a result that changed from one run to the next would be a
 * bug report nobody could reproduce.
 *
 * @param first The given starting point, projected into the bounds.
 * @param lower Lower bounds.
 * @param upper Upper bounds.
 * @param count How many points to produce.
 * @returns The points, the given one first.
 */
function startingPoints(first: number[], lower: number[], upper: number[], count: number): number[][] {
  const points = [first];
  let state = 123_456_789;
  const next = (): number => {
    state = (Math.imul(state, 1_664_525) + 1_013_904_223) >>> 0;
    return state / 4_294_967_296;
  };
  while (points.length < count) {
    points.push(
      first.map((value, index) => {
        const low = Number.isFinite(lower[index]!) ? lower[index]! : value - Math.max(1, Math.abs(value)) * 2;
        const high = Number.isFinite(upper[index]!) ? upper[index]! : value + Math.max(1, Math.abs(value)) * 2;
        const span = high - low;
        const u = next();
        return Number.isFinite(span) ? low + span * u : low * (1 - u) + high * u;
      }),
    );
  }
  return points;
}

/**
 * Minimizes under constraints by repeated unconstrained searches.
 */
function augmentedLagrangian(
  start: number[],
  evaluateRawObjective: (x: readonly number[]) => number,
  objectiveUnconstrained: (x: readonly number[]) => number,
  residuals: (x: readonly number[]) => number[],
  violationFrom: (res: readonly number[]) => number,
  record: (x: readonly number[], rawObjective: number, violation: number) => void,
  direction: number,
  constraints: readonly NonlinearConstraint[],
  project: (x: readonly number[]) => number[],
  lower: number[],
  upper: number[],
  tolerance: number,
  feasibility: number,
): number[] {
  let x = start;
  if (constraints.length === 0) return nelderMead(objectiveUnconstrained, x, project, lower, upper, tolerance);

  const multipliers = new Array<number>(constraints.length).fill(0);
  let penalty = 10;
  let previousViolation = Number.POSITIVE_INFINITY;
  for (let round = 0; round < 25; round += 1) {
    const lagrangian = (point: readonly number[]): number => {
      const raw = evaluateRawObjective(point);
      if (!Number.isFinite(raw)) return UNDEFINED_POINT;
      const res = residuals(point);
      record(point, raw, violationFrom(res));
      let total = direction * raw;
      for (let index = 0; index < res.length; index += 1) {
        const residual = res[index]!;
        if (!Number.isFinite(residual) || residual >= UNDEFINED_POINT) return UNDEFINED_POINT;
        if (constraints[index]!.op === '=') {
          total += multipliers[index]! * residual + (penalty / 2) * residual * residual;
        } else {
          const shifted = Math.max(0, multipliers[index]! + penalty * residual);
          total += (shifted * shifted - multipliers[index]! * multipliers[index]!) / (2 * penalty);
        }
        if (!Number.isFinite(total)) return UNDEFINED_POINT;
      }
      return total;
    };
    x = nelderMead(lagrangian, x, project, lower, upper, tolerance);

    const found = residuals(x);
    if (found.some((residual) => !Number.isFinite(residual) || residual >= UNDEFINED_POINT)) {
      penalty = Math.min(penalty * 10, 1e10);
      continue;
    }
    let violation = 0;
    let drift = 0;
    for (let index = 0; index < found.length; index += 1) {
      const residual = found[index]!;
      const before = multipliers[index]!;
      const updated =
        constraints[index]!.op === '=' ? before + penalty * residual : Math.max(0, before + penalty * residual);
      multipliers[index] = Math.max(-1e12, Math.min(1e12, updated));
      violation = Math.max(violation, constraints[index]!.op === '=' ? Math.abs(residual) : Math.max(0, residual));
      drift = Math.max(drift, Math.abs(multipliers[index]! - before) / (1 + Math.abs(before)));
    }
    // Feasible is not enough: the multipliers must have settled too, or the point is only
    // the optimum of a penalty that has not yet been told how binding each constraint is.
    if (violation <= feasibility * 0.1 && drift <= 1e-5) break;
    // A violation that did not shrink calls for a stiffer penalty.
    if (violation > previousViolation * 0.25) penalty = Math.min(penalty * 10, 1e10);
    previousViolation = violation;
  }
  return x;
}

/**
 * Nelder–Mead simplex search, restarted until it stops improving.
 *
 * @param f Function to minimize.
 * @param start Starting point.
 * @param project Projection into the bounds.
 * @param lower Lower bounds, used to size the first simplex.
 * @param upper Upper bounds, used to size the first simplex.
 * @param tolerance Convergence in the variables and in the value.
 * @returns The best point found.
 */
function nelderMead(
  f: (x: readonly number[]) => number,
  start: number[],
  project: (x: readonly number[]) => number[],
  lower: number[],
  upper: number[],
  tolerance: number,
): number[] {
  const n = start.length;
  if (n === 0) {
    f(start);
    return start;
  }
  let centre = project(start);
  let value = f(centre);
  for (let restart = 0; restart < 8; restart += 1) {
    const result = simplexSearch(f, centre, project, lower, upper, tolerance, restart === 0 ? 1 : 0.2);
    const improved = value - result.value > Math.max(tolerance, 1e-12 * Math.abs(value));
    centre = result.x;
    value = result.value;
    if (!improved && restart > 0) break;
  }
  return centre;
}

/**
 * One run of the simplex search.
 *
 * @param f Function to minimize.
 * @param start Starting point.
 * @param project Projection into the bounds.
 * @param lower Lower bounds.
 * @param upper Upper bounds.
 * @param tolerance Convergence.
 * @param scale Size of the first simplex relative to the problem.
 * @returns The best vertex and its value.
 */
function simplexSearch(
  f: (x: readonly number[]) => number,
  start: number[],
  project: (x: readonly number[]) => number[],
  lower: number[],
  upper: number[],
  tolerance: number,
  scale: number,
): { x: number[]; value: number } {
  const n = start.length;
  const vertices: { x: number[]; value: number }[] = [];
  const make = (x: number[]): { x: number[]; value: number } => {
    const projected = project(x);
    return { x: projected, value: f(projected) };
  };
  vertices.push(make(start));
  for (let index = 0; index < n; index += 1) {
    const width = upper[index]! - lower[index]!;
    let step = Number.isFinite(width) ? width * 0.1 : Math.max(Math.abs(start[index]!) * 0.1, 0.1);
    step *= scale;
    const moved = [...start];
    moved[index] = start[index]! + step;
    // A vertex pushed out of the bounds would collapse onto the start: go the other way.
    if (project(moved)[index] === start[index]) moved[index] = start[index]! - step;
    vertices.push(make(moved));
  }

  for (let iteration = 0; iteration < 200 * n + 200; iteration += 1) {
    vertices.sort((a, b) => a.value - b.value);
    const bestVertex = vertices[0]!;
    const worst = vertices[n]!;
    const spread = Math.abs(worst.value - bestVertex.value);
    const size = Math.max(...vertices.slice(1).map((vertex) => Math.max(...vertex.x.map((v, i) => Math.abs(v - bestVertex.x[i]!)))));
    if (spread <= tolerance * Math.max(1, Math.abs(bestVertex.value)) && size <= Math.sqrt(tolerance) * 1e-2 * Math.max(1, ...bestVertex.x.map(Math.abs))) break;

    const centroid = new Array<number>(n).fill(0);
    for (const vertex of vertices.slice(0, n)) vertex.x.forEach((value, index) => (centroid[index]! += value / n));
    const along = (factor: number): { x: number[]; value: number } =>
      make(centroid.map((value, index) => value + factor * (worst.x[index]! - value)));

    const reflected = along(-1);
    if (reflected.value < bestVertex.value) {
      const expanded = along(-2);
      vertices[n] = expanded.value < reflected.value ? expanded : reflected;
    } else if (reflected.value < vertices[n - 1]!.value) {
      vertices[n] = reflected;
    } else {
      const contracted = reflected.value < worst.value ? along(-0.5) : along(0.5);
      if (contracted.value < Math.min(worst.value, reflected.value)) {
        vertices[n] = contracted;
      } else {
        for (let index = 1; index <= n; index += 1) {
          vertices[index] = make(vertices[index]!.x.map((value, at) => bestVertex.x[at]! + 0.5 * (value - bestVertex.x[at]!)));
        }
      }
    }
  }
  vertices.sort((a, b) => a.value - b.value);
  return vertices[0]!;
}
