/**
 * Goal Seek: find the input that makes one value equal a target.
 *
 * A pure numeric routine over a function of one variable, with no workbook in
 * sight, so the same code serves the spreadsheet command and a test. Newton's
 * method (derivative by central difference) is tried first because it needs few
 * evaluations; when it stalls, diverges, or leaves the allowed interval, a bracket
 * is searched around the guess and bisected, which cannot diverge. A function that
 * has no root — or none that can be bracketed — is reported as such, never
 * approximated.
 */

/** How the root is searched. */
export type GoalSeekMethod = 'auto' | 'newton' | 'bisection';

/** Options of {@link goalSeek}. */
export interface GoalSeekOptions {
  /** The value the function must reach. */
  target: number;
  /** Where the search starts. */
  guess: number;
  /** Lowest input allowed; none by default. */
  min?: number;
  /** Highest input allowed; none by default. */
  max?: number;
  /** Largest acceptable distance to the target; `1e-9` of the target's magnitude (at least `1e-9`) by default. */
  tolerance?: number;
  /** Evaluations of the function the search may spend; 2000 by default. */
  maxEvaluations?: number;
  /** `auto` tries Newton, then bisection. */
  method?: GoalSeekMethod;
}

/** Why a search did not reach the target. */
export type GoalSeekFailure = 'no-root' | 'max-evaluations' | 'invalid-function';

/** The outcome of {@link goalSeek}. */
export interface GoalSeekResult {
  /** Whether `|value - target| <= tolerance` at `x`. */
  converged: boolean;
  /** The best input found. */
  x: number;
  /** The function at `x`. */
  value: number;
  /** `value - target` at `x`. */
  error: number;
  /** Evaluations of the function spent. */
  evaluations: number;
  /** The method that produced `x`. */
  method: 'newton' | 'bisection' | 'none';
  /** Set when not converged. */
  reason?: GoalSeekFailure;
}

/** Thrown internally when the budget of evaluations is spent. */
class BudgetSpent extends Error {}

/**
 * Finds `x` such that `f(x)` equals the target.
 *
 * @param f Function to invert; it may return `NaN` or an infinity for an input it cannot compute.
 * @param options Target, starting point, interval, tolerance and method.
 * @returns The outcome; `x` is the closest input found even when not converged.
 */
export function goalSeek(f: (x: number) => number, options: GoalSeekOptions): GoalSeekResult {
  const { target } = options;
  const min = options.min ?? Number.NEGATIVE_INFINITY;
  const max = options.max ?? Number.POSITIVE_INFINITY;
  const tolerance = options.tolerance ?? 1e-9 * Math.max(1, Math.abs(target));
  const budget = options.maxEvaluations ?? 2000;
  if (
    !Number.isFinite(target) ||
    !Number.isFinite(options.guess) ||
    Number.isNaN(min) ||
    Number.isNaN(max) ||
    min === Number.POSITIVE_INFINITY ||
    max === Number.NEGATIVE_INFINITY ||
    min > max ||
    !Number.isFinite(tolerance) ||
    tolerance < 0 ||
    !Number.isFinite(budget) ||
    budget < 0
  ) {
    return { converged: false, x: options.guess, value: Number.NaN, error: Number.NaN, evaluations: 0, method: 'none', reason: 'invalid-function' };
  }
  const method = options.method ?? 'auto';
  const clamp = (x: number): number => Math.min(max, Math.max(min, x));

  let evaluations = 0;
  let best = { x: clamp(options.guess), distance: Number.POSITIVE_INFINITY, value: Number.NaN };
  const evaluate = (x: number): number => {
    if (evaluations >= budget) throw new BudgetSpent();
    evaluations += 1;
    const value = f(x);
    const distance = Math.abs(value - target);
    if (Number.isFinite(value) && distance < best.distance) best = { x, distance, value };
    return value;
  };
  const done = (usedMethod: 'newton' | 'bisection', reason?: GoalSeekFailure): GoalSeekResult => {
    const converged = best.distance <= tolerance;
    return {
      converged,
      x: best.x,
      value: best.value,
      error: best.value - target,
      evaluations,
      method: converged || best.distance < Number.POSITIVE_INFINITY ? usedMethod : 'none',
      ...(converged ? {} : { reason: reason ?? (Number.isFinite(best.distance) ? 'no-root' : 'invalid-function') }),
    };
  };

  let activeMethod: 'newton' | 'bisection' = method === 'bisection' ? 'bisection' : 'newton';
  try {
    if (method !== 'bisection') {
      if (newton(evaluate, target, clamp(options.guess), clamp, tolerance) || method === 'newton') {
        return done('newton');
      }
    }
    activeMethod = 'bisection';
    bisect(evaluate, target, clamp(options.guess), min, max, tolerance);
    return done('bisection');
  } catch (error) {
    if (error instanceof BudgetSpent) return done(activeMethod, 'max-evaluations');
    throw error;
  }
}

/**
 * Newton's method with a central-difference slope.
 *
 * @param evaluate Counted evaluation of the function.
 * @param target Value to reach.
 * @param start First input.
 * @param clamp Projection into the allowed interval.
 * @param tolerance Acceptable distance to the target.
 * @returns `true` when the target was reached.
 */
function newton(
  evaluate: (x: number) => number,
  target: number,
  start: number,
  clamp: (x: number) => number,
  tolerance: number,
): boolean {
  let x = start;
  let value = evaluate(x);
  for (let step = 0; step < 60; step += 1) {
    if (!Number.isFinite(value)) return false;
    if (Math.abs(value - target) <= tolerance) return true;
    const h = Math.max(1e-6, Math.abs(x) * 1e-6);
    // The slope is read inside the allowed interval too: a function may be undefined outside it.
    const high = clamp(x + h);
    const low = clamp(x - h);
    if (high === low) return false;
    const slope = (evaluate(high) - evaluate(low)) / (high - low);
    if (!Number.isFinite(slope) || slope === 0) return false;
    const next = clamp(x - (value - target) / slope);
    if (next === x) return false;
    const nextValue = evaluate(next);
    // A step that makes things worse is a sign Newton is off its basin: stop and let bisection take over.
    if (!Number.isFinite(nextValue) || Math.abs(nextValue - target) > Math.abs(value - target) * 4 + tolerance) return false;
    x = next;
    value = nextValue;
  }
  return Math.abs(value - target) <= tolerance;
}

/**
 * Looks for a sign change around a point and bisects it.
 *
 * @param evaluate Counted evaluation of the function.
 * @param target Value to reach.
 * @param guess Centre of the search.
 * @param min Lowest allowed input.
 * @param max Highest allowed input.
 * @param tolerance Acceptable distance to the target.
 */
function bisect(
  evaluate: (x: number) => number,
  target: number,
  guess: number,
  min: number,
  max: number,
  tolerance: number,
): void {
  const g = (x: number): number => evaluate(x) - target;
  const centre = Math.min(max, Math.max(min, guess));
  const centreValue = g(centre);
  if (Math.abs(centreValue) <= tolerance) return;

  // Widen the window until a sign change shows up between neighbouring samples.
  interface Sample {
    x: number;
    v: number;
  }
  let radius = Math.max(1, Math.abs(centre)) * 0.1;
  let crossing: { left: Sample; right: Sample } | undefined;
  for (let widening = 0; widening < 45 && crossing === undefined; widening += 1) {
    const low = Math.max(min, centre - radius);
    const high = Math.min(max, centre + radius);
    const samples = 16;
    let previous: Sample | undefined;
    const crossings: { left: Sample; right: Sample; distance: number }[] = [];
    for (let index = 0; index <= samples; index += 1) {
      const x = low + ((high - low) * index) / samples;
      const v = g(x);
      if (!Number.isFinite(v)) {
        previous = undefined;
        continue;
      }
      if (Math.abs(v) <= tolerance) return;
      if (previous !== undefined && Math.sign(previous.v) !== Math.sign(v)) {
        crossings.push({
          left: previous,
          right: { x, v },
          distance: Math.min(Math.abs(x - centre), Math.abs(previous.x - centre)),
        });
      }
      previous = { x, v };
    }
    // The crossing nearest to the guess is the root the person most likely means.
    crossings.sort((first, second) => first.distance - second.distance);
    crossing = crossings[0];
    if (low <= min && high >= max) break;
    radius *= 2;
  }
  if (crossing === undefined) return;

  let { x: left, v: leftValue } = crossing.left;
  let right = crossing.right.x;
  for (let iteration = 0; iteration < 200; iteration += 1) {
    const middle = left + (right - left) / 2;
    const value = g(middle);
    if (!Number.isFinite(value)) return;
    if (Math.abs(value) <= tolerance || right - left <= Number.EPSILON * Math.max(1, Math.abs(middle))) return;
    if (Math.sign(value) === Math.sign(leftValue)) {
      left = middle;
      leftValue = value;
    } else {
      right = middle;
    }
  }
}
