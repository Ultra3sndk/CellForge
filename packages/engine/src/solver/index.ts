/**
 * Goal Seek and Solver: pure algorithms and their workbook front ends.
 */

export {
  goalSeek,
  type GoalSeekFailure,
  type GoalSeekMethod,
  type GoalSeekOptions,
  type GoalSeekResult,
} from './goal-seek.js';

export {
  solveLinearProgram,
  type LinearConstraint,
  type LinearProgram,
  type LpOptions,
  type LpResult,
  type LpStatus,
  type Relation,
} from './simplex.js';

export {
  solveNonlinear,
  type NlpOptions,
  type NlpResult,
  type NlpStatus,
  type NonlinearConstraint,
  type NonlinearProblem,
} from './nonlinear.js';

export {
  createSolverReportSheet,
  expandReference,
  goalSeekWorkbook,
  loadSolverModelFromWorkbook,
  saveSolverModelToWorkbook,
  solveWorkbook,
  type CellAddress,
  type SolverConstraintReport,
  type SolverConstraintSpec,
  type SolverModel,
  type SolverOutcome,
  type SolverReportOptions,
  type SolverStatus,
  type WorkbookGoalSeek,
  type WorkbookGoalSeekResult,
} from './workbook-solver.js';
