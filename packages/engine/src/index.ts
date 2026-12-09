/**
 * `@cellforge/engine` — the calculation port and its worker protocol.
 *
 * The desktop renderer still computes through Univer in-process. This package
 * owns the port contract, the worker message shapes, a {@link NullEngine}
 * stand-in, a {@link CachedEngine} for known answers in Node tests, and an
 * in-process {@link dispatchEngineRequest} bridge so the worker protocol can be
 * exercised without a separate process. {@link FormulaEngine} is the headless
 * formula implementation: the dynamic array functions and their spill.
 */

export {
  type ComputedCell,
  type EngineChange,
  type EvaluateRequest,
  type IEnginePort,
  type RecalcResult,
} from './ports.js';

export {
  ENGINE_OUTPUT_TYPES,
  type EngineCell,
  type EngineRequest,
  type EngineResponse,
  type WorkbookHandoff,
} from './worker-protocol.js';

export { NullEngine, createNullEngine } from './null-engine.js';

export {
  CachedEngine,
  createCachedEngine,
  type CachedCellTable,
  type CachedCellValue,
} from './cached-engine.js';

export { dispatchEngineRequest } from './worker-bridge.js';

export {
  FormulaEngine,
  createFormulaEngine,
} from './formula-engine.js';

export {
  IncrementalWorkbookCalculator,
  WorkbookCalculator,
  applyCalculation,
  calculateWorkbook,
  createIncrementalCalculator,
  type Calculation,
  type CalculationFailure,
  type IncrementalChange,
} from './formula/calculator.js';

export { FormulaSyntaxError, parseFormula, type Node as FormulaNode } from './formula/parser.js';

export {
  auditCellFormula,
  evaluateFormulaSteps,
  formatFormulaNode,
  traceDependents,
  tracePrecedents,
  type FormulaAuditResult,
  type FormulaEvalStep,
  type FormulaReference,
} from './formula/audit.js';

export {
  DEFAULT_SCRIPT_MAX_LOGS,
  DEFAULT_SCRIPT_MAX_OPS,
  runWorkbookScript,
  type RunScriptOptions,
  type ScriptRunResult,
} from './scripts/runner.js';

export * from './solver/index.js';
