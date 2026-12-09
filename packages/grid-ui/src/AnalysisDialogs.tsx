/**
 * What-if Analysis dialogs: Goal Seek and Optimization Solver.
 */

import { useEffect, useRef, useState, type ReactElement } from 'react';

import type { GridCopy } from './i18n.js';

/** Goal Seek input parameters gathered from the dialog. */
export interface GoalSeekDialogDraft {
  target: string;
  value: number;
  changing: string;
  min?: number;
  max?: number;
}

/** Goal Seek outcome displayed in the dialog. */
export interface GoalSeekDialogOutcome {
  converged: boolean;
  x: number;
  value: number;
  error: number;
  evaluations: number;
  method: string;
  target: string;
  changing: string;
}

/** Props of {@link GoalSeekDialog}. */
export interface GoalSeekDialogProps {
  copy: GridCopy;
  initialTargetCell: string;
  onClose(): void;
  onRun(draft: GoalSeekDialogDraft, apply: boolean): Promise<GoalSeekDialogOutcome>;
}

/**
 * Renders the Goal Seek modal dialog.
 *
 * @param props Locale copy, initial target cell, and run/apply callback.
 * @returns The modal dialog element.
 */
export function GoalSeekDialog(props: GoalSeekDialogProps): ReactElement {
  const [target, setTarget] = useState(props.initialTargetCell || 'B2');
  const [targetValue, setTargetValue] = useState('0');
  const [changing, setChanging] = useState('A2');
  const [minText, setMinText] = useState('');
  const [maxText, setMaxText] = useState('');
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState<string | undefined>(undefined);
  const [outcome, setOutcome] = useState<GoalSeekDialogOutcome | undefined>(undefined);

  const onCloseRef = useRef(props.onClose);
  onCloseRef.current = props.onClose;
  useEffect(() => {
    const onKeyDown = (event: KeyboardEvent): void => {
      if (event.key !== 'Escape') return;
      event.preventDefault();
      onCloseRef.current();
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, []);

  const parseDraft = (): GoalSeekDialogDraft => {
    const value = Number(targetValue.replace(',', '.'));
    if (!Number.isFinite(value)) throw new Error('Target value must be a finite number');
    const draft: GoalSeekDialogDraft = {
      target: target.trim(),
      value,
      changing: changing.trim(),
    };
    if (minText.trim() !== '') {
      const min = Number(minText.replace(',', '.'));
      if (!Number.isFinite(min)) throw new Error('Lower bound must be a finite number');
      draft.min = min;
    }
    if (maxText.trim() !== '') {
      const max = Number(maxText.replace(',', '.'));
      if (!Number.isFinite(max)) throw new Error('Upper bound must be a finite number');
      draft.max = max;
    }
    return draft;
  };

  const execute = async (apply: boolean): Promise<void> => {
    setError(undefined);
    setBusy(true);
    try {
      const draft = parseDraft();
      const result = await props.onRun(draft, apply);
      setOutcome(result);
      if (apply && result.converged) props.onClose();
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : String(caught));
    } finally {
      setBusy(false);
    }
  };

  return (
    <div className="cf-dialog-backdrop" role="presentation" onClick={props.onClose}>
      <form
        className="cf-dialog"
        role="dialog"
        aria-label={props.copy.goalSeekTitle}
        onClick={(event) => event.stopPropagation()}
        onSubmit={(event) => {
          event.preventDefault();
          void execute(false);
        }}
      >
        <header className="cf-dialog-header">
          <h2>{props.copy.goalSeekTitle}</h2>
        </header>
        <div className="cf-dialog-body">
          <label className="cf-field">
            <span>{props.copy.goalSeekTargetCell}</span>
            <input value={target} onChange={(event) => setTarget(event.target.value)} required />
          </label>
          <label className="cf-field">
            <span>{props.copy.goalSeekTargetValue}</span>
            <input value={targetValue} onChange={(event) => setTargetValue(event.target.value)} required />
          </label>
          <label className="cf-field">
            <span>{props.copy.goalSeekChangingCell}</span>
            <input value={changing} onChange={(event) => setChanging(event.target.value)} required />
          </label>
          <div className="cf-dialog-grid">
            <label className="cf-field">
              <span>{props.copy.goalSeekMin}</span>
              <input value={minText} onChange={(event) => setMinText(event.target.value)} />
            </label>
            <label className="cf-field">
              <span>{props.copy.goalSeekMax}</span>
              <input value={maxText} onChange={(event) => setMaxText(event.target.value)} />
            </label>
          </div>

          {outcome === undefined ? null : (
            <div className="cf-dialog-result" role="status">
              <strong>
                {outcome.converged ? props.copy.goalSeekConverged : props.copy.goalSeekNotConverged}
              </strong>
              <span>
                {outcome.changing} = <strong>{Number(outcome.x.toPrecision(8))}</strong>
              </span>
              <span>
                {outcome.target} = {Number(outcome.value.toPrecision(8))} ({outcome.method},{' '}
                {outcome.evaluations} eval.)
              </span>
            </div>
          )}

          {error === undefined ? null : (
            <p className="cf-dialog-error" role="alert">
              {error}
            </p>
          )}
        </div>
        <footer className="cf-dialog-footer">
          <button type="button" className="cf-button" onClick={props.onClose} disabled={busy}>
            {props.copy.chartCancel}
          </button>
          <button type="submit" className="cf-button" disabled={busy}>
            {busy ? props.copy.dialogRunning : props.copy.dialogRun}
          </button>
          <button
            type="button"
            className="cf-button cf-button-primary"
            disabled={busy || outcome?.converged !== true}
            onClick={() => void execute(true)}
          >
            {props.copy.chartApply}
          </button>
        </footer>
      </form>
    </div>
  );
}

/** One constraint row edited in {@link SolverDialog}. */
export interface SolverConstraintDraft {
  cell: string;
  op: '<=' | '>=' | '=' | 'int' | 'bin';
  rhs: string;
}

/** Solver input parameters gathered from the dialog. */
export interface SolverDialogDraft {
  objective: string;
  goal: 'max' | 'min' | 'value';
  value?: number;
  variables: string[];
  constraints: { cell: string; op: '<=' | '>=' | '=' | 'int' | 'bin'; rhs?: number | string }[];
  nonNegative: boolean;
  method: 'auto' | 'simplex' | 'nonlinear';
}

/** Solver outcome displayed in the dialog. */
export interface SolverDialogOutcome {
  status: string;
  method: string;
  message: string;
  objective: number;
  variables: { cell: string; value: number }[];
  calculations: number;
}

/** Props of {@link SolverDialog}. */
export interface SolverDialogProps {
  copy: GridCopy;
  initialObjectiveCell: string;
  onClose(): void;
  onRun(draft: SolverDialogDraft, apply: boolean): Promise<SolverDialogOutcome>;
  /** Optional: persist the current Solver parameters into hidden `solver_*` defined names. */
  onSaveModel?(draft: SolverDialogDraft): void;
  /** Optional: load previously saved `solver_*` parameters from the active sheet. */
  onLoadModel?(): SolverDialogDraft | undefined;
  /** Optional: generate a formatted Answer & Sensitivity report sheet. */
  onCreateReport?(draft: SolverDialogDraft, outcome: SolverDialogOutcome): void;
}

/**
 * Renders the Optimization Solver modal dialog (Simplex LP + Nonlinear).
 *
 * @param props Locale copy, initial objective cell, and solve/apply callback.
 * @returns The modal dialog element.
 */
export function SolverDialog(props: SolverDialogProps): ReactElement {
  const [objective, setObjective] = useState(props.initialObjectiveCell || 'C1');
  const [goal, setGoal] = useState<'max' | 'min' | 'value'>('max');
  const [goalValue, setGoalValue] = useState('0');
  const [variablesText, setVariablesText] = useState('A1:B1');
  const [method, setMethod] = useState<'auto' | 'simplex' | 'nonlinear'>('auto');
  const [nonNegative, setNonNegative] = useState(true);
  const [constraints, setConstraints] = useState<SolverConstraintDraft[]>([]);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState<string | undefined>(undefined);
  const [outcome, setOutcome] = useState<SolverDialogOutcome | undefined>(undefined);

  const onCloseRef = useRef(props.onClose);
  onCloseRef.current = props.onClose;
  useEffect(() => {
    const onKeyDown = (event: KeyboardEvent): void => {
      if (event.key !== 'Escape') return;
      event.preventDefault();
      onCloseRef.current();
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, []);

  const parseDraft = (): SolverDialogDraft => {
    const variables = variablesText
      .split(/[,;\s]+/)
      .map((item) => item.trim())
      .filter((item) => item !== '');
    if (variables.length === 0) throw new Error('At least one variable cell or range is required');
    const parsedConstraints = constraints
      .filter((entry) => entry.cell.trim() !== '')
      .map((entry) => {
        if (entry.op === 'int' || entry.op === 'bin') {
          return { cell: entry.cell.trim(), op: entry.op };
        }
        const rawRhs = entry.rhs.trim();
        const numeric = Number(rawRhs.replace(',', '.'));
        const rhs: number | string = rawRhs !== '' && Number.isFinite(numeric) ? numeric : rawRhs;
        return { cell: entry.cell.trim(), op: entry.op, rhs };
      });
    const draft: SolverDialogDraft = {
      objective: objective.trim(),
      goal,
      variables,
      constraints: parsedConstraints,
      nonNegative,
      method,
    };
    if (goal === 'value') {
      const value = Number(goalValue.replace(',', '.'));
      if (!Number.isFinite(value)) throw new Error('Target value must be a finite number');
      draft.value = value;
    }
    return draft;
  };

  const execute = async (apply: boolean): Promise<void> => {
    setError(undefined);
    setBusy(true);
    try {
      const draft = parseDraft();
      const result = await props.onRun(draft, apply);
      setOutcome(result);
      if (apply && result.status === 'optimal') props.onClose();
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : String(caught));
    } finally {
      setBusy(false);
    }
  };

  const saveCurrentModel = (): void => {
    setError(undefined);
    try {
      const draft = parseDraft();
      props.onSaveModel?.(draft);
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : String(caught));
    }
  };

  const loadSavedModel = (): void => {
    setError(undefined);
    const loaded = props.onLoadModel?.();
    if (loaded === undefined) return;
    setObjective(loaded.objective);
    setGoal(loaded.goal);
    if (loaded.value !== undefined) setGoalValue(String(loaded.value));
    setVariablesText(loaded.variables.join(', '));
    setMethod(loaded.method);
    setNonNegative(loaded.nonNegative);
    setConstraints(
      loaded.constraints.map((entry) => ({
        cell: entry.cell,
        op: entry.op,
        rhs: entry.rhs === undefined ? '' : String(entry.rhs),
      })),
    );
  };

  const generateReport = (): void => {
    if (outcome === undefined || props.onCreateReport === undefined) return;
    setError(undefined);
    try {
      const draft = parseDraft();
      props.onCreateReport(draft, outcome);
      props.onClose();
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : String(caught));
    }
  };

  return (
    <div className="cf-dialog-backdrop" role="presentation" onClick={props.onClose}>
      <form
        className="cf-dialog cf-dialog-wide"
        role="dialog"
        aria-label={props.copy.solverTitle}
        onClick={(event) => event.stopPropagation()}
        onSubmit={(event) => {
          event.preventDefault();
          void execute(false);
        }}
      >
        <header className="cf-dialog-header">
          <h2>{props.copy.solverTitle}</h2>
        </header>
        <div className="cf-dialog-body">
          <div className="cf-dialog-grid">
            <label className="cf-field">
              <span>{props.copy.solverObjectiveCell}</span>
              <input value={objective} onChange={(event) => setObjective(event.target.value)} required />
            </label>
            <label className="cf-field">
              <span>{props.copy.solverGoal}</span>
              <select
                value={goal}
                onChange={(event) => setGoal(event.target.value as 'max' | 'min' | 'value')}
              >
                <option value="max">{props.copy.solverGoalMax}</option>
                <option value="min">{props.copy.solverGoalMin}</option>
                <option value="value">{props.copy.solverGoalValue}</option>
              </select>
            </label>
          </div>

          {goal === 'value' ? (
            <label className="cf-field">
              <span>{props.copy.solverGoalValue}</span>
              <input value={goalValue} onChange={(event) => setGoalValue(event.target.value)} required />
            </label>
          ) : null}

          <label className="cf-field">
            <span>{props.copy.solverVariables}</span>
            <input value={variablesText} onChange={(event) => setVariablesText(event.target.value)} required />
          </label>

          <label className="cf-field">
            <span>{props.copy.solverMethod}</span>
            <select
              value={method}
              onChange={(event) => setMethod(event.target.value as 'auto' | 'simplex' | 'nonlinear')}
            >
              <option value="auto">{props.copy.solverMethodAuto}</option>
              <option value="simplex">{props.copy.solverMethodSimplex}</option>
              <option value="nonlinear">{props.copy.solverMethodNonlinear}</option>
            </select>
          </label>

          <label className="cf-field cf-field-inline">
            <input
              type="checkbox"
              checked={nonNegative}
              onChange={(event) => setNonNegative(event.target.checked)}
            />
            <span>{props.copy.solverNonNegative}</span>
          </label>

          <div className="cf-dialog-section">
            <h3>{props.copy.solverConstraints}</h3>
            {constraints.map((entry, index) => (
              <div key={index} className="cf-constraint-row">
                <input
                  value={entry.cell}
                  placeholder={props.copy.solverConstraintCell}
                  aria-label={props.copy.solverConstraintCell}
                  onChange={(event) => {
                    const next = [...constraints];
                    next[index] = { ...entry, cell: event.target.value };
                    setConstraints(next);
                  }}
                />
                <select
                  value={entry.op}
                  aria-label={props.copy.solverConstraintOp}
                  onChange={(event) => {
                    const next = [...constraints];
                    next[index] = { ...entry, op: event.target.value as SolverConstraintDraft['op'] };
                    setConstraints(next);
                  }}
                >
                  <option value="<=">&lt;=</option>
                  <option value=">=">&gt;=</option>
                  <option value="=">=</option>
                  <option value="int">int</option>
                  <option value="bin">bin</option>
                </select>
                <input
                  value={entry.rhs}
                  disabled={entry.op === 'int' || entry.op === 'bin'}
                  placeholder={props.copy.solverConstraintRhs}
                  aria-label={props.copy.solverConstraintRhs}
                  onChange={(event) => {
                    const next = [...constraints];
                    next[index] = { ...entry, rhs: event.target.value };
                    setConstraints(next);
                  }}
                />
                <button
                  type="button"
                  className="cf-button cf-button-sm"
                  onClick={() => setConstraints(constraints.filter((_item, idx) => idx !== index))}
                >
                  ×
                </button>
              </div>
            ))}
            <button
              type="button"
              className="cf-button cf-button-sm"
              onClick={() => setConstraints([...constraints, { cell: '', op: '<=', rhs: '0' }])}
            >
              + {props.copy.solverAddConstraint}
            </button>
          </div>

          {outcome === undefined ? null : (
            <div className="cf-dialog-result" role="status">
              <span>
                {props.copy.solverStatusLabel} : <strong>{outcome.status}</strong> ({outcome.method},{' '}
                {outcome.calculations} calc.)
              </span>
              {Number.isFinite(outcome.objective) ? (
                <span>
                  {props.copy.solverObjectiveResult} : <strong>{Number(outcome.objective.toPrecision(8))}</strong>
                </span>
              ) : null}
              <span>{outcome.message}</span>
            </div>
          )}

          {error === undefined ? null : (
            <p className="cf-dialog-error" role="alert">
              {error}
            </p>
          )}
        </div>
        <footer className="cf-dialog-footer">
          {props.onLoadModel !== undefined ? (
            <button type="button" className="cf-button cf-button-sm" onClick={loadSavedModel} disabled={busy}>
              {props.copy.solverLoadModel}
            </button>
          ) : null}
          {props.onSaveModel !== undefined ? (
            <button type="button" className="cf-button cf-button-sm" onClick={saveCurrentModel} disabled={busy}>
              {props.copy.solverSaveModel}
            </button>
          ) : null}
          {props.onCreateReport !== undefined && outcome !== undefined ? (
            <button type="button" className="cf-button cf-button-sm" onClick={generateReport} disabled={busy}>
              {props.copy.solverCreateReport}
            </button>
          ) : null}
          <button type="button" className="cf-button" onClick={props.onClose} disabled={busy}>
            {props.copy.chartCancel}
          </button>
          <button type="submit" className="cf-button" disabled={busy}>
            {busy ? props.copy.dialogRunning : props.copy.dialogRun}
          </button>
          <button
            type="button"
            className="cf-button cf-button-primary"
            disabled={busy || outcome?.status !== 'optimal'}
            onClick={() => void execute(true)}
          >
            {props.copy.chartApply}
          </button>
        </footer>
      </form>
    </div>
  );
}
