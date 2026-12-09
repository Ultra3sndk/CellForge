/**
 * Palier 3 modal dialogs: Formula Audit (trace precedents/dependents + step-by-step
 * evaluation), Cell Rich Text editor, and Automation Scripts workbench.
 */

import {
  clearCellRichText,
  cloneWorkbook,
  createScript,
  removeScript,
  setCellRichText,
  upsertScript,
  type AutomationScriptModel,
  type RichTextRunModel,
  type WorkbookModel,
} from '@cellforge/model';
import { useEffect, useRef, useState, type ReactElement } from 'react';

import type { GridCopy } from './i18n.js';

function useEscapeClose(onClose: () => void): void {
  const ref = useRef(onClose);
  ref.current = onClose;
  useEffect(() => {
    const onKeyDown = (event: KeyboardEvent): void => {
      if (event.key !== 'Escape') return;
      event.preventDefault();
      ref.current();
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, []);
}

// ---------------------------------------------------------------------------
// Formula Audit Dialog
// ---------------------------------------------------------------------------

/** One cell/range reference displayed in {@link FormulaAuditDialog}. */
export interface FormulaAuditRefView {
  sheet: string;
  rangeA1: string;
  label: string;
  fromRow: number;
  fromCol: number;
  toRow: number;
  toCol: number;
}

/** One evaluation step displayed in {@link FormulaAuditDialog}. */
export interface FormulaAuditStepView {
  expression: string;
  result: string;
}

/** Audit payload produced by `@cellforge/engine` and rendered by {@link FormulaAuditDialog}. */
export interface FormulaAuditSnapshot {
  sheet: string;
  cell: string;
  formula?: string;
  precedents: readonly FormulaAuditRefView[];
  dependents: readonly FormulaAuditRefView[];
  steps: readonly FormulaAuditStepView[];
  finalResult?: string;
  error?: string;
}

/** Props of {@link FormulaAuditDialog}. */
export interface FormulaAuditDialogProps {
  copy: GridCopy;
  audit: FormulaAuditSnapshot;
  showFormulas: boolean;
  onClose(): void;
  onTracePrecedents(): void;
  onTraceDependents(): void;
  onClearArrows(): void;
  onToggleShowFormulas(): void;
  onJumpToCell?(sheetName: string, a1: string): void;
}

/**
 * Renders the Formula Audit & Step-by-Step Evaluation dialog.
 */
export function FormulaAuditDialog(props: FormulaAuditDialogProps): ReactElement {
  useEscapeClose(props.onClose);
  const { audit, copy } = props;

  return (
    <div className="cf-dialog-backdrop" role="presentation" onClick={props.onClose}>
      <div
        className="cf-dialog cf-dialog-wide"
        role="dialog"
        aria-label={copy.auditDialogTitle}
        onClick={(event) => event.stopPropagation()}
      >
        <header className="cf-dialog-header">
          <h2>{copy.auditDialogTitle}</h2>
        </header>
        <div className="cf-dialog-body">
          <div className="cf-audit-meta">
            <span>
              <strong>{copy.auditActiveCell} :</strong> {audit.sheet}!{audit.cell}
            </span>
            {audit.formula !== undefined ? (
              <code className="cf-code-pill">={audit.formula}</code>
            ) : (
              <span className="cf-dialog-note">{copy.auditNoFormula}</span>
            )}
          </div>

          <div className="cf-dialog-toolbar">
            <button type="button" className="cf-button cf-button-sm" onClick={props.onTracePrecedents}>
              {copy.auditTracePrecedents} ({audit.precedents.length})
            </button>
            <button type="button" className="cf-button cf-button-sm" onClick={props.onTraceDependents}>
              {copy.auditTraceDependents} ({audit.dependents.length})
            </button>
            <button type="button" className="cf-button cf-button-sm" onClick={props.onClearArrows}>
              {copy.auditClearArrows}
            </button>
            <label className="cf-field cf-field-inline" style={{ marginLeft: 'auto' }}>
              <input
                type="checkbox"
                checked={props.showFormulas}
                onChange={() => props.onToggleShowFormulas()}
              />
              <span>{copy.auditShowFormulas}</span>
            </label>
          </div>

          <div className="cf-dialog-grid">
            <div className="cf-dialog-section">
              <h3>{copy.auditPrecedents}</h3>
              {audit.precedents.length === 0 ? (
                <p className="cf-dialog-note">{copy.auditNone}</p>
              ) : (
                <div className="cf-audit-chips">
                  {audit.precedents.map((ref) => (
                    <button
                      key={`${ref.sheet}!${ref.rangeA1}`}
                      type="button"
                      className="cf-chip cf-chip-blue"
                      onClick={() => props.onJumpToCell?.(ref.sheet, ref.rangeA1.split(':')[0] ?? ref.rangeA1)}
                    >
                      {ref.label}
                    </button>
                  ))}
                </div>
              )}
            </div>
            <div className="cf-dialog-section">
              <h3>{copy.auditDependents}</h3>
              {audit.dependents.length === 0 ? (
                <p className="cf-dialog-note">{copy.auditNone}</p>
              ) : (
                <div className="cf-audit-chips">
                  {audit.dependents.map((ref) => (
                    <button
                      key={`${ref.sheet}!${ref.rangeA1}`}
                      type="button"
                      className="cf-chip cf-chip-green"
                      onClick={() => props.onJumpToCell?.(ref.sheet, ref.rangeA1.split(':')[0] ?? ref.rangeA1)}
                    >
                      {ref.label}
                    </button>
                  ))}
                </div>
              )}
            </div>
          </div>

          <div className="cf-dialog-section">
            <h3>{copy.auditStepsTitle}</h3>
            {audit.error !== undefined ? (
              <p className="cf-dialog-error" role="alert">
                {audit.error}
              </p>
            ) : audit.steps.length === 0 ? (
              <p className="cf-dialog-note">{copy.auditNoFormula}</p>
            ) : (
              <ol className="cf-audit-steps">
                {audit.steps.map((step, index) => (
                  <li key={`${step.expression}-${String(index)}`} className="cf-audit-step">
                    <code>{step.expression}</code>
                    <span className="cf-audit-arrow">→</span>
                    <strong>{step.result}</strong>
                  </li>
                ))}
              </ol>
            )}
            {audit.finalResult !== undefined ? (
              <div className="cf-dialog-result" role="status">
                <span>
                  {copy.auditFinalResult} : <strong>{audit.finalResult}</strong>
                </span>
              </div>
            ) : null}
          </div>
        </div>
        <footer className="cf-dialog-footer">
          <button type="button" className="cf-button cf-button-primary" onClick={props.onClose}>
            {copy.dialogClose}
          </button>
        </footer>
      </div>
    </div>
  );
}

// ---------------------------------------------------------------------------
// Rich Text Editor Dialog
// ---------------------------------------------------------------------------

/** Props of {@link RichTextDialog}. */
export interface RichTextDialogProps {
  copy: GridCopy;
  workbook: WorkbookModel;
  sheetIndex: number;
  cellKey: string;
  onClose(): void;
  onCommit(next: WorkbookModel): void;
}

/**
 * Renders the multi-run cell rich-text editor dialog.
 */
export function RichTextDialog(props: RichTextDialogProps): ReactElement {
  useEscapeClose(props.onClose);
  const { copy } = props;
  const sheet = props.workbook.sheets[props.sheetIndex] ?? props.workbook.sheets[0]!;
  const existingCell = sheet.cells.get(props.cellKey.toUpperCase());

  const [runs, setRuns] = useState<RichTextRunModel[]>(() => {
    if (existingCell?.richText !== undefined && existingCell.richText.length > 0) {
      return existingCell.richText.map((r) => ({ ...r }));
    }
    const baseText =
      existingCell?.v !== undefined && existingCell.v !== null ? String(existingCell.v) : '';
    return [{ text: baseText }];
  });

  const updateRun = (index: number, patch: Partial<RichTextRunModel>): void => {
    setRuns((current) =>
      current.map((run, idx) => (idx === index ? { ...run, ...patch } : run)),
    );
  };

  const removeRun = (index: number): void => {
    setRuns((current) => (current.length <= 1 ? current : current.filter((_, idx) => idx !== index)));
  };

  const applyRichText = (): void => {
    const next = cloneWorkbook(props.workbook);
    const targetSheet = next.sheets[props.sheetIndex] ?? next.sheets[0]!;
    setCellRichText(targetSheet, props.cellKey.toUpperCase(), runs);
    props.onCommit(next);
    props.onClose();
  };

  const clearRich = (): void => {
    const next = cloneWorkbook(props.workbook);
    const targetSheet = next.sheets[props.sheetIndex] ?? next.sheets[0]!;
    clearCellRichText(targetSheet, props.cellKey.toUpperCase());
    props.onCommit(next);
    props.onClose();
  };

  return (
    <div className="cf-dialog-backdrop" role="presentation" onClick={props.onClose}>
      <form
        className="cf-dialog cf-dialog-wide"
        role="dialog"
        aria-label={copy.richTextDialogTitle}
        onClick={(event) => event.stopPropagation()}
        onSubmit={(event) => {
          event.preventDefault();
          applyRichText();
        }}
      >
        <header className="cf-dialog-header">
          <h2>
            {copy.richTextDialogTitle} — {sheet.name}!{props.cellKey.toUpperCase()}
          </h2>
        </header>
        <div className="cf-dialog-body">
          <div className="cf-dialog-section">
            <h3>{copy.richTextPreview}</h3>
            <div className="cf-richtext-preview" data-testid="richtext-preview">
              {runs.map((run, idx) => (
                <span
                  key={idx}
                  style={{
                    fontWeight: run.bold ? 700 : 400,
                    fontStyle: run.italic ? 'italic' : 'normal',
                    textDecoration:
                      [run.underline ? 'underline' : '', run.strike ? 'line-through' : '']
                        .filter(Boolean)
                        .join(' ') || 'none',
                    ...(run.color === undefined ? {} : { color: run.color }),
                    ...(run.fontSize === undefined ? {} : { fontSize: `${String(run.fontSize)}px` }),
                    ...(run.fontName === undefined ? {} : { fontFamily: run.fontName }),
                  }}
                >
                  {run.text}
                </span>
              ))}
            </div>
          </div>

          <div className="cf-dialog-list">
            {runs.map((run, index) => (
              <div key={index} className="cf-richtext-row">
                <input
                  className="cf-richtext-input"
                  value={run.text}
                  aria-label={`${copy.richTextSegmentText} ${String(index + 1)}`}
                  placeholder={copy.richTextSegmentText}
                  onChange={(event) => updateRun(index, { text: event.target.value })}
                />
                <label className="cf-richtext-toggle" title={copy.richTextBold}>
                  <input
                    type="checkbox"
                    checked={run.bold === true}
                    onChange={(event) => updateRun(index, { bold: event.target.checked ? true : undefined })}
                  />
                  <strong>B</strong>
                </label>
                <label className="cf-richtext-toggle" title={copy.richTextItalic}>
                  <input
                    type="checkbox"
                    checked={run.italic === true}
                    onChange={(event) => updateRun(index, { italic: event.target.checked ? true : undefined })}
                  />
                  <em>I</em>
                </label>
                <label className="cf-richtext-toggle" title={copy.richTextUnderline}>
                  <input
                    type="checkbox"
                    checked={run.underline === true}
                    onChange={(event) => updateRun(index, { underline: event.target.checked ? true : undefined })}
                  />
                  <u>U</u>
                </label>
                <label className="cf-richtext-toggle" title={copy.richTextStrike}>
                  <input
                    type="checkbox"
                    checked={run.strike === true}
                    onChange={(event) => updateRun(index, { strike: event.target.checked ? true : undefined })}
                  />
                  <s>S</s>
                </label>
                <input
                  type="color"
                  aria-label={copy.richTextColor}
                  value={run.color ?? '#1e293b'}
                  onChange={(event) => updateRun(index, { color: event.target.value.toUpperCase() })}
                />
                <input
                  type="number"
                  className="cf-richtext-size"
                  aria-label={copy.richTextSize}
                  min={6}
                  max={72}
                  value={run.fontSize ?? ''}
                  placeholder="11"
                  onChange={(event) => {
                    const n = Number(event.target.value);
                    updateRun(index, { fontSize: Number.isFinite(n) && n > 0 ? n : undefined });
                  }}
                />
                <button
                  type="button"
                  className="cf-button cf-button-sm"
                  disabled={runs.length <= 1}
                  onClick={() => removeRun(index)}
                >
                  ×
                </button>
              </div>
            ))}
          </div>

          <button
            type="button"
            className="cf-button cf-button-sm"
            onClick={() => setRuns((current) => [...current, { text: '' }])}
          >
            + {copy.richTextAddSegment}
          </button>
        </div>
        <footer className="cf-dialog-footer">
          {existingCell?.richText !== undefined ? (
            <button type="button" className="cf-button" onClick={clearRich}>
              {copy.richTextClear}
            </button>
          ) : null}
          <button type="button" className="cf-button" onClick={props.onClose}>
            {copy.chartCancel}
          </button>
          <button type="submit" className="cf-button cf-button-primary">
            {copy.chartApply}
          </button>
        </footer>
      </form>
    </div>
  );
}

// ---------------------------------------------------------------------------
// Automation Scripts Dialog
// ---------------------------------------------------------------------------

/** Outcome returned by the sandboxed script runner callback. */
export interface ScriptExecutionOutcome {
  ok: boolean;
  workbook: WorkbookModel;
  logs: readonly string[];
  ops: number;
  durationMs: number;
  error?: string;
}

/** Props of {@link ScriptsDialog}. */
export interface ScriptsDialogProps {
  copy: GridCopy;
  workbook: WorkbookModel;
  onClose(): void;
  onCommit(next: WorkbookModel, notice?: string): void;
  onRunScript(workbook: WorkbookModel, code: string): ScriptExecutionOutcome;
}

const TEMPLATE_SUMMARY = `// Auto summary on column B (rows 2..10)
const sheet = cf.activeSheet();
cf.setValue('A11', 'Total', sheet);
cf.setFormula('B11', 'SUM(B2:B10)', sheet);
cf.setBold('A11:B11', true, sheet);
cf.recalculate();
cf.log('Total =', cf.getValue('B11', sheet));`;

const TEMPLATE_NORMALIZE = `// Uppercase header cells in A1:E1
const headers = cf.getRange('A1:E1')[0] || [];
const cols = ['A', 'B', 'C', 'D', 'E'];
headers.forEach((val, idx) => {
  if (typeof val === 'string' && val.trim() !== '') {
    cf.setValue(cols[idx] + '1', val.trim().toUpperCase());
  }
});
cf.setBold('A1:E1', true);
cf.log('Normalized', headers.length, 'headers');`;

/**
 * Renders the CellForge JavaScript Automation Scripts dialog.
 */
export function ScriptsDialog(props: ScriptsDialogProps): ReactElement {
  useEscapeClose(props.onClose);
  const { copy } = props;
  const scripts = props.workbook.scripts ?? [];

  const [selectedId, setSelectedId] = useState<string | undefined>(scripts[0]?.id);
  const [name, setName] = useState(scripts[0]?.name ?? 'Script 1');
  const [description, setDescription] = useState(scripts[0]?.description ?? '');
  const [code, setCode] = useState(scripts[0]?.code ?? TEMPLATE_SUMMARY);
  const [logs, setLogs] = useState<readonly string[]>([]);
  const [error, setError] = useState<string | undefined>(undefined);
  const [statusLine, setStatusLine] = useState<string | undefined>(undefined);

  const selectScript = (script: AutomationScriptModel): void => {
    setSelectedId(script.id);
    setName(script.name);
    setDescription(script.description ?? '');
    setCode(script.code);
    setError(undefined);
    setStatusLine(undefined);
  };

  const resetNew = (): void => {
    setSelectedId(undefined);
    setName(`Script ${String(scripts.length + 1)}`);
    setDescription('');
    setCode(TEMPLATE_SUMMARY);
    setError(undefined);
    setStatusLine(undefined);
  };

  const saveScript = (): WorkbookModel | undefined => {
    setError(undefined);
    try {
      const next = cloneWorkbook(props.workbook);
      const created = createScript({
        name: name.trim(),
        ...(description.trim() === '' ? {} : { description: description.trim() }),
        code,
        updatedAt: new Date().toISOString(),
      });
      const script: AutomationScriptModel =
        selectedId === undefined ? created : { ...created, id: selectedId };
      upsertScript(next, script);
      setSelectedId(script.id);
      props.onCommit(next);
      return next;
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : String(caught));
      return undefined;
    }
  };

  const runCurrent = (): void => {
    setError(undefined);
    setStatusLine(undefined);
    const saved = saveScript();
    const baseWorkbook = saved ?? props.workbook;
    const outcome = props.onRunScript(baseWorkbook, code);
    setLogs(outcome.logs);
    if (!outcome.ok) {
      setError(outcome.error ?? 'Script execution failed');
      return;
    }
    setStatusLine(`${String(outcome.ops)} op(s) · ${String(outcome.durationMs)} ms`);
    props.onCommit(outcome.workbook);
  };

  const deleteScript = (id: string): void => {
    const next = cloneWorkbook(props.workbook);
    removeScript(next, id);
    if (selectedId === id) resetNew();
    props.onCommit(next);
  };

  return (
    <div className="cf-dialog-backdrop" role="presentation" onClick={props.onClose}>
      <form
        className="cf-dialog cf-dialog-wide"
        role="dialog"
        aria-label={copy.scriptsDialogTitle}
        onClick={(event) => event.stopPropagation()}
        onSubmit={(event) => {
          event.preventDefault();
          runCurrent();
        }}
      >
        <header className="cf-dialog-header">
          <h2>{copy.scriptsDialogTitle}</h2>
        </header>
        <div className="cf-dialog-body">
          <div className="cf-dialog-toolbar">
            <span className="cf-dialog-note">{copy.scriptTemplates} :</span>
            <button
              type="button"
              className="cf-button cf-button-sm"
              onClick={() => setCode(TEMPLATE_SUMMARY)}
            >
              {copy.scriptTemplateSummary}
            </button>
            <button
              type="button"
              className="cf-button cf-button-sm"
              onClick={() => setCode(TEMPLATE_NORMALIZE)}
            >
              {copy.scriptTemplateNormalize}
            </button>
            <button
              type="button"
              className="cf-button cf-button-sm"
              style={{ marginLeft: 'auto' }}
              onClick={resetNew}
            >
              + {copy.scriptNew}
            </button>
          </div>

          <div className="cf-dialog-grid">
            <label className="cf-field">
              <span>{copy.scriptName}</span>
              <input value={name} onChange={(event) => setName(event.target.value)} required />
            </label>
            <label className="cf-field">
              <span>{copy.scriptDescription}</span>
              <input value={description} onChange={(event) => setDescription(event.target.value)} />
            </label>
          </div>

          <label className="cf-field">
            <span>{copy.scriptCode}</span>
            <textarea
              className="cf-code-editor"
              rows={8}
              spellCheck={false}
              value={code}
              onChange={(event) => setCode(event.target.value)}
              required
            />
          </label>

          {logs.length > 0 || statusLine !== undefined ? (
            <div className="cf-dialog-section">
              <h3>
                {copy.scriptOutput}
                {statusLine === undefined ? '' : ` — ${statusLine}`}
              </h3>
              <pre className="cf-script-console" role="status">
                {logs.length > 0 ? logs.join('\n') : statusLine}
              </pre>
            </div>
          ) : null}

          {error === undefined ? null : (
            <p className="cf-dialog-error" role="alert">
              {error}
            </p>
          )}

          <div className="cf-dialog-section">
            <h3>{copy.scriptSavedList}</h3>
            {scripts.length === 0 ? (
              <p className="cf-dialog-note">{copy.dialogEmptyList}</p>
            ) : (
              <div className="cf-dialog-list">
                {scripts.map((script) => (
                  <div key={script.id} className="cf-dialog-item">
                    <div className="cf-dialog-item-info">
                      <strong>{script.name}</strong>
                      {script.description !== undefined ? (
                        <span className="cf-dialog-item-meta">{script.description}</span>
                      ) : null}
                    </div>
                    <div className="cf-dialog-item-actions">
                      <button
                        type="button"
                        className="cf-button cf-button-sm"
                        onClick={() => selectScript(script)}
                      >
                        {copy.open}
                      </button>
                      <button
                        type="button"
                        className="cf-button cf-button-sm"
                        onClick={() => deleteScript(script.id)}
                      >
                        {copy.dialogRemove}
                      </button>
                    </div>
                  </div>
                ))}
              </div>
            )}
          </div>
        </div>
        <footer className="cf-dialog-footer">
          <button type="button" className="cf-button" onClick={props.onClose}>
            {copy.dialogClose}
          </button>
          <button type="button" className="cf-button" onClick={() => void saveScript()}>
            {copy.scriptSave}
          </button>
          <button type="submit" className="cf-button cf-button-primary">
            {copy.scriptRun}
          </button>
        </footer>
      </form>
    </div>
  );
}
