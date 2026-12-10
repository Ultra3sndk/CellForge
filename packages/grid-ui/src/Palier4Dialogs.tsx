/**
 * Palier 4 modal dialogs:
 * - SheetProtectionDialog (lock/unlock worksheet & cell range protection)
 * - PasswordDialog (ECMA-376 AES-256 open/save password prompt)
 * - SlicerDialog (create/remove pivot table slicers)
 * - ThreadedCommentsDialog (modern conversation threads with replies & resolve toggle)
 */

import {
  addSlicer,
  addThreadedComment,
  cloneWorkbook,
  createSlicer,
  createThreadedComment,
  parsePivotSourceRange,
  parseRangeOrCell,
  pivotFieldNames,
  protectSheet,
  removeSlicer,
  removeThreadedComment,
  replyToThreadedComment,
  resolvePivotSourceSheet,
  setRangeLocked,
  setThreadedCommentResolved,
  unprotectSheet,
  type WorkbookModel,
} from '@cellforge/model';
import { useEffect, useMemo, useState, type ReactElement } from 'react';

import type { GridCopy } from './i18n.js';

function useEscapeClose(onClose: () => void): void {
  useEffect(() => {
    const onKey = (event: KeyboardEvent): void => {
      if (event.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [onClose]);
}

// ---------------------------------------------------------------------------
// 1. Sheet Protection Dialog
// ---------------------------------------------------------------------------

/** Props of {@link SheetProtectionDialog}. */
export interface SheetProtectionDialogProps {
  copy: GridCopy;
  workbook: WorkbookModel;
  sheetIndex: number;
  selectionRange: string;
  onClose(): void;
  onCommit(next: WorkbookModel, protectedNow: boolean): void;
}

export function SheetProtectionDialog(props: SheetProtectionDialogProps): ReactElement {
  useEscapeClose(props.onClose);
  const sheet = props.workbook.sheets[props.sheetIndex] ?? props.workbook.sheets[0];
  const current = sheet?.protection;
  const isProtected = current?.sheet === true;

  const [password, setPassword] = useState('');
  const [allowSort, setAllowSort] = useState(current?.allowSort === true);
  const [allowAutoFilter, setAllowAutoFilter] = useState(current?.allowAutoFilter === true);
  const [allowFormatCells, setAllowFormatCells] = useState(current?.allowFormatCells === true);
  const [allowInsertRows, setAllowInsertRows] = useState(current?.allowInsertRows === true);
  const [allowDeleteRows, setAllowDeleteRows] = useState(current?.allowDeleteRows === true);
  const [allowPivotTables, setAllowPivotTables] = useState(current?.allowPivotTables === true);
  const [error, setError] = useState<string | undefined>(undefined);

  const toggleRangeLock = (locked: boolean): void => {
    const parsed = parseRangeOrCell(props.selectionRange || 'A1');
    if (parsed === undefined) return;
    const next = cloneWorkbook(props.workbook);
    const target = next.sheets[props.sheetIndex] ?? next.sheets[0];
    if (target === undefined) return;
    setRangeLocked(next, target, parsed, locked);
    props.onCommit(next, target.protection?.sheet === true);
  };

  const applyProtection = (): void => {
    setError(undefined);
    const next = cloneWorkbook(props.workbook);
    const target = next.sheets[props.sheetIndex] ?? next.sheets[0];
    if (target === undefined) return;
    if (isProtected) {
      if (!unprotectSheet(target, password)) {
        setError(props.copy.protectionWrongPassword);
        return;
      }
      props.onCommit(next, false);
      props.onClose();
      return;
    }
    protectSheet(target, {
      ...(password.length > 0 ? { password } : {}),
      allowSort,
      allowAutoFilter,
      allowFormatCells,
      allowInsertRows,
      allowDeleteRows,
      allowPivotTables,
    });
    props.onCommit(next, true);
    props.onClose();
  };

  return (
    <div className="cf-dialog-backdrop" role="presentation" onClick={props.onClose}>
      <div
        className="cf-dialog"
        role="dialog"
        aria-modal="true"
        aria-label={props.copy.protectionTitle}
        onClick={(e) => e.stopPropagation()}
      >
        <div className="cf-dialog-header">
          <h2>
            {props.copy.protectionTitle}
            {isProtected ? <span className="cf-badge-pill"> {props.copy.protectionActiveBadge}</span> : null}
          </h2>
          <button type="button" className="cf-strip-close" onClick={props.onClose} aria-label={props.copy.dialogClose}>
            ×
          </button>
        </div>
        <div className="cf-dialog-body">
          <label className="cf-field">
            <span>{props.copy.protectionPassword}</span>
            <input
              type="password"
              value={password}
              onChange={(e) => setPassword(e.target.value)}
              autoComplete="off"
            />
          </label>
          <p className="cf-dialog-note">{props.copy.protectionPasswordHint}</p>

          {!isProtected ? (
            <div className="cf-dialog-grid">
              <label className="cf-field cf-field-inline">
                <input type="checkbox" checked={allowSort} onChange={(e) => setAllowSort(e.target.checked)} />
                <span>{props.copy.protectionAllowSort}</span>
              </label>
              <label className="cf-field cf-field-inline">
                <input
                  type="checkbox"
                  checked={allowAutoFilter}
                  onChange={(e) => setAllowAutoFilter(e.target.checked)}
                />
                <span>{props.copy.protectionAllowAutoFilter}</span>
              </label>
              <label className="cf-field cf-field-inline">
                <input
                  type="checkbox"
                  checked={allowFormatCells}
                  onChange={(e) => setAllowFormatCells(e.target.checked)}
                />
                <span>{props.copy.protectionAllowFormatCells}</span>
              </label>
              <label className="cf-field cf-field-inline">
                <input
                  type="checkbox"
                  checked={allowInsertRows}
                  onChange={(e) => setAllowInsertRows(e.target.checked)}
                />
                <span>{props.copy.protectionAllowInsertRows}</span>
              </label>
              <label className="cf-field cf-field-inline">
                <input
                  type="checkbox"
                  checked={allowDeleteRows}
                  onChange={(e) => setAllowDeleteRows(e.target.checked)}
                />
                <span>{props.copy.protectionAllowDeleteRows}</span>
              </label>
              <label className="cf-field cf-field-inline">
                <input
                  type="checkbox"
                  checked={allowPivotTables}
                  onChange={(e) => setAllowPivotTables(e.target.checked)}
                />
                <span>{props.copy.protectionAllowPivot}</span>
              </label>
            </div>
          ) : null}

          <div className="cf-dialog-item-actions">
            <button type="button" className="cf-button cf-button-sm" onClick={() => toggleRangeLock(false)}>
              {props.copy.protectionUnlockCells} ({props.selectionRange || 'A1'})
            </button>
            <button type="button" className="cf-button cf-button-sm" onClick={() => toggleRangeLock(true)}>
              {props.copy.protectionLockCells} ({props.selectionRange || 'A1'})
            </button>
          </div>

          {error === undefined ? null : <p className="cf-dialog-error">{error}</p>}
        </div>
        <div className="cf-dialog-footer">
          <button type="button" className="cf-button" onClick={props.onClose}>
            {props.copy.dialogClose}
          </button>
          <button type="button" className="cf-button cf-button-primary" onClick={applyProtection}>
            {isProtected ? props.copy.protectionDisable : props.copy.protectionEnable}
          </button>
        </div>
      </div>
    </div>
  );
}

// ---------------------------------------------------------------------------
// 2. Password Dialog (Open / Save AES-256 Encrypted `.xlsx`)
// ---------------------------------------------------------------------------

/** Props of {@link PasswordDialog}. */
export interface PasswordDialogProps {
  copy: GridCopy;
  mode: 'open' | 'save';
  fileName?: string;
  errorMessage?: string;
  onCancel(): void;
  onSubmit(password: string): void;
}

export function PasswordDialog(props: PasswordDialogProps): ReactElement {
  useEscapeClose(props.onCancel);
  const [password, setPassword] = useState('');
  const [confirm, setConfirm] = useState('');
  const [localError, setLocalError] = useState<string | undefined>(undefined);

  const submit = (): void => {
    setLocalError(undefined);
    if (password.length === 0) {
      setLocalError(props.copy.passwordFieldLabel);
      return;
    }
    if (props.mode === 'save' && password !== confirm) {
      setLocalError(props.copy.passwordMismatch);
      return;
    }
    props.onSubmit(password);
  };

  const title = props.mode === 'open' ? props.copy.passwordOpenTitle : props.copy.passwordSaveTitle;
  const prompt = props.mode === 'open' ? props.copy.passwordOpenPrompt : props.copy.passwordSavePrompt;
  const shownError = localError ?? props.errorMessage;

  return (
    <div className="cf-dialog-backdrop" role="presentation" onClick={props.onCancel}>
      <div
        className="cf-dialog cf-dialog-sm"
        role="dialog"
        aria-modal="true"
        aria-label={title}
        onClick={(e) => e.stopPropagation()}
      >
        <div className="cf-dialog-header">
          <h2>{title}</h2>
          <button type="button" className="cf-strip-close" onClick={props.onCancel} aria-label={props.copy.dialogClose}>
            ×
          </button>
        </div>
        <div className="cf-dialog-body">
          <p className="cf-dialog-note">
            {prompt}
            {props.fileName !== undefined && props.fileName !== '' ? ` (${props.fileName})` : ''}
          </p>
          <label className="cf-field">
            <span>{props.copy.passwordFieldLabel}</span>
            <input
              type="password"
              value={password}
              autoFocus
              onChange={(e) => setPassword(e.target.value)}
              onKeyDown={(e) => {
                if (e.key === 'Enter' && props.mode === 'open') submit();
              }}
            />
          </label>
          {props.mode === 'save' ? (
            <label className="cf-field">
              <span>{props.copy.passwordConfirmLabel}</span>
              <input
                type="password"
                value={confirm}
                onChange={(e) => setConfirm(e.target.value)}
                onKeyDown={(e) => {
                  if (e.key === 'Enter') submit();
                }}
              />
            </label>
          ) : null}
          {shownError === undefined ? null : <p className="cf-dialog-error">{shownError}</p>}
        </div>
        <div className="cf-dialog-footer">
          <button type="button" className="cf-button" onClick={props.onCancel}>
            {props.copy.chartCancel}
          </button>
          <button type="button" className="cf-button cf-button-primary" onClick={submit}>
            {props.mode === 'open' ? props.copy.passwordSubmitOpen : props.copy.passwordSubmitSave}
          </button>
        </div>
      </div>
    </div>
  );
}

// ---------------------------------------------------------------------------
// 3. Pivot Slicer Dialog
// ---------------------------------------------------------------------------

/** Props of {@link SlicerDialog}. */
export interface SlicerDialogProps {
  copy: GridCopy;
  workbook: WorkbookModel;
  sheetIndex: number;
  onClose(): void;
  onCommit(next: WorkbookModel, addedName?: string): void;
}

export function SlicerDialog(props: SlicerDialogProps): ReactElement {
  useEscapeClose(props.onClose);
  const sheet = props.workbook.sheets[props.sheetIndex] ?? props.workbook.sheets[0];

  const allPivots = useMemo(() => {
    const out: Array<{ sheetIndex: number; sheetName: string; id: string; name: string; fields: string[] }> = [];
    props.workbook.sheets.forEach((s, idx) => {
      for (const p of s.pivots ?? []) {
        if (!p.editable) continue;
        const srcSheet = resolvePivotSourceSheet(props.workbook, p, s);
        const srcRange = parsePivotSourceRange(p.sourceRef);
        const fields = srcSheet !== undefined && srcRange !== undefined ? pivotFieldNames(srcSheet, srcRange) : [];
        out.push({ sheetIndex: idx, sheetName: s.name, id: p.id, name: p.name, fields });
      }
    });
    return out;
  }, [props.workbook]);

  const [pivotId, setPivotId] = useState(allPivots[0]?.id ?? '');
  const selectedPivot = allPivots.find((p) => p.id === pivotId) ?? allPivots[0];
  const [field, setField] = useState(selectedPivot?.fields[0] ?? '');
  const [caption, setCaption] = useState('');
  const [columns, setColumns] = useState(1);
  const [error, setError] = useState<string | undefined>(undefined);

  useEffect(() => {
    if (selectedPivot !== undefined && !selectedPivot.fields.includes(field)) {
      setField(selectedPivot.fields[0] ?? '');
    }
  }, [field, selectedPivot]);

  const existingSlicers = sheet?.slicers ?? [];

  const handleInsert = (): void => {
    setError(undefined);
    if (selectedPivot === undefined || field === '' || sheet === undefined) return;
    try {
      const next = cloneWorkbook(props.workbook);
      const target = next.sheets[props.sheetIndex] ?? next.sheets[0];
      if (target === undefined) return;
      const slicer = createSlicer(next, target, {
        pivotId: selectedPivot.id,
        field,
        ...(caption.trim() === '' ? {} : { name: caption.trim() }),
        columns,
      });
      addSlicer(target, slicer);
      props.onCommit(next, slicer.name);
      setCaption('');
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : String(caught));
    }
  };

  const handleRemove = (slicerId: string): void => {
    const next = cloneWorkbook(props.workbook);
    const target = next.sheets[props.sheetIndex] ?? next.sheets[0];
    if (target === undefined) return;
    if (removeSlicer(next, target, slicerId)) {
      props.onCommit(next);
    }
  };

  return (
    <div className="cf-dialog-backdrop" role="presentation" onClick={props.onClose}>
      <div
        className="cf-dialog"
        role="dialog"
        aria-modal="true"
        aria-label={props.copy.slicerDialogTitle}
        onClick={(e) => e.stopPropagation()}
      >
        <div className="cf-dialog-header">
          <h2>{props.copy.slicerDialogTitle}</h2>
          <button type="button" className="cf-strip-close" onClick={props.onClose} aria-label={props.copy.dialogClose}>
            ×
          </button>
        </div>
        <div className="cf-dialog-body">
          {allPivots.length === 0 ? (
            <p className="cf-dialog-note">{props.copy.slicerNoPivot}</p>
          ) : (
            <>
              <div className="cf-dialog-grid">
                <label className="cf-field">
                  <span>{props.copy.slicerPivotSelect}</span>
                  <select value={selectedPivot?.id ?? ''} onChange={(e) => setPivotId(e.target.value)}>
                    {allPivots.map((p) => (
                      <option key={p.id} value={p.id}>
                        {p.name} ({p.sheetName})
                      </option>
                    ))}
                  </select>
                </label>
                <label className="cf-field">
                  <span>{props.copy.slicerFieldSelect}</span>
                  <select value={field} onChange={(e) => setField(e.target.value)}>
                    {(selectedPivot?.fields ?? []).map((f) => (
                      <option key={f} value={f}>
                        {f}
                      </option>
                    ))}
                  </select>
                </label>
                <label className="cf-field">
                  <span>{props.copy.slicerNameLabel}</span>
                  <input value={caption} placeholder={field} onChange={(e) => setCaption(e.target.value)} />
                </label>
                <label className="cf-field">
                  <span>{props.copy.slicerColumnsLabel}</span>
                  <input
                    type="number"
                    min={1}
                    max={4}
                    value={columns}
                    onChange={(e) => setColumns(Math.max(1, Math.min(4, Number(e.target.value) || 1)))}
                  />
                </label>
              </div>
              {error === undefined ? null : <p className="cf-dialog-error">{error}</p>}
              <div className="cf-dialog-item-actions">
                <button type="button" className="cf-button cf-button-primary" onClick={handleInsert}>
                  {props.copy.slicerAdd}
                </button>
              </div>
            </>
          )}

          <section className="cf-dialog-section">
            <h3>{props.copy.slicerExisting}</h3>
            {existingSlicers.length === 0 ? (
              <p className="cf-dialog-note">{props.copy.dialogEmptyList}</p>
            ) : (
              <div className="cf-dialog-list">
                {existingSlicers.map((s) => (
                  <div key={s.id} className="cf-dialog-item">
                    <div className="cf-dialog-item-info">
                      <strong>{s.name}</strong>
                      <span className="cf-dialog-item-meta">
                        {s.field} ({s.selectedValues === undefined ? props.copy.slicerAllValues : s.selectedValues.join(', ')})
                      </span>
                    </div>
                    <button type="button" className="cf-button cf-button-sm" onClick={() => handleRemove(s.id)}>
                      {props.copy.dialogRemove}
                    </button>
                  </div>
                ))}
              </div>
            )}
          </section>
        </div>
        <div className="cf-dialog-footer">
          <button type="button" className="cf-button" onClick={props.onClose}>
            {props.copy.dialogClose}
          </button>
        </div>
      </div>
    </div>
  );
}

// ---------------------------------------------------------------------------
// 4. Threaded Comments Dialog
// ---------------------------------------------------------------------------

/** Props of {@link ThreadedCommentsDialog}. */
export interface ThreadedCommentsDialogProps {
  copy: GridCopy;
  workbook: WorkbookModel;
  sheetIndex: number;
  initialCell: string;
  onClose(): void;
  onCommit(next: WorkbookModel): void;
}

export function ThreadedCommentsDialog(props: ThreadedCommentsDialogProps): ReactElement {
  useEscapeClose(props.onClose);
  const sheet = props.workbook.sheets[props.sheetIndex] ?? props.workbook.sheets[0];
  const threads = sheet?.threadedComments ?? [];

  const [cell, setCell] = useState((props.initialCell || 'A1').split(':')[0]!.replace(/\$/g, '').toUpperCase());
  const [author, setAuthor] = useState('CellForge');
  const [message, setMessage] = useState('');
  const [replyDrafts, setReplyDrafts] = useState<Record<string, string>>({});
  const [error, setError] = useState<string | undefined>(undefined);

  const startThread = (): void => {
    setError(undefined);
    try {
      const next = cloneWorkbook(props.workbook);
      const target = next.sheets[props.sheetIndex] ?? next.sheets[0];
      if (target === undefined) return;
      const thread = createThreadedComment({
        cell: cell.trim().toUpperCase(),
        author: author.trim() || 'CellForge',
        text: message.trim(),
      });
      addThreadedComment(target, thread);
      props.onCommit(next);
      setMessage('');
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : String(caught));
    }
  };

  const postReply = (threadId: string): void => {
    const text = (replyDrafts[threadId] ?? '').trim();
    if (text === '') return;
    const next = cloneWorkbook(props.workbook);
    const target = next.sheets[props.sheetIndex] ?? next.sheets[0];
    if (target === undefined) return;
    replyToThreadedComment(target, threadId, { author: author.trim() || 'CellForge', text });
    props.onCommit(next);
    setReplyDrafts((prev) => ({ ...prev, [threadId]: '' }));
  };

  const toggleResolved = (threadId: string, resolved: boolean): void => {
    const next = cloneWorkbook(props.workbook);
    const target = next.sheets[props.sheetIndex] ?? next.sheets[0];
    if (target === undefined) return;
    setThreadedCommentResolved(target, threadId, resolved);
    props.onCommit(next);
  };

  const deleteThread = (threadId: string): void => {
    const next = cloneWorkbook(props.workbook);
    const target = next.sheets[props.sheetIndex] ?? next.sheets[0];
    if (target === undefined) return;
    removeThreadedComment(target, threadId);
    props.onCommit(next);
  };

  return (
    <div className="cf-dialog-backdrop" role="presentation" onClick={props.onClose}>
      <div
        className="cf-dialog cf-dialog-wide"
        role="dialog"
        aria-modal="true"
        aria-label={props.copy.threadedDialogTitle}
        onClick={(e) => e.stopPropagation()}
      >
        <div className="cf-dialog-header">
          <h2>{props.copy.threadedDialogTitle}</h2>
          <button type="button" className="cf-strip-close" onClick={props.onClose} aria-label={props.copy.dialogClose}>
            ×
          </button>
        </div>
        <div className="cf-dialog-body">
          <div className="cf-dialog-grid">
            <label className="cf-field">
              <span>{props.copy.threadedCellLabel}</span>
              <input value={cell} onChange={(e) => setCell(e.target.value)} spellCheck={false} />
            </label>
            <label className="cf-field">
              <span>{props.copy.threadedAuthorLabel}</span>
              <input value={author} onChange={(e) => setAuthor(e.target.value)} />
            </label>
          </div>
          <label className="cf-field">
            <span>{props.copy.threadedMessageLabel}</span>
            <textarea rows={2} value={message} onChange={(e) => setMessage(e.target.value)} />
          </label>
          {error === undefined ? null : <p className="cf-dialog-error">{error}</p>}
          <div className="cf-dialog-item-actions">
            <button type="button" className="cf-button cf-button-primary" onClick={startThread}>
              {props.copy.threadedStartButton}
            </button>
          </div>

          <section className="cf-dialog-section">
            {threads.length === 0 ? (
              <p className="cf-dialog-note">{props.copy.threadedEmpty}</p>
            ) : (
              <div className="cf-dialog-list">
                {threads.map((thread) => (
                  <article
                    key={thread.id}
                    className={`cf-thread-card${thread.resolved === true ? ' cf-thread-resolved' : ''}`}
                  >
                    <header className="cf-thread-header">
                      <div>
                        <strong>{thread.cell}</strong> · <span>{thread.author}</span>
                        {thread.resolved === true ? (
                          <span className="cf-badge-pill"> {props.copy.threadedResolvedBadge}</span>
                        ) : null}
                      </div>
                      <div className="cf-dialog-item-actions">
                        <button
                          type="button"
                          className="cf-button cf-button-sm"
                          onClick={() => toggleResolved(thread.id, thread.resolved !== true)}
                        >
                          {thread.resolved === true ? props.copy.threadedReopen : props.copy.threadedResolve}
                        </button>
                        <button
                          type="button"
                          className="cf-button cf-button-sm"
                          onClick={() => deleteThread(thread.id)}
                        >
                          {props.copy.dialogRemove}
                        </button>
                      </div>
                    </header>
                    <p className="cf-thread-text">{thread.text}</p>
                    {thread.replies.length > 0 ? (
                      <div className="cf-thread-replies">
                        {thread.replies.map((reply) => (
                          <div key={reply.id} className="cf-thread-reply">
                            <strong>{reply.author}:</strong> {reply.text}
                          </div>
                        ))}
                      </div>
                    ) : null}
                    <div className="cf-thread-reply-box">
                      <input
                        value={replyDrafts[thread.id] ?? ''}
                        placeholder={props.copy.threadedReplyPlaceholder}
                        onChange={(e) => setReplyDrafts((prev) => ({ ...prev, [thread.id]: e.target.value }))}
                        onKeyDown={(e) => {
                          if (e.key === 'Enter') postReply(thread.id);
                        }}
                      />
                      <button
                        type="button"
                        className="cf-button cf-button-sm"
                        onClick={() => postReply(thread.id)}
                      >
                        {props.copy.threadedReplyButton}
                      </button>
                    </div>
                  </article>
                ))}
              </div>
            )}
          </section>
        </div>
        <div className="cf-dialog-footer">
          <button type="button" className="cf-button" onClick={props.onClose}>
            {props.copy.dialogClose}
          </button>
        </div>
      </div>
    </div>
  );
}
