/**
 * Sheet object dialogs: Structured Tables, Cell Notes/Comments, Drawings (Shapes & Images),
 * and Pivot Tables.
 */

import {
  DEFAULT_TABLE_STYLE,
  DRAWING_SHAPE_PRESETS,
  addDrawing,
  addPivot,
  cloneWorkbook,
  createImage,
  createPivotTable,
  createShape,
  getComment,
  insertTable,
  listComments,
  listDrawings,
  parseRange,
  pivotFieldNames,
  refreshPivot,
  removeCommentAt,
  removeDrawing,
  removePivot,
  removeTable,
  setComment,
  setTableTotals,
  uniqueTableName,
  type DrawingShapePreset,
  type PivotAggregation,
  type WorkbookModel,
} from '@cellforge/model';
import { useEffect, useMemo, useRef, useState, type ReactElement } from 'react';

import type { GridCopy } from './i18n.js';

const TABLE_STYLES = [
  'TableStyleMedium2',
  'TableStyleMedium9',
  'TableStyleLight9',
  'TableStyleLight15',
  'TableStyleDark2',
] as const;

const PIVOT_AGGREGATIONS: readonly PivotAggregation[] = ['sum', 'count', 'average', 'min', 'max', 'countNums'];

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

/** Props of {@link TableDialog}. */
export interface TableDialogProps {
  copy: GridCopy;
  workbook: WorkbookModel;
  sheetIndex: number;
  initialRange: string;
  onClose(): void;
  onCommit(next: WorkbookModel): void;
}

/**
 * Renders the Structured Table creation and management dialog.
 */
export function TableDialog(props: TableDialogProps): ReactElement {
  useEscapeClose(props.onClose);
  const sheet = props.workbook.sheets[props.sheetIndex] ?? props.workbook.sheets[0];
  const [name, setName] = useState(() => uniqueTableName(props.workbook));
  const [range, setRange] = useState(props.initialRange || 'A1:C5');
  const [styleName, setStyleName] = useState<string>(DEFAULT_TABLE_STYLE);
  const [headerRow, setHeaderRow] = useState(true);
  const [totalsRow, setTotalsRow] = useState(false);
  const [showRowStripes, setShowRowStripes] = useState(true);
  const [error, setError] = useState<string | undefined>(undefined);

  const tables = sheet?.tables ?? [];

  const create = (): void => {
    setError(undefined);
    try {
      const next = cloneWorkbook(props.workbook);
      const target = next.sheets[props.sheetIndex] ?? next.sheets[0];
      if (target === undefined) return;
      insertTable(next, target, {
        range: range.trim(),
        ...(name.trim() === '' ? {} : { name: name.trim() }),
        headerRow,
        totalsRow,
        styleName,
        showRowStripes,
      });
      props.onCommit(next);
      props.onClose();
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : String(caught));
    }
  };

  const toggleTotals = (tableId: string): void => {
    setError(undefined);
    try {
      const next = cloneWorkbook(props.workbook);
      const target = next.sheets[props.sheetIndex] ?? next.sheets[0];
      const found = target?.tables?.find((entry) => entry.id === tableId);
      if (target === undefined || found === undefined) return;
      setTableTotals(target, found, !found.totalsRow);
      props.onCommit(next);
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : String(caught));
    }
  };

  const drop = (tableId: string): void => {
    setError(undefined);
    const next = cloneWorkbook(props.workbook);
    const target = next.sheets[props.sheetIndex] ?? next.sheets[0];
    if (target === undefined) return;
    if (removeTable(target, tableId)) props.onCommit(next);
  };

  return (
    <div className="cf-dialog-backdrop" role="presentation" onClick={props.onClose}>
      <form
        className="cf-dialog cf-dialog-wide"
        role="dialog"
        aria-label={props.copy.tableDialogTitle}
        onClick={(event) => event.stopPropagation()}
        onSubmit={(event) => {
          event.preventDefault();
          create();
        }}
      >
        <header className="cf-dialog-header">
          <h2>{props.copy.tableDialogTitle}</h2>
        </header>
        <div className="cf-dialog-body">
          <div className="cf-dialog-grid">
            <label className="cf-field">
              <span>{props.copy.tableName}</span>
              <input value={name} onChange={(event) => setName(event.target.value)} />
            </label>
            <label className="cf-field">
              <span>{props.copy.tableRange}</span>
              <input value={range} onChange={(event) => setRange(event.target.value)} required />
            </label>
          </div>
          <label className="cf-field">
            <span>{props.copy.tableStyle}</span>
            <select value={styleName} onChange={(event) => setStyleName(event.target.value)}>
              {TABLE_STYLES.map((style) => (
                <option key={style} value={style}>
                  {style}
                </option>
              ))}
            </select>
          </label>
          <div className="cf-dialog-grid">
            <label className="cf-field cf-field-inline">
              <input type="checkbox" checked={headerRow} onChange={(event) => setHeaderRow(event.target.checked)} />
              <span>{props.copy.tableHeaderRow}</span>
            </label>
            <label className="cf-field cf-field-inline">
              <input type="checkbox" checked={totalsRow} onChange={(event) => setTotalsRow(event.target.checked)} />
              <span>{props.copy.tableTotalsRow}</span>
            </label>
          </div>
          <label className="cf-field cf-field-inline">
            <input
              type="checkbox"
              checked={showRowStripes}
              onChange={(event) => setShowRowStripes(event.target.checked)}
            />
            <span>{props.copy.tableRowStripes}</span>
          </label>

          <div className="cf-dialog-section">
            <h3>{props.copy.tableExisting}</h3>
            {tables.length === 0 ? (
              <p className="cf-dialog-note">{props.copy.dialogEmptyList}</p>
            ) : (
              <div className="cf-dialog-list">
                {tables.map((table) => (
                  <div key={table.id} className="cf-dialog-item">
                    <div className="cf-dialog-item-info">
                      <strong>{table.name}</strong>
                      <span className="cf-dialog-item-meta">
                        {table.ref} ({table.columns.length} col.)
                      </span>
                    </div>
                    <div className="cf-dialog-item-actions">
                      <button
                        type="button"
                        className="cf-button cf-button-sm"
                        onClick={() => toggleTotals(table.id)}
                      >
                        {props.copy.tableToggleTotals}
                      </button>
                      <button type="button" className="cf-button cf-button-sm" onClick={() => drop(table.id)}>
                        {props.copy.dialogRemove}
                      </button>
                    </div>
                  </div>
                ))}
              </div>
            )}
          </div>

          {error === undefined ? null : (
            <p className="cf-dialog-error" role="alert">
              {error}
            </p>
          )}
        </div>
        <footer className="cf-dialog-footer">
          <button type="button" className="cf-button" onClick={props.onClose}>
            {props.copy.dialogClose}
          </button>
          <button type="submit" className="cf-button cf-button-primary">
            {props.copy.tableCreate}
          </button>
        </footer>
      </form>
    </div>
  );
}

/** Props of {@link CommentDialog}. */
export interface CommentDialogProps {
  copy: GridCopy;
  workbook: WorkbookModel;
  sheetIndex: number;
  initialCell: string;
  onClose(): void;
  onCommit(next: WorkbookModel): void;
}

/**
 * Renders the Cell Note / Comment editor and sheet notes list dialog.
 */
export function CommentDialog(props: CommentDialogProps): ReactElement {
  useEscapeClose(props.onClose);
  const sheet = props.workbook.sheets[props.sheetIndex] ?? props.workbook.sheets[0];
  const firstCell = (props.initialCell.split(':')[0] || 'A1').replace(/\$/g, '');
  const initialNote = useMemo(() => {
    if (sheet === undefined) return undefined;
    try {
      return getComment(sheet, firstCell);
    } catch {
      return undefined;
    }
  }, [sheet, firstCell]);

  const [cellRef, setCellRef] = useState(firstCell);
  const [author, setAuthor] = useState(initialNote?.author ?? '');
  const [text, setText] = useState(initialNote?.text ?? '');
  const [visible, setVisible] = useState(initialNote?.visible === true);
  const [error, setError] = useState<string | undefined>(undefined);

  const notes = useMemo(() => (sheet === undefined ? [] : listComments(sheet)), [sheet]);

  const saveNote = (): void => {
    setError(undefined);
    try {
      const next = cloneWorkbook(props.workbook);
      const target = next.sheets[props.sheetIndex] ?? next.sheets[0];
      if (target === undefined) return;
      setComment(target, cellRef.trim(), text, {
        ...(author.trim() === '' ? {} : { author: author.trim() }),
        visible,
      });
      props.onCommit(next);
      props.onClose();
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : String(caught));
    }
  };

  const removeNote = (ref: string): void => {
    const next = cloneWorkbook(props.workbook);
    const target = next.sheets[props.sheetIndex] ?? next.sheets[0];
    if (target === undefined) return;
    if (removeCommentAt(target, ref)) props.onCommit(next);
  };

  return (
    <div className="cf-dialog-backdrop" role="presentation" onClick={props.onClose}>
      <form
        className="cf-dialog cf-dialog-wide"
        role="dialog"
        aria-label={props.copy.commentDialogTitle}
        onClick={(event) => event.stopPropagation()}
        onSubmit={(event) => {
          event.preventDefault();
          saveNote();
        }}
      >
        <header className="cf-dialog-header">
          <h2>{props.copy.commentDialogTitle}</h2>
        </header>
        <div className="cf-dialog-body">
          <div className="cf-dialog-grid">
            <label className="cf-field">
              <span>{props.copy.commentCell}</span>
              <input value={cellRef} onChange={(event) => setCellRef(event.target.value)} required />
            </label>
            <label className="cf-field">
              <span>{props.copy.commentAuthor}</span>
              <input value={author} onChange={(event) => setAuthor(event.target.value)} />
            </label>
          </div>
          <label className="cf-field">
            <span>{props.copy.commentText}</span>
            <textarea
              className="cf-textarea"
              value={text}
              onChange={(event) => setText(event.target.value)}
              required
            />
          </label>
          <label className="cf-field cf-field-inline">
            <input type="checkbox" checked={visible} onChange={(event) => setVisible(event.target.checked)} />
            <span>{props.copy.commentVisible}</span>
          </label>

          <div className="cf-dialog-section">
            <h3>{props.copy.commentExisting}</h3>
            {notes.length === 0 ? (
              <p className="cf-dialog-note">{props.copy.dialogEmptyList}</p>
            ) : (
              <div className="cf-dialog-list">
                {notes.map((note) => (
                  <div key={note.id} className="cf-dialog-item">
                    <div className="cf-dialog-item-info">
                      <strong>
                        {note.ref}
                        {note.author === undefined ? '' : ` — ${note.author}`}
                      </strong>
                      <span className="cf-dialog-item-meta">{note.text}</span>
                    </div>
                    <div className="cf-dialog-item-actions">
                      <button
                        type="button"
                        className="cf-button cf-button-sm"
                        onClick={() => removeNote(note.ref)}
                      >
                        {props.copy.dialogRemove}
                      </button>
                    </div>
                  </div>
                ))}
              </div>
            )}
          </div>

          {error === undefined ? null : (
            <p className="cf-dialog-error" role="alert">
              {error}
            </p>
          )}
        </div>
        <footer className="cf-dialog-footer">
          <button type="button" className="cf-button" onClick={props.onClose}>
            {props.copy.dialogClose}
          </button>
          <button type="submit" className="cf-button cf-button-primary">
            {props.copy.commentSave}
          </button>
        </footer>
      </form>
    </div>
  );
}

/** Picture returned by the host's native open dialog. */
export interface PickedImageFile {
  name: string;
  bytes: Uint8Array;
}

/** Props of {@link DrawingDialog}. */
export interface DrawingDialogProps {
  copy: GridCopy;
  workbook: WorkbookModel;
  sheetIndex: number;
  initialCell: string;
  onClose(): void;
  onPickImage?(): Promise<PickedImageFile | null>;
  onCommit(next: WorkbookModel): void;
}

/**
 * Renders the Shapes & Images insertion and management dialog.
 */
export function DrawingDialog(props: DrawingDialogProps): ReactElement {
  useEscapeClose(props.onClose);
  const sheet = props.workbook.sheets[props.sheetIndex] ?? props.workbook.sheets[0];
  const firstCell = (props.initialCell.split(':')[0] || 'B2').replace(/\$/g, '');

  const [tab, setTab] = useState<'shape' | 'image'>('shape');
  const [anchorCell, setAnchorCell] = useState(firstCell);
  const [preset, setPreset] = useState<DrawingShapePreset>('roundRect');
  const [fillColor, setFillColor] = useState('#1F6FEB');
  const [shapeText, setShapeText] = useState('');
  const [pickedImage, setPickedImage] = useState<PickedImageFile | null>(null);
  const [error, setError] = useState<string | undefined>(undefined);

  const drawings = useMemo(() => (sheet === undefined ? [] : listDrawings(sheet)), [sheet]);

  const chooseImage = async (): Promise<void> => {
    setError(undefined);
    if (props.onPickImage === undefined) return;
    try {
      const picked = await props.onPickImage();
      if (picked !== null) setPickedImage(picked);
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : String(caught));
    }
  };

  const insert = (): void => {
    setError(undefined);
    try {
      const next = cloneWorkbook(props.workbook);
      const target = next.sheets[props.sheetIndex] ?? next.sheets[0];
      if (target === undefined) return;
      if (tab === 'shape') {
        const shape = createShape(target, {
          preset,
          at: anchorCell.trim(),
          fill: fillColor,
          ...(shapeText.trim() === '' ? {} : { text: shapeText }),
        });
        addDrawing(target, shape);
      } else {
        if (pickedImage === null) throw new Error('Choose an image first');
        const image = createImage(target, {
          data: pickedImage.bytes,
          at: anchorCell.trim(),
          name: pickedImage.name,
        });
        addDrawing(target, image);
      }
      props.onCommit(next);
      props.onClose();
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : String(caught));
    }
  };

  const drop = (drawingId: string): void => {
    const next = cloneWorkbook(props.workbook);
    const target = next.sheets[props.sheetIndex] ?? next.sheets[0];
    if (target === undefined) return;
    if (removeDrawing(target, drawingId)) props.onCommit(next);
  };

  return (
    <div className="cf-dialog-backdrop" role="presentation" onClick={props.onClose}>
      <form
        className="cf-dialog cf-dialog-wide"
        role="dialog"
        aria-label={props.copy.drawingDialogTitle}
        onClick={(event) => event.stopPropagation()}
        onSubmit={(event) => {
          event.preventDefault();
          insert();
        }}
      >
        <header className="cf-dialog-header">
          <h2>{props.copy.drawingDialogTitle}</h2>
        </header>
        <div className="cf-dialog-body">
          <div className="cf-dialog-tabs">
            <button
              type="button"
              className={`cf-tab${tab === 'shape' ? ' cf-tab-active' : ''}`}
              onClick={() => setTab('shape')}
            >
              {props.copy.drawingTabShape}
            </button>
            <button
              type="button"
              className={`cf-tab${tab === 'image' ? ' cf-tab-active' : ''}`}
              onClick={() => setTab('image')}
            >
              {props.copy.drawingTabImage}
            </button>
          </div>

          <label className="cf-field">
            <span>{props.copy.drawingAnchorCell}</span>
            <input value={anchorCell} onChange={(event) => setAnchorCell(event.target.value)} required />
          </label>

          {tab === 'shape' ? (
            <>
              <div className="cf-dialog-grid">
                <label className="cf-field">
                  <span>{props.copy.drawingPreset}</span>
                  <select
                    value={preset}
                    onChange={(event) => setPreset(event.target.value as DrawingShapePreset)}
                  >
                    {DRAWING_SHAPE_PRESETS.map((item) => (
                      <option key={item} value={item}>
                        {item}
                      </option>
                    ))}
                  </select>
                </label>
                <label className="cf-field">
                  <span>{props.copy.drawingFillColor}</span>
                  <input type="color" value={fillColor} onChange={(event) => setFillColor(event.target.value)} />
                </label>
              </div>
              <label className="cf-field">
                <span>{props.copy.drawingText}</span>
                <input value={shapeText} onChange={(event) => setShapeText(event.target.value)} />
              </label>
            </>
          ) : (
            <div className="cf-field">
              <span>{props.copy.drawingSelectedImage}</span>
              <div className="cf-input-row">
                <input readOnly value={pickedImage?.name ?? ''} />
                <button
                  type="button"
                  className="cf-button"
                  onClick={() => void chooseImage()}
                  disabled={props.onPickImage === undefined}
                >
                  {props.copy.drawingChooseImage}
                </button>
              </div>
            </div>
          )}

          <div className="cf-dialog-section">
            <h3>{props.copy.drawingExisting}</h3>
            {drawings.length === 0 ? (
              <p className="cf-dialog-note">{props.copy.dialogEmptyList}</p>
            ) : (
              <div className="cf-dialog-list">
                {drawings.map((item) => (
                  <div key={item.id} className="cf-dialog-item">
                    <div className="cf-dialog-item-info">
                      <strong>{item.name}</strong>
                      <span className="cf-dialog-item-meta">
                        {item.kind === 'shape' ? item.shape?.preset ?? 'shape' : item.image?.format ?? 'image'}
                      </span>
                    </div>
                    <button type="button" className="cf-button cf-button-sm" onClick={() => drop(item.id)}>
                      {props.copy.dialogRemove}
                    </button>
                  </div>
                ))}
              </div>
            )}
          </div>

          {error === undefined ? null : (
            <p className="cf-dialog-error" role="alert">
              {error}
            </p>
          )}
        </div>
        <footer className="cf-dialog-footer">
          <button type="button" className="cf-button" onClick={props.onClose}>
            {props.copy.dialogClose}
          </button>
          <button
            type="submit"
            className="cf-button cf-button-primary"
            disabled={tab === 'image' && pickedImage === null}
          >
            {props.copy.drawingInsert}
          </button>
        </footer>
      </form>
    </div>
  );
}

/** Props of {@link PivotDialog}. */
export interface PivotDialogProps {
  copy: GridCopy;
  workbook: WorkbookModel;
  sheetIndex: number;
  initialRange: string;
  onClose(): void;
  onCommit(next: WorkbookModel): void;
}

/**
 * Renders the Pivot Table creation, refresh, and removal dialog.
 */
export function PivotDialog(props: PivotDialogProps): ReactElement {
  useEscapeClose(props.onClose);
  const sheet = props.workbook.sheets[props.sheetIndex] ?? props.workbook.sheets[0];
  const [sourceRange, setSourceRange] = useState(props.initialRange || 'A1:C10');
  const [destination, setDestination] = useState('E1');

  const detectedFields = useMemo(() => {
    if (sheet === undefined) return [];
    const parsed = parseRange(sourceRange.trim());
    if (parsed === undefined) return [];
    return pivotFieldNames(sheet, parsed);
  }, [sheet, sourceRange]);

  const [rowField, setRowField] = useState('');
  const [colField, setColField] = useState('');
  const [valueField, setValueField] = useState('');
  const [aggregation, setAggregation] = useState<PivotAggregation>('sum');
  const [error, setError] = useState<string | undefined>(undefined);

  const effectiveRowField = detectedFields.includes(rowField) ? rowField : (detectedFields[0] ?? '');
  const effectiveColField = detectedFields.includes(colField) ? colField : '';
  const effectiveValueField = detectedFields.includes(valueField)
    ? valueField
    : (detectedFields[1] ?? detectedFields[0] ?? '');

  const pivots = sheet?.pivots ?? [];

  const create = (): void => {
    setError(undefined);
    try {
      const next = cloneWorkbook(props.workbook);
      const target = next.sheets[props.sheetIndex] ?? next.sheets[0];
      if (target === undefined) return;
      const pivot = createPivotTable(next, target, {
        sourceRange: sourceRange.trim(),
        location: destination.trim(),
        ...(effectiveRowField === '' ? {} : { rowFields: [effectiveRowField] }),
        ...(effectiveColField === '' ? {} : { colFields: [effectiveColField] }),
        ...(effectiveValueField === ''
          ? {}
          : { dataFields: [{ name: effectiveValueField, aggregation }] }),
      });
      addPivot(target, pivot);
      refreshPivot(next, target, pivot);
      props.onCommit(next);
      props.onClose();
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : String(caught));
    }
  };

  const refreshOne = (pivotId: string): void => {
    setError(undefined);
    try {
      const next = cloneWorkbook(props.workbook);
      const target = next.sheets[props.sheetIndex] ?? next.sheets[0];
      const found = target?.pivots?.find((entry) => entry.id === pivotId);
      if (target === undefined || found === undefined) return;
      refreshPivot(next, target, found);
      props.onCommit(next);
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : String(caught));
    }
  };

  const drop = (pivotId: string): void => {
    const next = cloneWorkbook(props.workbook);
    const target = next.sheets[props.sheetIndex] ?? next.sheets[0];
    if (target === undefined) return;
    if (removePivot(target, pivotId)) props.onCommit(next);
  };

  return (
    <div className="cf-dialog-backdrop" role="presentation" onClick={props.onClose}>
      <form
        className="cf-dialog cf-dialog-wide"
        role="dialog"
        aria-label={props.copy.pivotDialogTitle}
        onClick={(event) => event.stopPropagation()}
        onSubmit={(event) => {
          event.preventDefault();
          create();
        }}
      >
        <header className="cf-dialog-header">
          <h2>{props.copy.pivotDialogTitle}</h2>
        </header>
        <div className="cf-dialog-body">
          <div className="cf-dialog-grid">
            <label className="cf-field">
              <span>{props.copy.pivotSourceRange}</span>
              <input value={sourceRange} onChange={(event) => setSourceRange(event.target.value)} required />
            </label>
            <label className="cf-field">
              <span>{props.copy.pivotDestination}</span>
              <input value={destination} onChange={(event) => setDestination(event.target.value)} required />
            </label>
          </div>

          <div className="cf-dialog-grid">
            <label className="cf-field">
              <span>{props.copy.pivotRowField}</span>
              <select value={effectiveRowField} onChange={(event) => setRowField(event.target.value)}>
                {detectedFields.map((field) => (
                  <option key={field} value={field}>
                    {field}
                  </option>
                ))}
              </select>
            </label>
            <label className="cf-field">
              <span>{props.copy.pivotColField}</span>
              <select value={effectiveColField} onChange={(event) => setColField(event.target.value)}>
                <option value="">{props.copy.pivotNoneOption}</option>
                {detectedFields.map((field) => (
                  <option key={field} value={field}>
                    {field}
                  </option>
                ))}
              </select>
            </label>
          </div>

          <div className="cf-dialog-grid">
            <label className="cf-field">
              <span>{props.copy.pivotValueField}</span>
              <select value={effectiveValueField} onChange={(event) => setValueField(event.target.value)}>
                {detectedFields.map((field) => (
                  <option key={field} value={field}>
                    {field}
                  </option>
                ))}
              </select>
            </label>
            <label className="cf-field">
              <span>{props.copy.pivotAggregation}</span>
              <select
                value={aggregation}
                onChange={(event) => setAggregation(event.target.value as PivotAggregation)}
              >
                {PIVOT_AGGREGATIONS.map((agg) => (
                  <option key={agg} value={agg}>
                    {agg}
                  </option>
                ))}
              </select>
            </label>
          </div>

          <div className="cf-dialog-section">
            <h3>{props.copy.pivotExisting}</h3>
            {pivots.length === 0 ? (
              <p className="cf-dialog-note">{props.copy.dialogEmptyList}</p>
            ) : (
              <div className="cf-dialog-list">
                {pivots.map((pivot) => (
                  <div key={pivot.id} className="cf-dialog-item">
                    <div className="cf-dialog-item-info">
                      <strong>{pivot.name}</strong>
                      <span className="cf-dialog-item-meta">
                        {pivot.sourceRef} → {pivot.location}
                      </span>
                    </div>
                    <div className="cf-dialog-item-actions">
                      {pivot.editable ? (
                        <button
                          type="button"
                          className="cf-button cf-button-sm"
                          onClick={() => refreshOne(pivot.id)}
                        >
                          {props.copy.dialogRefresh}
                        </button>
                      ) : null}
                      <button type="button" className="cf-button cf-button-sm" onClick={() => drop(pivot.id)}>
                        {props.copy.dialogRemove}
                      </button>
                    </div>
                  </div>
                ))}
              </div>
            )}
          </div>

          {error === undefined ? null : (
            <p className="cf-dialog-error" role="alert">
              {error}
            </p>
          )}
        </div>
        <footer className="cf-dialog-footer">
          <button type="button" className="cf-button" onClick={props.onClose}>
            {props.copy.dialogClose}
          </button>
          <button type="submit" className="cf-button cf-button-primary" disabled={detectedFields.length === 0}>
            {props.copy.pivotCreate}
          </button>
        </footer>
      </form>
    </div>
  );
}
