/**
 * The Univer-backed grid.
 *
 * This module is the only place that knows about Univer. It exposes a small
 * handle — load a model, read a model back, undo, redo — so the application
 * shell and the document model never depend on the grid library, which is what
 * keeps a future canvas grid replaceable.
 */

import { CellValueType, LocaleType, type ICellData, type IWorkbookData } from '@univerjs/core';
import { UniverSheetsCorePreset } from '@univerjs/preset-sheets-core';
import PresetSheetsCoreFrFR from '@univerjs/preset-sheets-core/locales/fr-FR';
import PresetSheetsCoreEnUS from '@univerjs/preset-sheets-core/locales/en-US';
import { createUniver, mergeLocales, type FUniver } from '@univerjs/presets';
import '@univerjs/preset-sheets-core/lib/index.css';
import '@univerjs/sheets/facade';
import {
  cloneWorkbook,
  createChart,
  createEmptyWorkbook,
  defaultView3D,
  isCellLocked,
  parseCellKey,
  supportsView3D,
  validateCellInput,
  validationForCell,
  type ChartModel,
  type ChartType,
  type WorkbookModel,
} from '@cellforge/model';
import { useCallback, useEffect, useMemo, useRef, useState, type ReactElement } from 'react';

import { AuditLayer, type AuditArrow } from './AuditLayer.js';
import { chartDataRangeA1, parseChartRange } from './chart-data.js';
import { ChartDialog, type ChartDialogDraft } from './ChartDialog.js';
import { ChartLayer } from './ChartLayer.js';
import { CommentsSparklinesLayer } from './CommentsSparklinesLayer.js';
import { DrawingLayer } from './DrawingLayer.js';
import { editsDocument } from './commands.js';
import { copyFor, type GridLocale } from './i18n.js';
import {
  findNext as searchDocument,
  replaceAllInWorkbook,
  replaceMatchInWorkbook,
  type FindMatch,
  type FindOptions,
  type FindPosition,
  type FindResult,
} from './search.js';
import { SheetRulesLayer } from './SheetRulesLayer.js';
import { SlicerLayer } from './SlicerLayer.js';
import {
  serializeClipboardHtml,
  serializeClipboardText,
  tableFromClipboard,
  type ClipboardValue,
} from './clipboard.js';
import { fromUniverWorkbook, toUniverWorkbook, type SpillSource } from './univer-adapter.js';

/** Aggregates the status bar shows for the current selection. */
export interface SelectionSummary {
  /** A1 notation of the selection, for example `A1:C4`. */
  a1: string;
  count: number;
  numericCount: number;
  sum: number;
  average: number;
}

/** Imperative surface the application shell drives the grid through. */
export interface GridHandle {
  /** Replaces the displayed document with a model. */
  loadWorkbook(model: WorkbookModel, options?: { dirty?: boolean }): void;
  /**
   * Reads the current document back into a model.
   *
   * Reading is not saving: the document stays modified until
   * {@link GridHandle.markSaved} says the bytes reached their file.
   */
  readWorkbook(): WorkbookModel | undefined;
  /** Records that the document as it stands has been persisted. */
  markSaved(): void;
  /** Writes a value or a formula into the active cell. */
  setActiveCellValue(text: string): void;
  /** Reads the active cell as text, preferring its formula. */
  getActiveCellText(): string;
  /**
   * Finds the next cell whose displayed text matches and selects it.
   *
   * @param query Text being sought.
   * @param options Case and whole-cell settings.
   * @param from Cell the search starts after; omitted to start at the top.
   * @returns The match and its rank, or `undefined` when nothing matches.
   */
  findNext(query: string, options?: FindOptions, from?: FindPosition): FindResult | undefined;
  /** Replaces text inside a previously located match. */
  replaceMatch(match: FindMatch, query: string, replacement: string, options?: FindOptions): boolean;
  /** Replaces every matching visible cell in the workbook. */
  replaceAll(query: string, replacement: string, options?: FindOptions): number;
  /** Activates a worksheet (optional) and selects an A1 address. */
  goToCell(sheetName: string | undefined, a1: string): boolean;
  undo(): void;
  redo(): void;
  /** Reports whether the document changed since the last load or save. */
  isDirty(): boolean;
  /** Opens the insert-chart dialog for the current selection. */
  insertChart(): void;
  /** A1 notation of the active selection, when any. */
  getActiveSelectionA1(): string;
}

/** Props of {@link CellForgeGrid}. */
export interface CellForgeGridProps {
  /** Locale of the shell and of the grid chrome. */
  locale: GridLocale;
  /** Application version stamped on the document. */
  appVersion: string;
  /** Called once the grid is mounted and reports itself usable. */
  onReady(handle: GridHandle): void;
  /** Called whenever the selection changes, with the aggregates to display. */
  onSelectionChange(summary: SelectionSummary | undefined): void;
  /** Called on the first edit after a load or a save. */
  onDirtyChange(dirty: boolean): void;
  /** Called on every edit, including edits after the document is already dirty. */
  onDocumentEdit?(): void;
  /** Called when the user clicks an external hyperlink chip. */
  onOpenHyperlink?(target: string): void;
  /** Called when a data validation rule rejects an edit. */
  onValidationRejected?(message: string): void;
  /** Called when active worksheet protection blocks an edit on a locked cell. */
  onProtectionRejected?(message: string): void;
  /** Called when the user clicks a comment indicator to edit it. */
  onEditComment?(cellRef: string): void;
  /** Called when the user clicks a threaded comment indicator to open the discussion. */
  onEditThreadedComment?(cellRef: string): void;
  /** Called when the user double-clicks an image or shape on the grid. */
  onEditDrawing?(): void;
  /** Optional formula audit arrows rendered over the active worksheet. */
  auditArrows?: readonly AuditArrow[];
}

/** Number of cells above which the status bar stops aggregating. */
const SELECTION_AGGREGATE_LIMIT = 200_000;

/** Commands that switch which sheet tab is visible. */
const SHEET_SWITCH_COMMANDS = new Set([
  'sheet.operation.set-worksheet-active',
  'sheet.command.set-worksheet-activate',
]);

/** Pending timer handle for `reassertClipboard`, cancelled on next copy or unmount. */
let reassertClipboardTimer: ReturnType<typeof setTimeout> | undefined;

function clearReassertClipboardTimer(): void {
  if (reassertClipboardTimer !== undefined) {
    clearTimeout(reassertClipboardTimer);
    reassertClipboardTimer = undefined;
  }
}

/** Reports whether two chart kinds share the same series layout (categories vs X/Y vs bubbles). */
function sameSeriesLayout(before: ChartType | undefined, after: ChartType): boolean {
  if (before === undefined) return false;
  const family = (kind: ChartType): 'scatter' | 'bubble' | 'category' =>
    kind === 'scatter' ? 'scatter' : kind === 'bubble' ? 'bubble' : 'category';
  return family(before) === family(after);
}

/**
 * Renders the spreadsheet grid.
 *
 * @param props Locale, version, and callbacks used to drive the grid.
 * @returns The grid container.
 */
export function CellForgeGrid(props: CellForgeGridProps): ReactElement {
  const containerRef = useRef<HTMLDivElement | null>(null);
  const apiRef = useRef<FUniver | undefined>(undefined);
  const disposerRef = useRef<(() => void) | undefined>(undefined);
  const modelRef = useRef<WorkbookModel | undefined>(undefined);
  const dirtyRef = useRef(false);
  const propsRef = useRef(props);
  propsRef.current = props;
  const copy = useMemo(() => copyFor(props.locale), [props.locale]);
  const [, setChartTick] = useState(0);
  const [activeCellA1, setActiveCellA1] = useState<string | undefined>(undefined);
  const [dialog, setDialog] = useState<
    { mode: 'insert' | 'edit'; chart?: ChartModel; range: string } | undefined
  >(undefined);

  const markDirty = useCallback((): void => {
    propsRef.current.onDocumentEdit?.();
    if (dirtyRef.current) return;
    dirtyRef.current = true;
    propsRef.current.onDirtyChange(true);
  }, []);

  const refreshCharts = useCallback((): void => {
    setChartTick((tick) => tick + 1);
  }, []);

  const syncModel = useCallback((): WorkbookModel | undefined => {
    const book = apiRef.current?.getActiveWorkbook();
    const snapshot = book?.save();
    if (snapshot === undefined) return undefined;
    const activeSheetId = book?.getActiveSheet()?.getSheetId();
    // A snapshot does not say what a dynamic array formula spilled into; the
    // worksheet does. Each is handed over so `=SEQUENCE(3)` is read back as a
    // spill, not as a formula that happens to show its first value.
    const spillSources = new Map<string, SpillSource>();
    for (const sheet of book?.getSheets() ?? []) spillSources.set(sheet.getSheetId(), sheet.getSheet());
    const model = fromUniverWorkbook(snapshot, {
      ...(modelRef.current === undefined ? {} : { previous: modelRef.current }),
      ...(activeSheetId === undefined ? {} : { activeSheetId }),
      spillSources,
    });
    modelRef.current = model;
    return model;
  }, []);

  const activeSheetModel = (): WorkbookModel['sheets'][number] | undefined => {
    let model = modelRef.current;
    if (model === undefined) return undefined;
    const activeId = apiRef.current?.getActiveWorkbook()?.getActiveSheet()?.getSheetId();
    if (activeId !== undefined) {
      const match = model.sheets.find((sheet) => sheet.id === activeId);
      if (match !== undefined) return match;
      const synced = syncModel();
      if (synced !== undefined) {
        model = synced;
        const syncedMatch = model.sheets.find((sheet) => sheet.id === activeId);
        if (syncedMatch !== undefined) return syncedMatch;
      }
    }
    return model.sheets[model.activeSheet] ?? model.sheets[0];
  };

  const publishSelection = useCallback((api: FUniver | undefined): void => {
    if (api === undefined) return;
    const initial = api.getActiveWorkbook()?.getActiveSheet()?.getSelection()?.getActiveRange();
    if (initial !== undefined && initial !== null) {
      const summary = summarize(api, [initial.getRange()]);
      setActiveCellA1(summary?.a1);
      propsRef.current.onSelectionChange(summary);
    }
  }, []);

  /** Mounts a fresh Univer instance holding the given document. */
  const mount = useCallback(
    (model: WorkbookModel, options: { dirty?: boolean; publishSelection?: boolean } = {}) => {
      const container = containerRef.current;
      if (container === undefined || container === null) return;
      disposerRef.current?.();
      container.replaceChildren();

      const locale = propsRef.current.locale === 'en' ? LocaleType.EN_US : LocaleType.FR_FR;
      const { univer, univerAPI } = createUniver({
        locale,
        locales: {
          [LocaleType.FR_FR]: mergeLocales(PresetSheetsCoreFrFR),
          [LocaleType.EN_US]: mergeLocales(PresetSheetsCoreEnUS),
        },
        presets: [
          UniverSheetsCorePreset({
            container,
            toolbar: true,
            formulaBar: false,
            footer: { sheetBar: true, statisticBar: true, zoomSlider: true },
          }),
        ],
      });

      apiRef.current = univerAPI;
      modelRef.current = model;
      dirtyRef.current = options.dirty === true;
      refreshCharts();

      univerAPI.createWorkbook(toUniverWorkbook(model, { locale, appVersion: propsRef.current.appVersion }));

      // The document says which sheet it opens on, and the snapshot a workbook is
      // created from has no field for it: without this, a file whose active tab is
      // the third comes back showing the first, and the next save records that. The
      // command that shows a sheet is one the document does not count as an edit,
      // so this leaves the document clean.
      const opened = univerAPI.getActiveWorkbook();
      const active = model.sheets[model.activeSheet];
      const activeSheet = active === undefined ? undefined : opened?.getSheetBySheetId(active.id);
      if (opened !== undefined && opened !== null && activeSheet !== undefined && activeSheet !== null) {
        opened.setActiveSheet(activeSheet);
      }

      if (options.publishSelection !== false) {
        publishSelection(univerAPI);
      }

      const subscriptions = [
        // Not every executed command is an edit: moving the selection, scrolling,
        // and showing another sheet are not, and counting them would mark a
        // document as modified as soon as it is clicked. See `commands.ts`.
        univerAPI.getActiveWorkbook()?.onCommandExecuted((command) => {
          const isEdit = editsDocument(command.id);
          if (isEdit) {
            const hasOverlay =
              modelRef.current?.sheets.some(
                (entry) =>
                  (entry.charts?.length ?? 0) > 0 ||
                  (entry.conditionalFormats?.length ?? 0) > 0 ||
                  (entry.dataValidations?.length ?? 0) > 0 ||
                  (entry.sparklines?.length ?? 0) > 0 ||
                  (entry.comments?.length ?? 0) > 0 ||
                  (entry.drawings?.length ?? 0) > 0 ||
                  entry.autoFilter !== undefined,
              ) === true;
            const currentId = univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId();
            const unknownSheet =
              currentId !== undefined &&
              modelRef.current !== undefined &&
              !modelRef.current.sheets.some((entry) => entry.id === currentId);
            if (hasOverlay || unknownSheet) {
              syncModel();
              refreshCharts();
            }
            markDirty();
            return;
          }
          if (SHEET_SWITCH_COMMANDS.has(command.id)) {
            const currentId = univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId();
            if (
              currentId !== undefined &&
              modelRef.current !== undefined &&
              !modelRef.current.sheets.some((entry) => entry.id === currentId)
            ) {
              syncModel();
            }
            refreshCharts();
          }
        }),
        univerAPI.getActiveWorkbook()?.onSelectionChange((selections) => {
          const summary = summarize(univerAPI, selections);
          setActiveCellA1(summary?.a1);
          propsRef.current.onSelectionChange(summary);
        }),
      ];

      disposerRef.current = () => {
        for (const subscription of subscriptions) subscription?.dispose();
        univer.dispose();
      };
    },
    [markDirty, publishSelection, refreshCharts, syncModel],
  );

  useEffect(() => {
    const model = modelRef.current ?? createEmptyWorkbook({ firstSheetName: copyFor(propsRef.current.locale).defaultSheetName });
    mount(model, { publishSelection: false });
    const handle: GridHandle = {
      loadWorkbook(next, options) {
        mount(next, { ...(options?.dirty === undefined ? {} : { dirty: options.dirty }), publishSelection: true });
      },
      readWorkbook() {
        return syncModel();
      },
      markSaved() {
        dirtyRef.current = false;
      },
      setActiveCellValue(text) {
        const worksheet = apiRef.current?.getActiveWorkbook()?.getActiveSheet();
        const range = worksheet?.getActiveRange();
        if (range === undefined || range === null) return;
        const currentModel = modelRef.current;
        const currentSheet = currentModel?.sheets.find((entry) => entry.id === worksheet?.getSheetId());
        const cellKey = range.getA1Notation().split(':')[0]?.replace(/\$/g, '').toUpperCase();
        if (currentModel !== undefined && currentSheet !== undefined && cellKey !== undefined) {
          if (isCellLocked(currentModel, currentSheet, cellKey)) {
            propsRef.current.onProtectionRejected?.(copyFor(propsRef.current.locale).protectionBlockedNotice);
            return;
          }
          const rule = validationForCell(currentSheet, cellKey);
          if (rule !== undefined) {
            const check = validateCellInput(currentModel, currentSheet, rule, text);
            if (!check.valid) {
              const msg = [check.title, check.message].filter(Boolean).join(' : ') || rule.formula1;
              propsRef.current.onValidationRejected?.(msg);
              if (check.errorStyle !== 'information' && check.errorStyle !== 'warning') {
                return;
              }
            }
          }
        }
        const formula = /^=/.test(text) ? text.slice(1) : undefined;
        if (formula === undefined) range.setValue(text);
        else range.setValue({ f: `=${formula}` });
        if (
          modelRef.current?.sheets.some(
            (entry) =>
              (entry.charts?.length ?? 0) > 0 ||
              (entry.conditionalFormats?.length ?? 0) > 0 ||
              (entry.dataValidations?.length ?? 0) > 0,
          ) === true
        ) {
          syncModel();
          refreshCharts();
        }
        markDirty();
      },
      getActiveCellText() {
        const range = apiRef.current?.getActiveWorkbook()?.getActiveSheet()?.getActiveRange();
        if (range === undefined || range === null) return '';
        // A formula is what the user expects to see and to be able to edit.
        const formula = range.getFormula();
        if (typeof formula === 'string' && formula !== '') return formula;
        const value = range.getValue();
        return value === null || value === undefined ? '' : String(value);
      },
      findNext(query, options, from) {
        const current = this.readWorkbook();
        if (current === undefined) return undefined;
        const found = searchDocument(current, query, options ?? {}, from);
        if (found === undefined) return undefined;
        // Selecting the match is the whole point of the search: a match the user
        // cannot see is a message, not a result. Univer is asked to switch sheets
        // first, because a range on a sheet nobody is looking at cannot be shown.
        const workbook = apiRef.current?.getActiveWorkbook();
        const worksheet = workbook?.getSheetBySheetId(found.match.sheetId);
        if (workbook !== undefined && workbook !== null && worksheet !== undefined && worksheet !== null) {
          workbook.setActiveSheet(worksheet);
          worksheet.getRange(found.match.row, found.match.col).activate();
        }
        return found;
      },
      replaceMatch(match, query, replacement, options) {
        const current = this.readWorkbook();
        if (current === undefined) return false;
        const next = cloneWorkbook(current);
        const changed = replaceMatchInWorkbook(next, match, query, replacement, options ?? {});
        if (!changed) return false;
        mount(next, { dirty: true, publishSelection: true });
        const workbook = apiRef.current?.getActiveWorkbook();
        const worksheet = workbook?.getSheetBySheetId(match.sheetId);
        if (workbook !== undefined && workbook !== null && worksheet !== undefined && worksheet !== null) {
          workbook.setActiveSheet(worksheet);
          worksheet.getRange(match.row, match.col).activate();
        }
        markDirty();
        return true;
      },
      replaceAll(query, replacement, options) {
        const current = this.readWorkbook();
        if (current === undefined) return 0;
        const next = cloneWorkbook(current);
        const { count } = replaceAllInWorkbook(next, query, replacement, options ?? {});
        if (count === 0) return 0;
        mount(next, { dirty: true, publishSelection: true });
        markDirty();
        return count;
      },
      goToCell(sheetName, a1) {
        const ref = parseCellKey(a1.replace(/\$/g, ''));
        if (ref === undefined) return false;
        const workbook = apiRef.current?.getActiveWorkbook();
        if (workbook === undefined || workbook === null) return false;
        let worksheet = workbook.getActiveSheet();
        if (sheetName !== undefined && sheetName !== '') {
          const target = modelRef.current?.sheets.find((s) => s.name.toLowerCase() === sheetName.toLowerCase());
          const found = target === undefined ? undefined : workbook.getSheetBySheetId(target.id);
          if (found !== undefined && found !== null) {
            workbook.setActiveSheet(found);
            worksheet = found;
          }
        }
        if (worksheet === undefined || worksheet === null) return false;
        worksheet.getRange(ref.row, ref.col).activate();
        return true;
      },
      undo() {
        void apiRef.current?.undo();
      },
      redo() {
        void apiRef.current?.redo();
      },
      isDirty() {
        return dirtyRef.current;
      },
      getActiveSelectionA1() {
        const range = apiRef.current?.getActiveWorkbook()?.getActiveSheet()?.getActiveRange();
        return range === undefined || range === null ? '' : range.getA1Notation();
      },
      insertChart() {
        const range = apiRef.current?.getActiveWorkbook()?.getActiveSheet()?.getActiveRange();
        const a1 = range === undefined || range === null ? '' : range.getA1Notation();
        setDialog({ mode: 'insert', range: a1 });
      },
    };
    // Publish the handle before the initial selection so the shell's formula
    // bar can immediately read the active cell text on first mount.
    propsRef.current.onReady(handle);
    if (modelRef.current === model) {
      publishSelection(apiRef.current);
    }
    return () => {
      clearReassertClipboardTimer();
      disposerRef.current?.();
      disposerRef.current = undefined;
      apiRef.current = undefined;
    };
  }, [markDirty, mount, publishSelection, refreshCharts, syncModel]);

  /** Reports whether a clipboard event belongs to the grid rather than another field. */
  const ownsEvent = useCallback((event: Event): boolean => {
    const container = containerRef.current;
    const target = event.target;
    return container !== null && target instanceof Node && container.contains(target);
  }, []);

  // Copy and paste are wired here rather than left to the grid library: its own
  // clipboard path is not reachable from the open-source preset, so the browser
  // events are handled directly. The handlers sit on the document, in the capture
  // phase, because that is where the events end up whatever holds the focus; the
  // container check keeps them off every other text field in the window, the
  // formula bar included.
  useEffect(() => {
    const onCopy = (event: ClipboardEvent, cut: boolean): void => {
      const book = apiRef.current?.getActiveWorkbook();
      if (book === undefined || book === null || !ownsEvent(event) || book.isCellEditing()) return;
      const activeRange = book.getActiveSheet()?.getActiveRange();
      const values = activeRange?.getValues();
      if (values === undefined || values === null || values.length === 0) return;
      const rows = clipboardValues(values);
      const formulas = activeRange?.getFormulas();

      event.preventDefault();
      // The grid library listens for the same events on the same node, and its
      // own representation — display text rather than values — would overwrite
      // this one.
      event.stopImmediatePropagation();
      const text = serializeClipboardText(rows);
      const html = serializeClipboardHtml(rows, formulas);
      event.clipboardData?.setData('text/plain', text);
      event.clipboardData?.setData('text/html', html);
      // The library also writes the clipboard through the asynchronous API, from
      // a handler that runs before this one; that write resolves after the data
      // set here, so it is re-asserted once the current task is over.
      reassertClipboard(text, html);
      if (cut) {
        activeRange?.clearContent();
        markDirty();
      }
    };

    const onPaste = (event: ClipboardEvent): void => {
      const book = apiRef.current?.getActiveWorkbook();
      if (book === undefined || book === null || !ownsEvent(event) || book.isCellEditing()) return;

      const table = tableFromClipboard({
        html: event.clipboardData?.getData('text/html'),
        text: event.clipboardData?.getData('text/plain'),
      });
      if (table === undefined || table.length === 0) return;

      const width = table.reduce((max, row) => Math.max(max, row.length), 0);
      if (width === 0) return;

      const worksheet = book.getActiveSheet();
      const active = worksheet?.getActiveRange();
      if (worksheet === undefined || worksheet === null || active === undefined || active === null) return;

      const origin = active.getRange();
      const pasteRows = Math.min(table.length, Math.max(0, worksheet.getMaxRows() - origin.startRow));
      const pasteCols = Math.min(width, Math.max(0, worksheet.getMaxColumns() - origin.startColumn));
      if (pasteRows === 0 || pasteCols === 0) return;

      event.preventDefault();
      event.stopImmediatePropagation();
      worksheet.getRange(origin.startRow, origin.startColumn, pasteRows, pasteCols).setValues(
        table.slice(0, pasteRows).map((row) =>
          Array.from({ length: pasteCols }, (_unused, column): ICellData => {
            const cell = row[column];
            if (cell === undefined || cell.value === null || cell.value === undefined) {
              // A cell the source left empty clears the one it lands on.
              return cell?.formula === undefined ? {} : { f: cell.formula };
            }
            const data: ICellData = { v: cell.value };
            // A string must say so: the grid would otherwise try to read it as a
            // number and turn a pasted label into an error.
            if (typeof cell.value === 'string') data.t = CellValueType.STRING;
            else if (typeof cell.value === 'boolean') data.t = CellValueType.BOOLEAN;
            else if (typeof cell.value === 'number') data.t = CellValueType.NUMBER;
            if (cell.formula !== undefined) data.f = cell.formula;
            return data;
          }),
        ),
      );
      markDirty();
    };

    const copyHandler = (event: Event): void => onCopy(event as ClipboardEvent, false);
    const cutHandler = (event: Event): void => onCopy(event as ClipboardEvent, true);
    const pasteHandler = (event: Event): void => onPaste(event as ClipboardEvent);

    // Chromium raises a copy event for a text selection, and a block of cells is
    // not one, so Ctrl+C and Ctrl+X are turned into the command that does raise
    // it. Paste needs no such help: a paste event is raised for any focused
    // element, which is how the handler above receives it.
    const keyHandler = (event: KeyboardEvent): void => {
      if (!(event.ctrlKey || event.metaKey) || event.altKey || event.shiftKey) return;
      const key = event.key.toLowerCase();
      if (key !== 'c' && key !== 'x') return;
      const book = apiRef.current?.getActiveWorkbook();
      if (book === undefined || book === null || book.isCellEditing() || !ownsEvent(event)) return;
      event.preventDefault();
      // The grid library handles the same keystroke and writes a representation
      // of its own to the clipboard, so the event stops here.
      event.stopImmediatePropagation();
      event.stopPropagation();
      document.execCommand(key === 'c' ? 'copy' : 'cut');
    };

    document.addEventListener('copy', copyHandler, true);
    document.addEventListener('cut', cutHandler, true);
    document.addEventListener('paste', pasteHandler, true);
    document.addEventListener('keydown', keyHandler, true);
    return () => {
      document.removeEventListener('copy', copyHandler, true);
      document.removeEventListener('cut', cutHandler, true);
      document.removeEventListener('paste', pasteHandler, true);
      document.removeEventListener('keydown', keyHandler, true);
    };
  }, [markDirty, ownsEvent]);

  const workbook = modelRef.current;
  const sheet = activeSheetModel();

  const submitDialog = (draft: ChartDialogDraft): void => {
    const model = syncModel() ?? modelRef.current;
    const target = activeSheetModel();
    if (model === undefined || target === undefined) {
      setDialog(undefined);
      return;
    }
    const parsed = parseChartRange(draft.dataRange);
    if (parsed === undefined) {
      setDialog(undefined);
      return;
    }
    const sourceSheet =
      parsed.sheetName === undefined
        ? target
        : model.sheets.find((entry) => entry.name.toLowerCase() === parsed.sheetName!.toLowerCase());
    if (sourceSheet === undefined) {
      setDialog(undefined);
      return;
    }
    if (dialog?.mode === 'edit' && dialog.chart !== undefined) {
      if (!dialog.chart.editable) {
        setDialog(undefined);
        return;
      }
      const rangeUnchanged = draft.dataRange.trim() === dialog.range.trim();
      const series =
        rangeUnchanged && sameSeriesLayout(dialog.chart.type, draft.type)
          ? dialog.chart.series.map((entry) => ({ ...entry }))
          : createChart(sourceSheet, { type: draft.type, dataRange: parsed.range }).series;
      const next: ChartModel = {
        ...dialog.chart,
        type: draft.type,
        showLegend: draft.showLegend,
        legendPosition: draft.legendPosition,
        series,
        editable: true,
      };
      // Keep the camera the user (or the file) set; only a fresh 3D toggle gets the default.
      delete next.view3D;
      delete next.radarFilled;
      delete next.grouping;
      delete next.showDataLabels;
      delete next.trendline;
      delete next.comboSecondaryType;
      delete next.xAxisTitle;
      delete next.yAxisTitle;
      delete next.yAxisMin;
      delete next.yAxisMax;
      delete next.yAxisLog;
      if (draft.view3D && supportsView3D(draft.type)) {
        next.view3D =
          dialog.chart.view3D !== undefined && dialog.chart.type === draft.type
            ? { ...dialog.chart.view3D }
            : defaultView3D(draft.type);
      }
      if (draft.type === 'radar' && draft.radarFilled) next.radarFilled = true;
      if (draft.grouping !== 'clustered') next.grouping = draft.grouping;
      if (draft.showDataLabels) next.showDataLabels = true;
      if (draft.trendline) next.trendline = true;
      if (draft.comboSecondaryLine === true && draft.type === 'col' && next.series.length >= 2) {
        next.comboSecondaryType = 'line';
        next.series = next.series.map((s, idx) =>
          idx === next.series.length - 1 ? { ...s, secondaryAxis: true } : { ...s, secondaryAxis: false },
        );
      }
      if (draft.xAxisTitle !== undefined && draft.xAxisTitle !== '') next.xAxisTitle = draft.xAxisTitle;
      if (draft.yAxisTitle !== undefined && draft.yAxisTitle !== '') next.yAxisTitle = draft.yAxisTitle;
      if (draft.yAxisMin !== undefined) next.yAxisMin = draft.yAxisMin;
      if (draft.yAxisMax !== undefined) next.yAxisMax = draft.yAxisMax;
      if (draft.yAxisLog === true) next.yAxisLog = true;
      if (draft.title === '') delete next.title;
      else next.title = draft.title;
      target.charts = (target.charts ?? []).map((chart) => (chart.id === next.id ? next : chart));
    } else {
      const chart = createChart(sourceSheet, {
        type: draft.type,
        ...(draft.title === '' ? {} : { title: draft.title }),
        showLegend: draft.showLegend,
        legendPosition: draft.legendPosition,
        dataRange: parsed.range,
        view3D: draft.view3D,
        radarFilled: draft.radarFilled,
        ...(draft.grouping === 'clustered' ? {} : { grouping: draft.grouping }),
        ...(draft.showDataLabels ? { showDataLabels: true } : {}),
        ...(draft.trendline ? { trendline: true } : {}),
      });
      if (draft.comboSecondaryLine === true && draft.type === 'col' && chart.series.length >= 2) {
        chart.comboSecondaryType = 'line';
        chart.series = chart.series.map((s, idx) =>
          idx === chart.series.length - 1 ? { ...s, secondaryAxis: true } : s,
        );
      }
      if (draft.xAxisTitle !== undefined && draft.xAxisTitle !== '') chart.xAxisTitle = draft.xAxisTitle;
      if (draft.yAxisTitle !== undefined && draft.yAxisTitle !== '') chart.yAxisTitle = draft.yAxisTitle;
      if (draft.yAxisMin !== undefined) chart.yAxisMin = draft.yAxisMin;
      if (draft.yAxisMax !== undefined) chart.yAxisMax = draft.yAxisMax;
      if (draft.yAxisLog === true) chart.yAxisLog = true;
      target.charts = [...(target.charts ?? []), chart];
    }
    markDirty();
    refreshCharts();
    setDialog(undefined);
  };

  const deleteEditingChart = (): void => {
    const chartId = dialog?.mode === 'edit' ? dialog.chart?.id : undefined;
    const target = activeSheetModel();
    if (chartId === undefined || target === undefined) {
      setDialog(undefined);
      return;
    }
    const remaining = (target.charts ?? []).filter((entry) => entry.id !== chartId);
    target.charts = remaining.length === 0 ? undefined : remaining;
    markDirty();
    refreshCharts();
    setDialog(undefined);
  };

  return (
    <>
      <div className="cf-grid" ref={containerRef} />
      {workbook !== undefined && sheet !== undefined ? (
        <>
          <SheetRulesLayer
            copy={copy}
            workbook={workbook}
            sheet={sheet}
            {...(activeCellA1 === undefined ? {} : { activeCell: activeCellA1 })}
            onCommitWorkbook={(next) => {
              mount(next, { dirty: true, publishSelection: true });
              markDirty();
            }}
            onSelectValidationValue={(_cellKey, value) => {
              const worksheet = apiRef.current?.getActiveWorkbook()?.getActiveSheet();
              const range = worksheet?.getActiveRange();
              if (range === undefined || range === null) return;
              range.setValue(value);
              syncModel();
              refreshCharts();
              markDirty();
            }}
            onOpenHyperlink={(target) => {
              if (target.startsWith('#')) {
                const body = target.slice(1);
                const bang = body.lastIndexOf('!');
                const sheetName = bang >= 0 ? body.slice(0, bang).replace(/^'|'$/g, '').replace(/''/g, "'") : undefined;
                const refText = (bang >= 0 ? body.slice(bang + 1) : body).split(':')[0] ?? 'A1';
                const parsed = parseCellKey(refText.replace(/\$/g, ''));
                const wb = apiRef.current?.getActiveWorkbook();
                if (parsed !== undefined && wb !== undefined && wb !== null) {
                  let ws = wb.getActiveSheet();
                  if (sheetName !== undefined && sheetName !== '') {
                    const matchSheet = modelRef.current?.sheets.find(
                      (s) => s.name.toLowerCase() === sheetName.toLowerCase(),
                    );
                    const foundWs = matchSheet === undefined ? undefined : wb.getSheetBySheetId(matchSheet.id);
                    if (foundWs !== undefined && foundWs !== null) {
                      wb.setActiveSheet(foundWs);
                      ws = foundWs;
                    }
                  }
                  ws?.getRange(parsed.row, parsed.col).activate();
                }
                return;
              }
              propsRef.current.onOpenHyperlink?.(target);
            }}
          />
          <CommentsSparklinesLayer
            copy={copy}
            workbook={workbook}
            sheet={sheet}
            {...(props.onEditComment === undefined ? {} : { onEditComment: props.onEditComment })}
            {...(props.onEditThreadedComment === undefined
              ? {}
              : { onEditThreadedComment: props.onEditThreadedComment })}
          />
          <SlicerLayer
            copy={copy}
            workbook={workbook}
            sheet={sheet}
            onCommitWorkbook={(next) => {
              mount(next, { dirty: true, publishSelection: true });
              markDirty();
            }}
          />
          <DrawingLayer
            copy={copy}
            sheet={sheet}
            onChange={(drawings) => {
              sheet.drawings = drawings.length === 0 ? undefined : drawings;
              markDirty();
              refreshCharts();
            }}
            onEdit={() => {
              propsRef.current.onEditDrawing?.();
            }}
          />
          <ChartLayer
            copy={copy}
            workbook={workbook}
            sheet={sheet}
            onChange={(charts) => {
              sheet.charts = charts.length === 0 ? undefined : charts;
              markDirty();
              refreshCharts();
            }}
            onEdit={(chart) => {
              const latest = syncModel() ?? workbook;
              const currentSheet = latest.sheets.find((entry) => entry.id === sheet.id) ?? sheet;
              setDialog({ mode: 'edit', chart, range: chartDataRangeA1(latest, currentSheet, chart) });
            }}
          />
          <AuditLayer
            sheet={sheet}
            {...(props.auditArrows === undefined ? {} : { arrows: props.auditArrows })}
          />
        </>
      ) : null}
      {dialog === undefined ? null : (
        <ChartDialog
          copy={copy}
          chart={dialog.chart}
          initialRange={dialog.range}
          onCancel={() => setDialog(undefined)}
          onSubmit={submitDialog}
          {...(dialog.mode === 'edit' && dialog.chart !== undefined ? { onDelete: deleteEditingChart } : {})}
        />
      )}
    </>
  );
}

/**
 * Writes both clipboard representations once more, after the current task.
 *
 * A clipboard write is asynchronous, so a write issued before this one can still
 * land after it. Re-asserting the content in a later task is what makes the
 * outcome independent of that ordering.
 *
 * @param text Tab-separated representation.
 * @param html HTML representation.
 */
function reassertClipboard(text: string, html: string): void {
  if (typeof ClipboardItem === 'undefined' || navigator.clipboard?.write === undefined) return;
  clearReassertClipboardTimer();
  reassertClipboardTimer = setTimeout(() => {
    reassertClipboardTimer = undefined;
    void navigator.clipboard
      .write([
        new ClipboardItem({
          'text/plain': new Blob([text], { type: 'text/plain' }),
          'text/html': new Blob([html], { type: 'text/html' }),
        }),
      ])
      .catch(() => {
        // A clipboard the window may not write to is not worth failing an edit over.
      });
  }, 0);
}

/**
 * Narrows the grid's cell values to what the clipboard carries.
 *
 * Rich text and anything else the clipboard has no representation for becomes an
 * empty cell rather than a string such as `[object Object]`.
 *
 * @param rows Values read from the grid.
 * @returns The same values, typed for the clipboard.
 */
function clipboardValues(rows: readonly (readonly unknown[])[]): ClipboardValue[][] {
  return rows.map((row) =>
    row.map((value) =>
      typeof value === 'string' || typeof value === 'number' || typeof value === 'boolean' ? value : null,
    ),
  );
}

/**
 * Computes the aggregates the status bar shows.
 *
 * @param api Univer facade, used to read the selected values.
 * @param selections Ranges the grid reported.
 * @returns The summary, or `undefined` when nothing is selected.
 */
function summarize(api: FUniver, selections: readonly { startRow: number; startColumn: number; endRow: number; endColumn: number }[]): SelectionSummary | undefined {
  const selection = selections[0];
  const worksheet = api.getActiveWorkbook()?.getActiveSheet();
  if (selection === undefined || worksheet === undefined) return undefined;

  const range = worksheet.getRange(
    selection.startRow,
    selection.startColumn,
    selection.endRow - selection.startRow + 1,
    selection.endColumn - selection.startColumn + 1,
  );
  const a1 = range.getA1Notation();
  if ((selection.endRow - selection.startRow + 1) * (selection.endColumn - selection.startColumn + 1) > SELECTION_AGGREGATE_LIMIT) {
    return { a1, count: 0, numericCount: 0, sum: 0, average: 0 };
  }

  let count = 0;
  let numericCount = 0;
  let sum = 0;
  for (const row of range.getValues() ?? []) {
    for (const value of row ?? []) {
      if (value === null || value === undefined || value === '') continue;
      count += 1;
      if (typeof value === 'number') {
        numericCount += 1;
        sum += value;
      }
    }
  }
  return { a1, count, numericCount, sum, average: numericCount === 0 ? 0 : sum / numericCount };
}

/** Snapshot shape accepted by the facade, exported for tests and tooling. */
export type { IWorkbookData };
