/**
 * Application shell: the Forge Suite chrome around the grid.
 *
 * Owns the header, search strip, formula bar, command palette, keyboard
 * shortcuts modal, and status bar. It receives the grid handle from
 * {@link CellForgeGrid} and drives it through that handle only, so the chrome
 * stays decoupled from Univer.
 */

import { useCallback, useEffect, useMemo, useRef, useState, type ReactElement, type ReactNode } from 'react';

import type { AuditArrow } from './AuditLayer.js';
import { CellForgeGrid, type GridHandle, type SelectionSummary } from './CellForgeGrid.js';
import {
  CommandPalette,
  ShortcutsDialog,
  type PaletteCommand,
  type ShortcutGroup,
} from './CommandPalette.js';
import { copyFor, type GridLocale } from './i18n.js';
import {
  IconChart,
  IconClose,
  IconCommand,
  IconContrast,
  IconDownload,
  IconFilePlus,
  IconFolderOpen,
  IconKeyboard,
  IconMoon,
  IconPdf,
  IconSave,
  IconSaveAs,
  IconSearch,
  IconSun,
  IconUpload,
} from './icons.js';
import type { FindMatch, FindPosition } from './search.js';

/** Theme preference shared across the Forge Suite (PageForge & CellForge). */
export type ForgeThemeMode = 'system' | 'light' | 'dark';

const THEME_STORAGE_KEY = 'forge-theme';

function readStoredTheme(): ForgeThemeMode {
  if (typeof window === 'undefined') return 'system';
  try {
    const raw = window.localStorage.getItem(THEME_STORAGE_KEY);
    if (raw === 'light' || raw === 'dark' || raw === 'system') return raw;
  } catch {
    return 'system';
  }
  return 'system';
}

function isMacPlatform(): boolean {
  if (typeof navigator === 'undefined') return false;
  return /mac/i.test(navigator.platform || navigator.userAgent);
}

/** SwissNews-style colored update badge shown in the header bar. */
export interface UpdateBadgeInfo {
  label: string;
  tone: 'neutral' | 'ok' | 'available' | 'busy';
  title: string;
  onClick(): void;
}

/** Props of {@link AppShell}. */
export interface AppShellProps {
  /** Locale of every string the shell renders. */
  locale: GridLocale;
  /** Application version, stamped on documents the shell creates. */
  appVersion: string;
  /** Name of the document shown in the header. */
  documentName: string;
  /** Whether the document has unsaved changes. */
  dirty: boolean;
  /** Receives the grid handle so menus can drive the grid. */
  onGridReady(handle: GridHandle): void;
  /** Called when the user asks to open a workbook. */
  onOpen(): void;
  /** Called when the user asks to save the current workbook. */
  onSave(): void;
  /** Called when the user asks to save under a new path. */
  onSaveAs(): void;
  /** Called when the user asks for a new workbook. */
  onNew(): void;
  /** Called when the user asks to import a CSV file. */
  onImportCsv(): void;
  /** Called when the user asks to export the active sheet as CSV. */
  onExportCsv(): void;
  /** Called when the user opens Page Setup & PDF Export. */
  onPageSetupPdf?(): void;
  /** Called on the first edit after a load or a save. */
  onDirtyChange(dirty: boolean): void;
  /** Called on every edit, including edits after the document is already dirty. */
  onDocumentEdit?(): void;
  /** Features of the open document the application cannot keep on save. */
  warning?: string[];
  /** A one-line message about the last action, shown until dismissed. */
  notice?: string;
  /** Called when the user dismisses the notice. */
  onDismissNotice?(): void;
  /**
   * Counter the application increments to ask for the search field.
   *
   * A counter rather than a flag, so that asking twice — the menu again, or the
   * shortcut again — brings the field back to the front instead of doing nothing.
   */
  findRequest?: number;
  /** Counter incremented by menu command to open Find & Replace. */
  replaceRequest?: number;
  /** Counter incremented by menu command to open the command palette. */
  paletteRequest?: number;
  /** Counter incremented by menu command to open the shortcuts guide. */
  shortcutsRequest?: number;
  /** Additional host commands surfaced in the command palette (tables, pivot, solver, etc.). */
  extraCommands?: readonly PaletteCommand[];
  /** Called when the user clicks an external hyperlink from the grid. */
  onOpenHyperlink?(target: string): void;
  /** Called when data validation rejects a cell edit. */
  onValidationRejected?(message: string): void;
  /** Called when active worksheet protection blocks a cell edit. */
  onProtectionRejected?(message: string): void;
  /** Called when the user clicks a comment indicator on the grid. */
  onEditComment?(cellRef: string): void;
  /** Called when the user clicks a threaded comment indicator on the grid. */
  onEditThreadedComment?(cellRef: string): void;
  /** Called when the user double-clicks a drawing/image on the grid. */
  onEditDrawing?(): void;
  /** Optional docked right-hand side panel (e.g. Pivot Table Field List). */
  sidePanel?: ReactNode;
  /** Optional formula audit arrows displayed over the active worksheet. */
  auditArrows?: readonly AuditArrow[];
  /** Optional SwissNews-style colored update badge in the header bar. */
  updateBadge?: UpdateBadgeInfo;
}

/**
 * Renders the shell.
 *
 * @param props Shell configuration and callbacks.
 * @returns The complete application surface.
 */
export function AppShell(props: AppShellProps): ReactElement {
  const { onGridReady } = props;
  const copy = useMemo(() => copyFor(props.locale), [props.locale]);
  const handleRef = useRef<GridHandle | undefined>(undefined);
  const [summary, setSummary] = useState<SelectionSummary | undefined>(undefined);
  const [formulaText, setFormulaText] = useState('');
  const [findOpen, setFindOpen] = useState(false);
  const [replaceOpen, setReplaceOpen] = useState(false);
  const [findQuery, setFindQuery] = useState('');
  const [replaceText, setReplaceText] = useState('');
  const [findMatchCase, setFindMatchCase] = useState(false);
  const [findEntireCell, setFindEntireCell] = useState(false);
  const [findInFormulas, setFindInFormulas] = useState(false);
  const [findMessage, setFindMessage] = useState<string | undefined>(undefined);
  const [paletteOpen, setPaletteOpen] = useState(false);
  const [shortcutsOpen, setShortcutsOpen] = useState(false);
  const [themeMode, setThemeMode] = useState<ForgeThemeMode>(() => readStoredTheme());
  // Bumped on every request, and used as the field's key: remounting is what
  // puts the cursor back in a field that is already on screen.
  const [findEpoch, setFindEpoch] = useState(0);
  // The match the search is standing on, so that "next" moves on rather than
  // landing twice on the same cell.
  const findAnchorRef = useRef<FindPosition | undefined>(undefined);
  const lastMatchRef = useRef<FindMatch | undefined>(undefined);
  const lastFindRequest = useRef(props.findRequest);
  const lastReplaceRequest = useRef(props.replaceRequest);
  const lastPaletteRequest = useRef(props.paletteRequest);
  const lastShortcutsRequest = useRef(props.shortcutsRequest);

  const isMac = useMemo(() => isMacPlatform(), []);
  const mod = isMac ? '⌘' : 'Ctrl+';
  const shiftKey = isMac ? '⇧' : 'Shift+';

  useEffect(() => {
    if (typeof document === 'undefined') return;
    if (themeMode === 'system') {
      document.documentElement.removeAttribute('data-theme');
    } else {
      document.documentElement.setAttribute('data-theme', themeMode);
    }
    try {
      window.localStorage.setItem(THEME_STORAGE_KEY, themeMode);
    } catch {
      // Storage may be unavailable in sandboxed environments.
    }
  }, [themeMode]);

  const cycleTheme = useCallback(() => {
    setThemeMode((prev) => (prev === 'system' ? 'light' : prev === 'light' ? 'dark' : 'system'));
  }, []);

  const openFind = useCallback(() => {
    setFindOpen(true);
    setFindEpoch((epoch) => epoch + 1);
  }, []);

  const openReplace = useCallback(() => {
    setFindOpen(true);
    setReplaceOpen(true);
    setFindEpoch((epoch) => epoch + 1);
  }, []);

  useEffect(() => {
    if (props.findRequest === undefined || props.findRequest === lastFindRequest.current) return;
    lastFindRequest.current = props.findRequest;
    openFind();
  }, [openFind, props.findRequest]);

  useEffect(() => {
    if (props.replaceRequest === undefined || props.replaceRequest === lastReplaceRequest.current) return;
    lastReplaceRequest.current = props.replaceRequest;
    openReplace();
  }, [openReplace, props.replaceRequest]);

  useEffect(() => {
    if (props.paletteRequest === undefined || props.paletteRequest === lastPaletteRequest.current) return;
    lastPaletteRequest.current = props.paletteRequest;
    setShortcutsOpen(false);
    setPaletteOpen(true);
  }, [props.paletteRequest]);

  useEffect(() => {
    if (props.shortcutsRequest === undefined || props.shortcutsRequest === lastShortcutsRequest.current) return;
    lastShortcutsRequest.current = props.shortcutsRequest;
    setPaletteOpen(false);
    setShortcutsOpen(true);
  }, [props.shortcutsRequest]);

  useEffect(() => {
    if (typeof window === 'undefined') return;
    const onWindowKeyDown = (event: KeyboardEvent) => {
      if (event.defaultPrevented || !(event.metaKey || event.ctrlKey)) return;
      const key = event.key.toLowerCase();
      if (event.shiftKey && key === 'p') {
        event.preventDefault();
        setShortcutsOpen(false);
        setPaletteOpen((open) => !open);
        return;
      }
      if (!event.shiftKey && !event.altKey && (key === '/' || event.code === 'Slash')) {
        event.preventDefault();
        setPaletteOpen(false);
        setShortcutsOpen((open) => !open);
      }
    };
    window.addEventListener('keydown', onWindowKeyDown);
    return () => window.removeEventListener('keydown', onWindowKeyDown);
  }, []);

  // Switching documents invalidates any previous search anchor and result label.
  useEffect(() => {
    findAnchorRef.current = undefined;
    lastMatchRef.current = undefined;
    setFindMessage(undefined);
  }, [props.documentName]);

  const changeFindQuery = useCallback((text: string) => {
    setFindQuery(text);
    // A new query is a new search: keeping the old position would skip every
    // match before it, which is the one thing a search must not do.
    findAnchorRef.current = undefined;
    lastMatchRef.current = undefined;
    setFindMessage(undefined);
  }, []);

  const findNextMatch = useCallback(() => {
    const handle = handleRef.current;
    if (handle === undefined || findQuery === '') return;
    const found = handle.findNext(
      findQuery,
      { matchCase: findMatchCase, entireCell: findEntireCell, ...(findInFormulas ? { searchInFormulas: true } : {}) },
      findAnchorRef.current,
    );
    if (found === undefined) {
      findAnchorRef.current = undefined;
      lastMatchRef.current = undefined;
      setFindMessage(copy.searchNoResult);
      return;
    }
    findAnchorRef.current = { sheetId: found.match.sheetId, row: found.match.row, col: found.match.col };
    lastMatchRef.current = found.match;
    const where = `${found.match.sheetName}!${found.match.a1}`;
    const rank = `${found.index}/${found.total}`;
    setFindMessage(`${where} (${rank})${found.wrapped ? ` · ${copy.searchWrapped}` : ''}`);
  }, [copy.searchNoResult, copy.searchWrapped, findEntireCell, findInFormulas, findMatchCase, findQuery]);

  const replaceCurrentMatch = useCallback(() => {
    const handle = handleRef.current;
    if (handle === undefined || findQuery === '') return;
    const options = {
      matchCase: findMatchCase,
      entireCell: findEntireCell,
      ...(findInFormulas ? { searchInFormulas: true } : {}),
    };
    let target = lastMatchRef.current;
    if (target === undefined) {
      const found = handle.findNext(findQuery, options, findAnchorRef.current);
      if (found === undefined) {
        setFindMessage(copy.searchNoResult);
        return;
      }
      target = found.match;
    }
    const ok = handle.replaceMatch(target, findQuery, replaceText, options);
    if (!ok) {
      setFindMessage(copy.searchNoResult);
      return;
    }
    findAnchorRef.current = { sheetId: target.sheetId, row: target.row, col: target.col };
    lastMatchRef.current = undefined;
    const next = handle.findNext(findQuery, options, findAnchorRef.current);
    if (next !== undefined) {
      findAnchorRef.current = { sheetId: next.match.sheetId, row: next.match.row, col: next.match.col };
      lastMatchRef.current = next.match;
    }
    setFindMessage(copy.searchReplacedOne);
  }, [
    copy.searchNoResult,
    copy.searchReplacedOne,
    findEntireCell,
    findInFormulas,
    findMatchCase,
    findQuery,
    replaceText,
  ]);

  const replaceAllMatches = useCallback(() => {
    const handle = handleRef.current;
    if (handle === undefined || findQuery === '') return;
    const count = handle.replaceAll(findQuery, replaceText, {
      matchCase: findMatchCase,
      entireCell: findEntireCell,
      ...(findInFormulas ? { searchInFormulas: true } : {}),
    });
    findAnchorRef.current = undefined;
    lastMatchRef.current = undefined;
    if (count === 0) setFindMessage(copy.searchNoResult);
    else if (count === 1) setFindMessage(copy.searchReplacedOne);
    else setFindMessage(`${String(count)} ${copy.searchReplacedMany}`);
  }, [
    copy.searchNoResult,
    copy.searchReplacedMany,
    copy.searchReplacedOne,
    findEntireCell,
    findInFormulas,
    findMatchCase,
    findQuery,
    replaceText,
  ]);

  const onReady = useCallback(
    (handle: GridHandle) => {
      handleRef.current = handle;
      onGridReady(handle);
    },
    [onGridReady],
  );

  const onSelectionChange = useCallback((next: SelectionSummary | undefined) => {
    setSummary(next);
    const handle = handleRef.current;
    setFormulaText(handle === undefined ? '' : handle.getActiveCellText());
  }, []);

  const commitFormula = useCallback(() => {
    const handle = handleRef.current;
    if (handle === undefined) return;
    handle.setActiveCellValue(formulaText);
  }, [formulaText]);

  const paletteCommands = useMemo<readonly PaletteCommand[]>(() => {
    const base: PaletteCommand[] = [
      { id: 'new', category: copy.categoryFile, label: copy.newWorkbook, shortcut: `${mod}N`, run: props.onNew },
      { id: 'open', category: copy.categoryFile, label: copy.open, shortcut: `${mod}O`, run: props.onOpen },
      { id: 'save', category: copy.categoryFile, label: copy.save, shortcut: `${mod}S`, run: props.onSave },
      {
        id: 'save-as',
        category: copy.categoryFile,
        label: copy.saveAs,
        shortcut: `${mod}${shiftKey}S`,
        run: props.onSaveAs,
      },
      { id: 'import-csv', category: copy.categoryFile, label: copy.importCsv, run: props.onImportCsv },
      { id: 'export-csv', category: copy.categoryFile, label: copy.exportCsv, run: props.onExportCsv },
    ];
    if (props.onPageSetupPdf !== undefined) {
      base.push({
        id: 'pdf',
        category: copy.categoryFile,
        label: copy.pageSetupTitle,
        shortcut: `${mod}P`,
        run: props.onPageSetupPdf,
      });
    }
    base.push(
      {
        id: 'undo',
        category: copy.categoryEdit,
        label: copy.actionUndo,
        shortcut: `${mod}Z`,
        run: () => handleRef.current?.undo(),
      },
      {
        id: 'redo',
        category: copy.categoryEdit,
        label: copy.actionRedo,
        shortcut: isMac ? `${mod}${shiftKey}Z` : 'Ctrl+Y',
        run: () => handleRef.current?.redo(),
      },
      { id: 'find', category: copy.categoryEdit, label: copy.search, shortcut: `${mod}F`, run: openFind },
      { id: 'replace', category: copy.categoryEdit, label: copy.searchReplaceOne, shortcut: `${mod}H`, run: openReplace },
      {
        id: 'insert-chart',
        category: copy.categoryInsert,
        label: copy.chartInsert,
        shortcut: `${mod}${shiftKey}G`,
        run: () => handleRef.current?.insertChart(),
      },
    );
    if (props.extraCommands !== undefined) {
      base.push(...props.extraCommands);
    }
    base.push(
      {
        id: 'theme',
        category: copy.categoryView,
        label: copy.themeSwitchAction,
        keywords: 'dark light theme clair sombre',
        run: cycleTheme,
      },
      {
        id: 'shortcuts',
        category: copy.categoryView,
        label: copy.shortcutsTitle,
        shortcut: `${mod}/`,
        run: () => setShortcutsOpen(true),
      },
    );
    return base;
  }, [
    copy,
    cycleTheme,
    isMac,
    mod,
    openFind,
    openReplace,
    props.extraCommands,
    props.onExportCsv,
    props.onImportCsv,
    props.onNew,
    props.onOpen,
    props.onPageSetupPdf,
    props.onSave,
    props.onSaveAs,
    shiftKey,
  ]);

  const shortcutGroups = useMemo<readonly ShortcutGroup[]>(
    () => [
      {
        title: copy.categoryFile,
        items: [
          { label: copy.newWorkbook, keys: `${mod}N` },
          { label: copy.open, keys: `${mod}O` },
          { label: copy.save, keys: `${mod}S` },
          { label: copy.saveAs, keys: `${mod}${shiftKey}S` },
          { label: copy.pageSetupTitle, keys: `${mod}P` },
        ],
      },
      {
        title: copy.categoryEdit,
        items: [
          { label: copy.actionUndo, keys: `${mod}Z` },
          { label: copy.actionRedo, keys: isMac ? `${mod}${shiftKey}Z` : 'Ctrl+Y' },
          { label: copy.search, keys: `${mod}F` },
          { label: copy.searchReplaceOne, keys: `${mod}H` },
          { label: copy.pasteSpecialTitle, keys: `${mod}${shiftKey}V` },
          { label: copy.flashFillLabel, keys: `${mod}E` },
          { label: copy.hyperlinkTitle, keys: `${mod}K` },
          { label: copy.shortcutClipboard, keys: `${mod}X / C / V` },
          { label: copy.shortcutSelectAll, keys: `${mod}A` },
        ],
      },
      {
        title: copy.categoryInsert,
        items: [
          { label: copy.chartInsert, keys: `${mod}${shiftKey}G` },
          { label: copy.tableDialogTitle, keys: `${mod}T` },
          { label: copy.pivotDialogTitle, keys: `${mod}${shiftKey}D` },
          { label: copy.commentDialogTitle, keys: `${mod}${shiftKey}M` },
        ],
      },
      {
        title: `${copy.categoryAnalysis} & ${copy.categoryView}`,
        items: [
          { label: copy.goalSeekTitle, keys: `${mod}${shiftKey}K` },
          { label: copy.solverTitle, keys: `${mod}${shiftKey}L` },
          { label: copy.auditDialogTitle, keys: `${mod}${shiftKey}A` },
          { label: copy.auditShowFormulas, keys: `${mod}\`` },
          { label: copy.paletteTitle, keys: `${mod}${shiftKey}P` },
          { label: copy.shortcutsButton, keys: `${mod}/` },
          { label: copy.shortcutZoom, keys: `${mod}+ / - / 0` },
        ],
      },
    ],
    [copy, isMac, mod, shiftKey],
  );

  const themeLabel =
    themeMode === 'dark' ? copy.themeDark : themeMode === 'light' ? copy.themeLight : copy.themeSystem;

  return (
    <div className="cf-shell" data-theme={themeMode === 'system' ? undefined : themeMode}>
      <header className="cf-header">
        <div className="cf-identity">
          <span className="cf-logo" aria-hidden="true">
            CF
          </span>
          <span className="cf-document">
            <span className="cf-document-name">{props.documentName}</span>
            {props.dirty ? <span className="cf-dirty" title={copy.unsavedChanges} /> : null}
          </span>
        </div>
        <nav className="cf-actions">
          <div className="cf-action-group">
            <button type="button" className="cf-button" onClick={props.onNew} title={`${copy.newWorkbook} (${mod}N)`}>
              <IconFilePlus />
              <span>{copy.newWorkbook}</span>
            </button>
            <button type="button" className="cf-button" onClick={props.onOpen} title={`${copy.open} (${mod}O)`}>
              <IconFolderOpen />
              <span>{copy.open}</span>
            </button>
            <button
              type="button"
              className="cf-button cf-button-primary"
              onClick={props.onSave}
              title={`${copy.save} (${mod}S)`}
            >
              <IconSave />
              <span>{copy.save}</span>
            </button>
            <button
              type="button"
              className="cf-button"
              onClick={props.onSaveAs}
              title={`${copy.saveAs} (${mod}${shiftKey}S)`}
            >
              <IconSaveAs />
              <span>{copy.saveAs}</span>
            </button>
          </div>
          <div className="cf-action-group">
            <button type="button" className="cf-button" onClick={props.onImportCsv} title={copy.csvImportTitle}>
              <IconUpload />
              <span>{copy.importCsv}</span>
            </button>
            <button type="button" className="cf-button" onClick={props.onExportCsv} title={copy.csvExportTitle}>
              <IconDownload />
              <span>{copy.exportCsv}</span>
            </button>
            {props.onPageSetupPdf === undefined ? null : (
              <button
                type="button"
                className="cf-button"
                onClick={props.onPageSetupPdf}
                title={`${copy.pageSetupTitle} (${mod}P)`}
              >
                <IconPdf />
                <span>{copy.pageSetupPdfButton}</span>
              </button>
            )}
            <button
              type="button"
              className="cf-button"
              onClick={() => handleRef.current?.insertChart()}
              title={`${copy.chartInsert} (${mod}${shiftKey}G)`}
            >
              <IconChart />
              <span>{copy.chartInsert}</span>
            </button>
          </div>
          <div className="cf-action-group">
            {props.updateBadge !== undefined ? (
              <button
                type="button"
                className={`cf-update-pill cf-update-${props.updateBadge.tone}`}
                onClick={props.updateBadge.onClick}
                title={props.updateBadge.title}
              >
                {props.updateBadge.label}
              </button>
            ) : null}
            <button
              type="button"
              className={`cf-button cf-icon-only${findOpen ? ' cf-button-active' : ''}`}
              onClick={() => (findOpen ? setFindOpen(false) : openFind())}
              aria-label={copy.search}
              title={`${copy.search} (${mod}F)`}
            >
              <IconSearch />
            </button>
            <button
              type="button"
              className="cf-palette-trigger"
              onClick={() => setPaletteOpen(true)}
              title={`${copy.paletteTitle} (${mod}${shiftKey}P)`}
            >
              <IconCommand size={13} />
              <span>{copy.paletteButton}</span>
              <kbd className="cf-kbd">{`${mod}${shiftKey}P`}</kbd>
            </button>
            <button
              type="button"
              className="cf-button cf-icon-only"
              onClick={() => setShortcutsOpen(true)}
              aria-label={copy.shortcutsButton}
              title={`${copy.shortcutsTitle} (${mod}/)`}
            >
              <IconKeyboard />
            </button>
            <button
              type="button"
              className="cf-button cf-icon-only"
              onClick={cycleTheme}
              aria-label={themeLabel}
              title={themeLabel}
            >
              {themeMode === 'dark' ? (
                <IconMoon />
              ) : themeMode === 'light' ? (
                <IconSun />
              ) : (
                <IconContrast />
              )}
            </button>
          </div>
        </nav>
      </header>

      {findOpen ? (
        <div className="cf-search" role="search" key={findEpoch}>
          <IconSearch size={14} />
          <input
            className="cf-search-input"
            type="search"
            autoFocus
            value={findQuery}
            placeholder={copy.searchPlaceholder}
            aria-label={copy.search}
            spellCheck={false}
            onChange={(event) => changeFindQuery(event.target.value)}
            onKeyDown={(event) => {
              if (event.key === 'Enter') {
                event.preventDefault();
                findNextMatch();
              }
              if (event.key === 'Escape') {
                event.preventDefault();
                setFindOpen(false);
              }
            }}
          />
          <button
            type="button"
            className="cf-button cf-button-sm"
            onClick={() => setReplaceOpen((open) => !open)}
            aria-label={copy.searchToggleReplace}
            title={copy.searchToggleReplace}
          >
            {replaceOpen ? '▾' : '▸'}
          </button>
          <button
            type="button"
            className="cf-button"
            onClick={findNextMatch}
            disabled={findQuery === ''}
          >
            {copy.searchNext}
          </button>
          {replaceOpen ? (
            <>
              <input
                className="cf-search-input cf-replace-input"
                type="text"
                value={replaceText}
                placeholder={copy.searchReplacePlaceholder}
                aria-label={copy.searchReplacePlaceholder}
                spellCheck={false}
                onChange={(event) => setReplaceText(event.target.value)}
                onKeyDown={(event) => {
                  if (event.key === 'Enter') {
                    event.preventDefault();
                    replaceCurrentMatch();
                  }
                  if (event.key === 'Escape') {
                    event.preventDefault();
                    setFindOpen(false);
                  }
                }}
              />
              <button
                type="button"
                className="cf-button"
                onClick={replaceCurrentMatch}
                disabled={findQuery === ''}
              >
                {copy.searchReplaceOne}
              </button>
              <button
                type="button"
                className="cf-button"
                onClick={replaceAllMatches}
                disabled={findQuery === ''}
              >
                {copy.searchReplaceAll}
              </button>
            </>
          ) : null}
          <label className="cf-search-option">
            <input
              type="checkbox"
              checked={findMatchCase}
              onChange={(event) => {
                setFindMatchCase(event.target.checked);
                findAnchorRef.current = undefined;
                lastMatchRef.current = undefined;
                setFindMessage(undefined);
              }}
            />
            <span>{copy.searchMatchCase}</span>
          </label>
          <label className="cf-search-option">
            <input
              type="checkbox"
              checked={findEntireCell}
              onChange={(event) => {
                setFindEntireCell(event.target.checked);
                findAnchorRef.current = undefined;
                lastMatchRef.current = undefined;
                setFindMessage(undefined);
              }}
            />
            <span>{copy.searchEntireCell}</span>
          </label>
          <label className="cf-search-option">
            <input
              type="checkbox"
              checked={findInFormulas}
              onChange={(event) => {
                setFindInFormulas(event.target.checked);
                findAnchorRef.current = undefined;
                lastMatchRef.current = undefined;
                setFindMessage(undefined);
              }}
            />
            <span>{copy.searchInFormulas}</span>
          </label>
          <span className="cf-search-status" role="status">
            {findMessage ?? ''}
          </span>
          <button
            type="button"
            className="cf-strip-close"
            onClick={() => setFindOpen(false)}
            aria-label={copy.searchClose}
          >
            <IconClose size={14} />
          </button>
        </div>
      ) : null}

      {props.notice === undefined ? null : (
        <div className="cf-strip cf-strip-notice" role="status">
          <span>{props.notice}</span>
          <button
            type="button"
            className="cf-strip-close"
            onClick={props.onDismissNotice}
            aria-label={copy.dismiss}
          >
            ×
          </button>
        </div>
      )}

      {props.warning === undefined || props.warning.length === 0 ? null : (
        <div className="cf-strip cf-strip-warning" role="alert">
          <strong>{copy.compatibility} :</strong>
          <ul>
            {props.warning.map((line) => (
              <li key={line}>{line}</li>
            ))}
          </ul>
        </div>
      )}

      <div className="cf-formula-bar">
        <label className="cf-reference" aria-label={copy.cellReference}>
          <span className="cf-reference-value">{summary?.a1 ?? ''}</span>
        </label>
        <span className="cf-formula-sign" aria-hidden="true">
          fx
        </span>
        <input
          className="cf-formula-input"
          value={formulaText}
          placeholder={copy.formulaBarPlaceholder}
          spellCheck={false}
          onChange={(event) => setFormulaText(event.target.value)}
          onKeyDown={(event) => {
            if (event.key === 'Enter') {
              event.preventDefault();
              commitFormula();
            }
            if (event.key === 'Escape') {
              setFormulaText(handleRef.current?.getActiveCellText() ?? '');
            }
          }}
        />
      </div>

      <main className="cf-workspace-main">
        <div className="cf-grid-host">
          <CellForgeGrid
            locale={props.locale}
            appVersion={props.appVersion}
            onReady={onReady}
            onSelectionChange={onSelectionChange}
            onDirtyChange={props.onDirtyChange}
            {...(props.onDocumentEdit === undefined ? {} : { onDocumentEdit: props.onDocumentEdit })}
            {...(props.onOpenHyperlink === undefined ? {} : { onOpenHyperlink: props.onOpenHyperlink })}
            {...(props.onValidationRejected === undefined ? {} : { onValidationRejected: props.onValidationRejected })}
            {...(props.onProtectionRejected === undefined ? {} : { onProtectionRejected: props.onProtectionRejected })}
            {...(props.onEditComment === undefined ? {} : { onEditComment: props.onEditComment })}
            {...(props.onEditThreadedComment === undefined
              ? {}
              : { onEditThreadedComment: props.onEditThreadedComment })}
            {...(props.onEditDrawing === undefined ? {} : { onEditDrawing: props.onEditDrawing })}
            {...(props.auditArrows === undefined ? {} : { auditArrows: props.auditArrows })}
          />
        </div>
        {props.sidePanel ?? null}
      </main>

      <footer className="cf-status">
        <span className="cf-status-left">
          <span className="cf-status-pill">{copy.statusEmpty}</span>
        </span>
        <span className="cf-status-metrics">
          {summary === undefined || summary.count === 0 ? null : (
            <>
              <span className="cf-metric-chip">
                {copy.statusCount} : <strong>{summary.count}</strong>
              </span>
              {summary.numericCount > 0 ? (
                <>
                  <span className="cf-metric-chip">
                    {copy.statusSum} : <strong>{formatNumber(summary.sum, props.locale)}</strong>
                  </span>
                  <span className="cf-metric-chip">
                    {copy.statusAverage} : <strong>{formatNumber(summary.average, props.locale)}</strong>
                  </span>
                </>
              ) : null}
            </>
          )}
          <button
            type="button"
            className="cf-status-shortcut-btn"
            onClick={() => setShortcutsOpen(true)}
            title={copy.shortcutsTitle}
          >
            <span>{copy.shortcutsButton}</span>
            <kbd className="cf-kbd">{`${mod}/`}</kbd>
          </button>
        </span>
      </footer>

      <CommandPalette
        open={paletteOpen}
        copy={copy}
        commands={paletteCommands}
        onClose={() => setPaletteOpen(false)}
      />
      <ShortcutsDialog
        open={shortcutsOpen}
        copy={copy}
        groups={shortcutGroups}
        onClose={() => setShortcutsOpen(false)}
      />
    </div>
  );
}

/**
 * Formats an aggregate for display, keeping it short.
 *
 * @param value Number to render.
 * @param locale Interface locale.
 * @returns A localized number with at most two decimals.
 */
function formatNumber(value: number, locale: GridLocale): string {
  return new Intl.NumberFormat(locale === 'en' ? 'en-US' : 'fr-FR', {
    maximumFractionDigits: 2,
  }).format(value);
}
