/**
 * Page Setup and Vector PDF Export dialog.
 */

import {
  DEFAULT_PAPER_CODE,
  MARGIN_PRESETS,
  NORMAL_MARGINS,
  PAPER_SIZES,
  cellDisplayText,
  cloneWorkbook,
  computePrintLayout,
  getPageSetup,
  setPageSetup,
  toCellKey,
  type PageOrientation,
  type PageSetupModel,
  type WorkbookModel,
} from '@cellforge/model';
import { useEffect, useMemo, useRef, useState, type ReactElement } from 'react';

import type { GridCopy } from './i18n.js';

type MarginPresetKey = 'normal' | 'narrow' | 'wide';

/** Props of {@link PageSetupPdfDialog}. */
export interface PageSetupPdfDialogProps {
  copy: GridCopy;
  workbook: WorkbookModel;
  sheetIndex: number;
  onClose(): void;
  onSavePageSetup(setup: PageSetupModel): void;
  onExportPdf(setup: PageSetupModel): Promise<void>;
  onPrint?(setup: PageSetupModel): Promise<void>;
}

function detectMarginPreset(setup: PageSetupModel): MarginPresetKey {
  const margins = setup.margins;
  if (margins === undefined) return 'normal';
  for (const key of ['normal', 'narrow', 'wide'] as const) {
    const preset = MARGIN_PRESETS[key];
    if (
      Math.abs(margins.left - preset.left) < 0.01 &&
      Math.abs(margins.right - preset.right) < 0.01 &&
      Math.abs(margins.top - preset.top) < 0.01 &&
      Math.abs(margins.bottom - preset.bottom) < 0.01
    ) {
      return key;
    }
  }
  return 'normal';
}

/**
 * Renders the Page Setup and PDF Export modal dialog.
 *
 * @param props Workbook snapshot, active sheet index, locale copy, and callbacks.
 * @returns The modal dialog element.
 */
export function PageSetupPdfDialog(props: PageSetupPdfDialogProps): ReactElement {
  const sheet = props.workbook.sheets[props.sheetIndex] ?? props.workbook.sheets[0];
  const initial = useMemo(() => (sheet === undefined ? {} : getPageSetup(sheet)), [sheet]);

  const [orientation, setOrientation] = useState<PageOrientation>(initial.orientation ?? 'portrait');
  const [paperSize, setPaperSize] = useState<number>(initial.paperSize ?? DEFAULT_PAPER_CODE);
  const [fitToPage, setFitToPage] = useState<boolean>(initial.fitToPage === true);
  const [scale, setScale] = useState<number>(initial.scale ?? 100);
  const [fitToWidth, setFitToWidth] = useState<number>(initial.fitToWidth ?? 1);
  const [fitToHeight, setFitToHeight] = useState<number>(initial.fitToHeight ?? 0);
  const [marginPreset, setMarginPreset] = useState<MarginPresetKey>(() => detectMarginPreset(initial));
  const [printGridlines, setPrintGridlines] = useState<boolean>(initial.printGridlines === true);
  const [printHeadings, setPrintHeadings] = useState<boolean>(initial.printHeadings === true);
  const [oddHeader, setOddHeader] = useState<string>(initial.headerFooter?.oddHeader ?? '');
  const [oddFooter, setOddFooter] = useState<string>(initial.headerFooter?.oddFooter ?? '');
  const [previewPageIdx, setPreviewPageIdx] = useState(0);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState<string | undefined>(undefined);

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

  const buildSetup = (): PageSetupModel => {
    const margins = { ...(MARGIN_PRESETS[marginPreset] ?? NORMAL_MARGINS) };
    const headerFooter =
      oddHeader.trim() !== '' || oddFooter.trim() !== ''
        ? {
            ...(initial.headerFooter ?? {}),
            ...(oddHeader.trim() === '' ? {} : { oddHeader }),
            ...(oddFooter.trim() === '' ? {} : { oddFooter }),
          }
        : undefined;
    return {
      ...initial,
      orientation,
      paperSize,
      fitToPage,
      scale: Math.max(10, Math.min(400, Math.round(scale) || 100)),
      fitToWidth: Math.max(0, Math.round(fitToWidth) || 0),
      fitToHeight: Math.max(0, Math.round(fitToHeight) || 0),
      margins,
      printGridlines,
      printHeadings,
      ...(headerFooter === undefined ? {} : { headerFooter }),
    };
  };

  const previewLayout = useMemo(() => {
    if (sheet === undefined) return undefined;
    try {
      const copy = cloneWorkbook(props.workbook);
      const target = copy.sheets[props.sheetIndex] ?? copy.sheets[0];
      if (target === undefined) return undefined;
      const draft = buildSetup();
      if (draft.headerFooter === undefined) delete draft.headerFooter;
      setPageSetup(target, draft);
      return computePrintLayout(copy, target);
    } catch {
      return undefined;
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [
    props.workbook,
    props.sheetIndex,
    orientation,
    paperSize,
    fitToPage,
    scale,
    fitToWidth,
    fitToHeight,
    marginPreset,
    printGridlines,
    printHeadings,
    oddHeader,
    oddFooter,
  ]);
  const previewPages = previewLayout?.pageCount ?? 0;
  const clampedPageIdx = Math.min(previewPageIdx, Math.max(0, previewPages - 1));
  const activePreviewPage = previewLayout?.pages[clampedPageIdx];

  const handleSave = (): void => {
    setError(undefined);
    try {
      props.onSavePageSetup(buildSetup());
      props.onClose();
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : String(caught));
    }
  };

  const handleExport = async (): Promise<void> => {
    setError(undefined);
    setBusy(true);
    try {
      await props.onExportPdf(buildSetup());
      props.onClose();
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : String(caught));
    } finally {
      setBusy(false);
    }
  };

  return (
    <div className="cf-dialog-backdrop" role="presentation" onClick={props.onClose}>
      <div
        className="cf-dialog cf-dialog-wide"
        role="dialog"
        aria-label={props.copy.pageSetupTitle}
        onClick={(event) => event.stopPropagation()}
      >
        <header className="cf-dialog-header">
          <h2>{props.copy.pageSetupTitle}</h2>
        </header>
        <div className="cf-dialog-body">
          <div className="cf-dialog-grid">
            <label className="cf-field">
              <span>{props.copy.pageOrientation}</span>
              <select
                value={orientation}
                onChange={(event) => setOrientation(event.target.value as PageOrientation)}
              >
                <option value="portrait">{props.copy.pagePortrait}</option>
                <option value="landscape">{props.copy.pageLandscape}</option>
              </select>
            </label>
            <label className="cf-field">
              <span>{props.copy.pagePaperSize}</span>
              <select value={paperSize} onChange={(event) => setPaperSize(Number(event.target.value))}>
                {PAPER_SIZES.map((paper) => (
                  <option key={paper.code} value={paper.code}>
                    {paper.name}
                  </option>
                ))}
              </select>
            </label>
            <label className="cf-field">
              <span>{props.copy.pageMargins}</span>
              <select
                value={marginPreset}
                onChange={(event) => setMarginPreset(event.target.value as MarginPresetKey)}
              >
                <option value="normal">{props.copy.pageMarginNormal}</option>
                <option value="narrow">{props.copy.pageMarginNarrow}</option>
                <option value="wide">{props.copy.pageMarginWide}</option>
              </select>
            </label>
            <label className="cf-field">
              <span>{props.copy.pageScalingMode}</span>
              <select
                value={fitToPage ? 'fit' : 'scale'}
                onChange={(event) => setFitToPage(event.target.value === 'fit')}
              >
                <option value="scale">{props.copy.pageScalePercent}</option>
                <option value="fit">{props.copy.pageFitToPage}</option>
              </select>
            </label>
          </div>

          {!fitToPage ? (
            <label className="cf-field">
              <span>{props.copy.pageScalePercent}</span>
              <input
                type="number"
                min={10}
                max={400}
                value={scale}
                onChange={(event) => setScale(Number(event.target.value))}
              />
            </label>
          ) : (
            <div className="cf-dialog-grid">
              <label className="cf-field">
                <span>{props.copy.pageFitWidth}</span>
                <input
                  type="number"
                  min={0}
                  max={99}
                  value={fitToWidth}
                  onChange={(event) => setFitToWidth(Number(event.target.value))}
                />
              </label>
              <label className="cf-field">
                <span>{props.copy.pageFitHeight}</span>
                <input
                  type="number"
                  min={0}
                  max={99}
                  value={fitToHeight}
                  onChange={(event) => setFitToHeight(Number(event.target.value))}
                />
              </label>
            </div>
          )}

          <div className="cf-dialog-grid">
            <label className="cf-field cf-field-inline">
              <input
                type="checkbox"
                checked={printGridlines}
                onChange={(event) => setPrintGridlines(event.target.checked)}
              />
              <span>{props.copy.pagePrintGridlines}</span>
            </label>
            <label className="cf-field cf-field-inline">
              <input
                type="checkbox"
                checked={printHeadings}
                onChange={(event) => setPrintHeadings(event.target.checked)}
              />
              <span>{props.copy.pagePrintHeadings}</span>
            </label>
          </div>

          <div className="cf-dialog-grid">
            <label className="cf-field">
              <span>{props.copy.pageHeader}</span>
              <input value={oddHeader} onChange={(event) => setOddHeader(event.target.value)} />
            </label>
            <label className="cf-field">
              <span>{props.copy.pageFooter}</span>
              <input value={oddFooter} onChange={(event) => setOddFooter(event.target.value)} />
            </label>
          </div>

          <div className="cf-dialog-result">
            <span>
              {props.copy.pagePreviewCount} : <strong>{previewPages}</strong>
            </span>
          </div>

          {previewLayout !== undefined && activePreviewPage !== undefined && sheet !== undefined ? (
            <section className="cf-dialog-section">
              <div className="cf-print-preview-bar">
                <h3>{props.copy.pagePreviewTitle}</h3>
                {previewPages > 1 ? (
                  <div className="cf-dialog-item-actions">
                    <button
                      type="button"
                      className="cf-button cf-button-sm"
                      disabled={clampedPageIdx <= 0}
                      onClick={() => setPreviewPageIdx((i) => Math.max(0, i - 1))}
                    >
                      {props.copy.pagePreviewPrev}
                    </button>
                    <span className="cf-dialog-item-meta">
                      {clampedPageIdx + 1} / {previewPages}
                    </span>
                    <button
                      type="button"
                      className="cf-button cf-button-sm"
                      disabled={clampedPageIdx >= previewPages - 1}
                      onClick={() => setPreviewPageIdx((i) => Math.min(previewPages - 1, i + 1))}
                    >
                      {props.copy.pagePreviewNext}
                    </button>
                  </div>
                ) : null}
              </div>
              <div className="cf-print-preview-stage">
                <div
                  className="cf-print-preview-paper"
                  style={{
                    aspectRatio: `${previewLayout.paper.widthPoints} / ${previewLayout.paper.heightPoints}`,
                  }}
                >
                  <div className="cf-print-preview-hf">
                    <span>{activePreviewPage.header.left}</span>
                    <span>{activePreviewPage.header.center}</span>
                    <span>{activePreviewPage.header.right}</span>
                  </div>
                  <table className={`cf-print-preview-grid${printGridlines ? ' cf-print-gridlines' : ''}`}>
                    <tbody>
                      {Array.from(
                        {
                          length: Math.min(
                            14,
                            activePreviewPage.range.end.row - activePreviewPage.range.start.row + 1,
                          ),
                        },
                        (_, rOff) => {
                          const rowIdx = activePreviewPage.range.start.row + rOff;
                          return (
                            <tr key={rowIdx}>
                              {Array.from(
                                {
                                  length: Math.min(
                                    8,
                                    activePreviewPage.range.end.col - activePreviewPage.range.start.col + 1,
                                  ),
                                },
                                (__, cOff) => {
                                  const colIdx = activePreviewPage.range.start.col + cOff;
                                  const cell = sheet.cells.get(toCellKey({ row: rowIdx, col: colIdx }));
                                  return <td key={colIdx}>{cell === undefined ? '' : cellDisplayText(cell)}</td>;
                                },
                              )}
                            </tr>
                          );
                        },
                      )}
                    </tbody>
                  </table>
                  <div className="cf-print-preview-hf">
                    <span>{activePreviewPage.footer.left}</span>
                    <span>{activePreviewPage.footer.center}</span>
                    <span>{activePreviewPage.footer.right}</span>
                  </div>
                </div>
              </div>
            </section>
          ) : null}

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
          <button type="button" className="cf-button" onClick={handleSave} disabled={busy}>
            {props.copy.pageSaveSetup}
          </button>
          {props.onPrint === undefined ? null : (
            <button
              type="button"
              className="cf-button"
              disabled={busy}
              onClick={() => {
                setBusy(true);
                void props.onPrint?.(buildSetup()).finally(() => setBusy(false));
              }}
            >
              {props.copy.pagePrintNow}
            </button>
          )}
          <button
            type="button"
            className="cf-button cf-button-primary"
            onClick={() => void handleExport()}
            disabled={busy}
          >
            {busy ? props.copy.dialogRunning : props.copy.pageExportPdf}
          </button>
        </footer>
      </div>
    </div>
  );
}
