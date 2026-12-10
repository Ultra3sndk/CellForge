/**
 * Dedicated Web Worker offloading heavy `.xlsx` / CSV / PDF I/O and
 * Goal Seek / Solver computations off the Electron renderer UI thread.
 */

import {
  goalSeekWorkbook,
  solveWorkbook,
  type SolverModel,
  type SolverOutcome,
  type WorkbookGoalSeek,
  type WorkbookGoalSeekResult,
} from '@cellforge/engine';
import type { WorkbookModel } from '@cellforge/model';
import {
  EncryptedWorkbookError,
  csvToWorkbook,
  readWorkbook,
  workbookToCsv,
  workbookToPdf,
  writeWorkbook,
  type CompatibilityReport,
  type CsvDialect,
  type CsvExport,
  type EncryptedWorkbookErrorReason,
  type PdfExport,
  type PdfExportOptions,
  type ReadCsvOptions,
  type ReadWorkbookOptions,
  type ReadWorkbookResult,
} from '@cellforge/xlsx-io';

export type IoWorkerRequest =
  | { id: number; op: 'readWorkbook'; bytes: Uint8Array; options?: ReadWorkbookOptions }
  | { id: number; op: 'writeWorkbook'; model: WorkbookModel; report?: CompatibilityReport; password?: string }
  | { id: number; op: 'workbookToPdf'; model: WorkbookModel; options?: PdfExportOptions }
  | { id: number; op: 'csvToWorkbook'; text: string; options?: ReadCsvOptions }
  | { id: number; op: 'workbookToCsv'; model: WorkbookModel; options?: CsvDialect & { sheetIndex?: number } }
  | { id: number; op: 'goalSeek'; model: WorkbookModel; request: WorkbookGoalSeek; apply?: boolean }
  | { id: number; op: 'solve'; model: WorkbookModel; solverModel: SolverModel; apply?: boolean };

export type IoWorkerResponse =
  | { id: number; ok: true; op: 'readWorkbook'; result: ReadWorkbookResult }
  | { id: number; ok: true; op: 'writeWorkbook'; bytes: Uint8Array; report?: CompatibilityReport }
  | { id: number; ok: true; op: 'workbookToPdf'; result: PdfExport }
  | { id: number; ok: true; op: 'csvToWorkbook'; model: WorkbookModel }
  | { id: number; ok: true; op: 'workbookToCsv'; result: CsvExport }
  | { id: number; ok: true; op: 'goalSeek'; result: WorkbookGoalSeekResult; model: WorkbookModel }
  | { id: number; ok: true; op: 'solve'; outcome: SolverOutcome; model: WorkbookModel }
  | {
      id: number;
      ok: false;
      errorName: string;
      errorMessage: string;
      errorReason?: EncryptedWorkbookErrorReason;
    };

function transferableOf(bytes: Uint8Array): Transferable[] {
  if (bytes.byteOffset === 0 && bytes.byteLength === bytes.buffer.byteLength) {
    return [bytes.buffer];
  }
  return [];
}

self.addEventListener('message', async (event: MessageEvent<IoWorkerRequest>) => {
  const req = event.data;
  try {
    switch (req.op) {
      case 'readWorkbook': {
        const result = await readWorkbook(req.bytes, req.options);
        const reply: IoWorkerResponse = { id: req.id, ok: true, op: 'readWorkbook', result };
        self.postMessage(reply);
        return;
      }
      case 'writeWorkbook': {
        const report = req.report;
        const bytes = await writeWorkbook(req.model, {
          ...(report === undefined ? {} : { report }),
          ...(req.password === undefined ? {} : { password: req.password }),
        });
        const reply: IoWorkerResponse = {
          id: req.id,
          ok: true,
          op: 'writeWorkbook',
          bytes,
          ...(report === undefined ? {} : { report }),
        };
        self.postMessage(reply, { transfer: transferableOf(bytes) });
        return;
      }
      case 'workbookToPdf': {
        const result = workbookToPdf(req.model, req.options);
        const reply: IoWorkerResponse = { id: req.id, ok: true, op: 'workbookToPdf', result };
        self.postMessage(reply, { transfer: transferableOf(result.bytes) });
        return;
      }
      case 'csvToWorkbook': {
        const model = csvToWorkbook(req.text, req.options);
        const reply: IoWorkerResponse = { id: req.id, ok: true, op: 'csvToWorkbook', model };
        self.postMessage(reply);
        return;
      }
      case 'workbookToCsv': {
        const result = workbookToCsv(req.model, req.options);
        const reply: IoWorkerResponse = { id: req.id, ok: true, op: 'workbookToCsv', result };
        self.postMessage(reply);
        return;
      }
      case 'goalSeek': {
        const result = goalSeekWorkbook(req.model, req.request, { apply: req.apply === true });
        const reply: IoWorkerResponse = { id: req.id, ok: true, op: 'goalSeek', result, model: req.model };
        self.postMessage(reply);
        return;
      }
      case 'solve': {
        const outcome = solveWorkbook(req.model, req.solverModel, { apply: req.apply === true });
        const reply: IoWorkerResponse = { id: req.id, ok: true, op: 'solve', outcome, model: req.model };
        self.postMessage(reply);
        return;
      }
    }
  } catch (caught) {
    const reply: IoWorkerResponse = {
      id: req.id,
      ok: false,
      errorName: caught instanceof Error ? caught.name : 'Error',
      errorMessage: caught instanceof Error ? caught.message : String(caught),
      ...(caught instanceof EncryptedWorkbookError ? { errorReason: caught.reason } : {}),
    };
    self.postMessage(reply);
  }
});
