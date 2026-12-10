/**
 * Renderer client for the off-thread I/O & solver Web Worker.
 *
 * Uses Vite's inline Blob worker (`?worker&inline`) so the worker starts cleanly
 * both on `http://localhost:5173` (dev) and on `file://.../app.asar` (packaged
 * Electron) without cross-origin `file://` errors. Transparently falls back to
 * in-process async calls when running in Node/jsdom tests or if Worker startup
 * is unavailable.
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
  ArchiveLimitError,
  EncryptedWorkbookError,
  PdfExportError,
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
  type WriteWorkbookOptions,
} from '@cellforge/xlsx-io';

import type { IoWorkerRequest, IoWorkerResponse } from './io-worker.js';

interface PendingCall {
  resolve: (response: IoWorkerResponse) => void;
  reject: (error: Error) => void;
}

function reviveError(name: string, message: string, reason?: EncryptedWorkbookErrorReason): Error {
  if (name === 'ArchiveLimitError') return new ArchiveLimitError(message);
  if (name === 'PdfExportError') return new PdfExportError(message);
  if (name === 'EncryptedWorkbookError') {
    return new EncryptedWorkbookError(reason ?? 'passwordRequired', message);
  }
  const error = new Error(message);
  error.name = name;
  return error;
}

let workerInstance: Worker | undefined;
let workerFailed = false;
let workerLoading: Promise<Worker | undefined> | undefined;
let nextRequestId = 1;
const pending = new Map<number, PendingCall>();

function canUseWorker(): boolean {
  if (workerFailed) return false;
  if (typeof Worker === 'undefined') return false;
  const mode = (import.meta as { env?: { MODE?: string; VITEST?: string | boolean } }).env;
  if (mode?.MODE === 'test' || mode?.VITEST) return false;
  return true;
}

async function getWorker(): Promise<Worker | undefined> {
  if (!canUseWorker()) return undefined;
  if (workerInstance !== undefined) return workerInstance;
  if (workerLoading !== undefined) return workerLoading;

  workerLoading = (async () => {
    try {
      const mod = await import('./io-worker.ts?worker&inline');
      const instance = new mod.default();
      instance.addEventListener('message', (event: MessageEvent<IoWorkerResponse>) => {
        const reply = event.data;
        const call = pending.get(reply.id);
        if (call === undefined) return;
        pending.delete(reply.id);
        if (!reply.ok) {
          call.reject(reviveError(reply.errorName, reply.errorMessage, reply.errorReason));
        } else {
          call.resolve(reply);
        }
      });
      instance.addEventListener('error', (event: ErrorEvent) => {
        workerFailed = true;
        workerInstance = undefined;
        const message = event.message || 'I/O worker failed';
        for (const [id, call] of pending) {
          pending.delete(id);
          call.reject(new Error(message));
        }
      });
      workerInstance = instance;
      return instance;
    } catch {
      workerFailed = true;
      return undefined;
    } finally {
      workerLoading = undefined;
    }
  })();

  return workerLoading;
}

async function sendRequest<T extends Extract<IoWorkerResponse, { ok: true }>>(
  requestWithoutId:
    | Omit<Extract<IoWorkerRequest, { op: 'readWorkbook' }>, 'id'>
    | Omit<Extract<IoWorkerRequest, { op: 'writeWorkbook' }>, 'id'>
    | Omit<Extract<IoWorkerRequest, { op: 'workbookToPdf' }>, 'id'>
    | Omit<Extract<IoWorkerRequest, { op: 'csvToWorkbook' }>, 'id'>
    | Omit<Extract<IoWorkerRequest, { op: 'workbookToCsv' }>, 'id'>
    | Omit<Extract<IoWorkerRequest, { op: 'goalSeek' }>, 'id'>
    | Omit<Extract<IoWorkerRequest, { op: 'solve' }>, 'id'>,
): Promise<T | undefined> {
  const worker = await getWorker();
  if (worker === undefined) return undefined;
  const id = nextRequestId;
  nextRequestId += 1;
  return new Promise<T>((resolve, reject) => {
    pending.set(id, {
      resolve: (response) => resolve(response as T),
      reject,
    });
    worker.postMessage({ ...requestWithoutId, id });
  });
}

function syncReport(target: CompatibilityReport | undefined, updated: CompatibilityReport | undefined): void {
  if (target === undefined || updated === undefined) return;
  target.preserved = updated.preserved;
  target.degraded = updated.degraded;
  target.dropped = updated.dropped;
}

/** Terminates the shared I/O worker (for clean shutdown or tests). */
export function disposeIoWorker(): void {
  if (workerInstance !== undefined) {
    workerInstance.terminate();
    workerInstance = undefined;
  }
  for (const [id, call] of pending) {
    pending.delete(id);
    call.reject(new Error('I/O worker disposed'));
  }
}

export async function readWorkbookOffThread(
  bytes: Uint8Array,
  options?: ReadWorkbookOptions,
): Promise<ReadWorkbookResult> {
  const reply = await sendRequest<Extract<IoWorkerResponse, { ok: true; op: 'readWorkbook' }>>({
    op: 'readWorkbook',
    bytes,
    ...(options === undefined ? {} : { options }),
  });
  return reply !== undefined ? reply.result : readWorkbook(bytes, options);
}

export async function writeWorkbookOffThread(
  model: WorkbookModel,
  options: WriteWorkbookOptions = {},
): Promise<Uint8Array> {
  const reply = await sendRequest<Extract<IoWorkerResponse, { ok: true; op: 'writeWorkbook' }>>({
    op: 'writeWorkbook',
    model,
    ...(options.report === undefined ? {} : { report: options.report }),
    ...(options.password === undefined ? {} : { password: options.password }),
  });
  if (reply !== undefined) {
    syncReport(options.report, reply.report);
    return reply.bytes;
  }
  return writeWorkbook(model, options);
}

export async function workbookToPdfOffThread(
  model: WorkbookModel,
  options?: PdfExportOptions,
): Promise<PdfExport> {
  const reply = await sendRequest<Extract<IoWorkerResponse, { ok: true; op: 'workbookToPdf' }>>({
    op: 'workbookToPdf',
    model,
    ...(options === undefined ? {} : { options }),
  });
  return reply !== undefined ? reply.result : workbookToPdf(model, options);
}

export async function csvToWorkbookOffThread(
  text: string,
  options?: ReadCsvOptions,
): Promise<WorkbookModel> {
  const reply = await sendRequest<Extract<IoWorkerResponse, { ok: true; op: 'csvToWorkbook' }>>({
    op: 'csvToWorkbook',
    text,
    ...(options === undefined ? {} : { options }),
  });
  return reply !== undefined ? reply.model : csvToWorkbook(text, options);
}

export async function workbookToCsvOffThread(
  model: WorkbookModel,
  options?: CsvDialect & { sheetIndex?: number },
): Promise<CsvExport> {
  const reply = await sendRequest<Extract<IoWorkerResponse, { ok: true; op: 'workbookToCsv' }>>({
    op: 'workbookToCsv',
    model,
    ...(options === undefined ? {} : { options }),
  });
  return reply !== undefined ? reply.result : workbookToCsv(model, options);
}

export async function goalSeekOffThread(
  model: WorkbookModel,
  request: WorkbookGoalSeek,
  options: { apply?: boolean } = {},
): Promise<{ result: WorkbookGoalSeekResult; model: WorkbookModel }> {
  const reply = await sendRequest<Extract<IoWorkerResponse, { ok: true; op: 'goalSeek' }>>({
    op: 'goalSeek',
    model,
    request,
    ...(options.apply === undefined ? {} : { apply: options.apply }),
  });
  if (reply !== undefined) return { result: reply.result, model: reply.model };
  const result = goalSeekWorkbook(model, request, options);
  return { result, model };
}

export async function solveWorkbookOffThread(
  model: WorkbookModel,
  solverModel: SolverModel,
  options: { apply?: boolean } = {},
): Promise<{ outcome: SolverOutcome; model: WorkbookModel }> {
  const reply = await sendRequest<Extract<IoWorkerResponse, { ok: true; op: 'solve' }>>({
    op: 'solve',
    model,
    solverModel,
    ...(options.apply === undefined ? {} : { apply: options.apply }),
  });
  if (reply !== undefined) return { outcome: reply.outcome, model: reply.model };
  const outcome = solveWorkbook(model, solverModel, options);
  return { outcome, model };
}
