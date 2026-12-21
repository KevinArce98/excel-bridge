import readerWorkerSource from 'virtual:excel-bridge-reader-worker';
import writerWorkerSource from 'virtual:excel-bridge-writer-worker';
import { ExcelBridgeError, invalidInput } from '../core/errors';
import type { ExcelReaderOptions } from '../core/reader-limits';
import type { ParsedWorkbook } from '../reader';
import type { ExcelData, ExcelWriterOptions } from '../writer';
import {
  encodeReaderOptions,
  encodeSheets,
  encodeWriterOptions,
  ownedBuffer,
  restoreError,
} from './protocol';
import type { CreateRequest, ParseRequest, WorkerInput, WorkerResponse } from './protocol';

export interface WorkerOptions {
  workerUrl?: string | URL;
  fallback?: boolean;
}

export interface ParseInWorkerOptions extends ExcelReaderOptions, WorkerOptions {
  transfer?: boolean;
}

export interface CreateInWorkerOptions
  extends Omit<ExcelWriterOptions, 'transform'>, WorkerOptions {}

interface Pending {
  resolve: (value: unknown) => void;
  reject: (error: unknown) => void;
  runHere?: () => Promise<unknown>;
}

interface RunningWorker {
  worker: Worker & { ref?: () => void; unref?: () => void };
  pending: Map<number, Pending>;
  release: () => void;
}

type Request = Omit<ParseRequest, 'id'> | Omit<CreateRequest, 'id'>;

const running = new Map<string, RunningWorker>();
const broken = new Set<string>();
let nextId = 0;

const settle = (entry: Pending, error: unknown): void => {
  if (entry.runHere) entry.runHere().then(entry.resolve, entry.reject);
  else entry.reject(error);
};

const stop = (key: string): Pending[] => {
  const handle = running.get(key);
  if (!handle) return [];
  running.delete(key);
  handle.worker.terminate();
  handle.release();
  const pending = [...handle.pending.values()];
  handle.pending.clear();
  return pending;
};

const startWorker = (source: string, workerUrl?: string | URL) => {
  if (workerUrl !== undefined) {
    return { worker: new Worker(workerUrl, { type: 'module' }), release: () => undefined };
  }
  const url = URL.createObjectURL(new Blob([source], { type: 'text/javascript' }));
  try {
    return { worker: new Worker(url, { type: 'module' }), release: () => URL.revokeObjectURL(url) };
  } catch (error) {
    URL.revokeObjectURL(url);
    throw error;
  }
};

const connect = (
  name: string,
  source: string,
  workerUrl?: string | URL
): RunningWorker | undefined => {
  const key = workerUrl === undefined ? name : String(workerUrl);
  const known = running.get(key);
  if (known) return known;
  if (broken.has(key) || typeof Worker === 'undefined') return undefined;

  let started: ReturnType<typeof startWorker>;
  try {
    started = startWorker(source, workerUrl);
  } catch {
    broken.add(key);
    return undefined;
  }
  const handle: RunningWorker = { ...started, pending: new Map() };
  const fail = (reason: string) => {
    const error = new ExcelBridgeError('UNSUPPORTED', `The excel-bridge worker failed: ${reason}`);
    stop(key).forEach(entry => settle(entry, error));
  };
  handle.worker.addEventListener('message', (event: MessageEvent<WorkerResponse>) => {
    const response = event.data;
    const entry = handle.pending.get(response.id);
    if (!entry) return;
    handle.pending.delete(response.id);
    if (handle.pending.size === 0) handle.worker.unref?.();
    if ('error' in response) entry.reject(restoreError(response.error));
    else entry.resolve(response.result);
  });
  handle.worker.addEventListener('error', (event: ErrorEvent) => {
    event.preventDefault?.();
    fail(event.message || 'it could not start');
  });
  handle.worker.addEventListener('messageerror', () => fail('a message could not be read'));
  running.set(key, handle);
  return handle;
};

const send = <Result>(
  name: string,
  source: string,
  request: Request,
  transfer: Transferable[],
  options: WorkerOptions,
  runHere: () => Promise<Result>
): Promise<Result> => {
  const fallback = options.fallback !== false;
  const handle = connect(name, source, options.workerUrl);
  if (!handle) {
    return fallback
      ? runHere()
      : Promise.reject(
          new ExcelBridgeError(
            'UNSUPPORTED',
            'Web Workers are not available here: pass fallback: true to run on this thread'
          )
        );
  }
  return new Promise<unknown>((resolve, reject) => {
    const id = ++nextId;
    handle.pending.set(id, { resolve, reject, ...(fallback ? { runHere } : {}) });
    handle.worker.ref?.();
    try {
      handle.worker.postMessage({ ...request, id }, transfer);
    } catch (error) {
      handle.pending.delete(id);
      if (handle.pending.size === 0) handle.worker.unref?.();
      reject(
        invalidInput(
          `The input cannot be sent to a worker: ${error instanceof Error ? error.message : String(error)}`
        )
      );
    }
  }) as Promise<Result>;
};

const loadLibrary = () => import('excel-bridge');

const inputOf = (input: WorkerInput, transfer: boolean): [WorkerInput, Transferable[]] => {
  if (input instanceof Blob) return [input, []];
  if (input instanceof ArrayBuffer) return [input, transfer ? [input] : []];
  if (input instanceof Uint8Array) {
    const owned = ownedBuffer(input);
    if (owned) return [input, transfer ? [owned] : []];
    const copy = input.slice();
    return [copy, [copy.buffer]];
  }
  throw invalidInput('Expected a Blob, File, Uint8Array or ArrayBuffer');
};

export const parseExcelInWorker = async (
  input: WorkerInput,
  options: ParseInWorkerOptions = {}
): Promise<ParsedWorkbook> => {
  const { workerUrl, fallback, transfer, ...readerOptions } = options;
  const [message, transferList] = inputOf(input, transfer === true);
  return send<ParsedWorkbook>(
    'reader',
    readerWorkerSource,
    { task: 'parse', input: message, options: encodeReaderOptions(readerOptions) },
    transferList,
    { workerUrl, fallback },
    async () => {
      const { ExcelReader } = await loadLibrary();
      const bytes = input instanceof Blob ? new Uint8Array(await input.arrayBuffer()) : input;
      return new ExcelReader(readerOptions).parseFromBuffer(bytes);
    }
  );
};

export const createWorkbookInWorker = async (
  sheets: ExcelData[],
  options: CreateInWorkerOptions = {}
): Promise<Uint8Array> => {
  const { workerUrl, fallback, ...writerOptions } = options;
  return send<Uint8Array>(
    'writer',
    writerWorkerSource,
    {
      task: 'create',
      sheets: encodeSheets(sheets),
      options: encodeWriterOptions(writerOptions),
    },
    [],
    { workerUrl, fallback },
    async () => {
      const { ExcelWriter } = await loadLibrary();
      return new ExcelWriter(writerOptions).createWorkbookBuffer(sheets);
    }
  );
};

export const terminateExcelWorker = (): void => {
  const stopped = new ExcelBridgeError(
    'UNSUPPORTED',
    'terminateExcelWorker() stopped the worker before it answered'
  );
  for (const key of running.keys()) stop(key).forEach(entry => entry.reject(stopped));
  broken.clear();
};

export type { ParsedWorkbook } from '../reader';
export type { ExcelData } from '../writer';
