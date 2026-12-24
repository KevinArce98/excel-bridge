import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { afterAll, afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { zlibSync } from 'fflate';
import { build } from 'esbuild';
import {
  ExcelWriter,
  dataValidation,
  definedNames,
  image,
  isExcelBridgeError,
  note,
  pageSetup,
  parseExcel,
  readImages,
  readNotes,
  readProtection,
  readTables,
  sheetProtection,
  sheetView,
  table,
  workbookProtection,
} from '../src';
import type { ExcelData } from '../src';
import { createWorkbookInWorker, parseExcelInWorker, terminateExcelWorker } from '../src/worker';
import { encodeReaderOptions, restoreError, serializeError } from '../src/worker/protocol';
import { serveTasks } from '../src/worker/serve';
import type { WorkerScope } from '../src/worker/serve';
import { ChannelWorker, NodeThreadWorker, errorEvent, started } from './helpers/workers';

const crcTable = Array.from({ length: 256 }, (_, n) => {
  let c = n;
  for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
  return c >>> 0;
});
const crc32 = (bytes: Uint8Array) => {
  let crc = 0xffffffff;
  for (const byte of bytes) crc = crcTable[(crc ^ byte) & 0xff] ^ (crc >>> 8);
  return (crc ^ 0xffffffff) >>> 0;
};
const uint32 = (value: number) => [
  (value >>> 24) & 0xff,
  (value >>> 16) & 0xff,
  (value >>> 8) & 0xff,
  value & 0xff,
];
const chunk = (type: string, data: number[]) => {
  const typed = [...type].map(character => character.charCodeAt(0)).concat(data);
  return [...uint32(data.length), ...typed, ...uint32(crc32(Uint8Array.from(typed)))];
};
const png = Uint8Array.from([
  0x89,
  0x50,
  0x4e,
  0x47,
  0x0d,
  0x0a,
  0x1a,
  0x0a,
  ...chunk('IHDR', [...uint32(2), ...uint32(2), 8, 2, 0, 0, 0]),
  ...chunk('IDAT', [...zlibSync(new Uint8Array(2 * 7))]),
  ...chunk('IEND', []),
]);

const richSheets = (): ExcelData[] => [
  {
    data: [
      ['Region', 'Units', 'When'],
      ['North', 10, new Date(2024, 0, 15)],
      ['South', 20, new Date(2024, 1, 1)],
    ],
    styles: { '0-0': { bold: true, background: '#DDEBF7' } },
    validations: [dataValidation.list('A2:A3', ['North', 'South'])],
    conditionalFormats: [{ type: 'dataBar', range: 'B2:B3' }],
    hyperlinks: [{ range: 'A2', url: 'https://example.com' }],
    images: [image(png, 'E2'), image(png.buffer, 'E5:F6', { name: 'Logo' })],
    notes: [note('B1', 'Units sold', { author: 'Ann' })],
    tables: [table('A1:C3', { name: 'Sales' })],
    options: {
      name: 'Sales',
      freezePane: { row: 1 },
      view: sheetView({ zoom: 120 }),
      pageSetup: pageSetup({ orientation: 'landscape', printTitleRows: '1:1' }),
      protection: sheetProtection({ password: 'secret' }),
    },
  },
  { data: [['Second']], options: { name: 'Other' } },
];

const writerOptions = {
  creator: 'Worker',
  definedNames: definedNames([{ name: 'Regions', refersTo: 'Sales!$A$2:$A$3' }]),
  protection: workbookProtection({ lockStructure: true }),
};

const allParts = {
  images: readImages(),
  notes: readNotes(),
  tables: readTables(),
  protection: readProtection(),
};

const expectedWorkbook = () =>
  parseExcel(new ExcelWriter(writerOptions).createWorkbookBuffer(richSheets()), allParts);

const withoutDates = (workbook: unknown) =>
  JSON.parse(
    JSON.stringify(workbook, (key, value) =>
      key === 'created' || key === 'modified' ? undefined : value
    )
  );

afterEach(() => {
  terminateExcelWorker();
  vi.unstubAllGlobals();
  started.length = 0;
});

describe('without a Worker global (Node)', () => {
  it('parses on this thread by default', async () => {
    const bytes = new ExcelWriter(writerOptions).createWorkbookBuffer(richSheets());

    expect(withoutDates(await parseExcelInWorker(bytes, allParts))).toEqual(
      withoutDates(expectedWorkbook())
    );
    expect(withoutDates(await parseExcelInWorker(new Blob([bytes as BlobPart]), allParts))).toEqual(
      withoutDates(expectedWorkbook())
    );
  });

  it('writes on this thread by default', async () => {
    const bytes = await createWorkbookInWorker(richSheets(), writerOptions);

    expect(withoutDates(parseExcel(bytes, allParts))).toEqual(withoutDates(expectedWorkbook()));
  });

  it('rejects with UNSUPPORTED when fallback is false', async () => {
    await expect(parseExcelInWorker(new Uint8Array(4), { fallback: false })).rejects.toMatchObject({
      code: 'UNSUPPORTED',
    });
    await expect(createWorkbookInWorker([], { fallback: false })).rejects.toThrow(
      'Web Workers are not available here: pass fallback: true to run on this thread'
    );
  });

  it('checks the input before running', async () => {
    await expect(parseExcelInWorker('nope' as never)).rejects.toThrow(
      'Expected a Blob, File, Uint8Array or ArrayBuffer'
    );
    await expect(createWorkbookInWorker({} as never)).rejects.toThrow(
      'sheets must be an array of sheets'
    );
    await expect(
      createWorkbookInWorker([], { transform: () => undefined } as never)
    ).rejects.toThrow('transform cannot run in a worker: use ExcelWriter on this thread');
  });
});

describe('with a Worker (in-process message channel)', () => {
  beforeEach(() => {
    vi.stubGlobal('Worker', ChannelWorker);
  });

  it('parses and writes through structured clone, keeping every feature', async () => {
    const bytes = await createWorkbookInWorker(richSheets(), writerOptions);
    const parsed = await parseExcelInWorker(bytes, allParts);

    expect(withoutDates(parsed)).toEqual(withoutDates(expectedWorkbook()));
    expect(parsed.sheets[0].data[1][2].value).toEqual(new Date(2024, 0, 15));
    expect(parsed.sheets[0].images?.[0].data).toBeInstanceOf(Uint8Array);
    expect(started.map(entry => [entry.url.startsWith('blob:'), entry.terminated])).toEqual([
      [true, false],
      [true, false],
    ]);
    expect(started.every(entry => entry.options?.type === 'module')).toBe(true);
  });

  it('starts one worker per direction and reuses it', async () => {
    const bytes = await createWorkbookInWorker([{ data: [['a']] }]);
    await createWorkbookInWorker([{ data: [['b']] }]);
    await Promise.all([parseExcelInWorker(bytes), parseExcelInWorker(bytes)]);

    expect(started).toHaveLength(2);
  });

  it('copies bytes by default and hands them over with transfer: true', async () => {
    const bytes = new ExcelWriter().createWorkbookBuffer([{ data: [['kept']] }]);
    await parseExcelInWorker(bytes);
    expect(bytes.byteLength).toBeGreaterThan(0);

    const buffer = bytes.slice().buffer;
    const parsed = await parseExcelInWorker(buffer, { transfer: true });
    expect(buffer.byteLength).toBe(0);
    expect(parsed.sheets[0].data[0][0].value).toBe('kept');

    const view = bytes.slice();
    await parseExcelInWorker(view, { transfer: true });
    expect(view.byteLength).toBe(0);
  });

  it('sends only the bytes of a view over a larger buffer', async () => {
    const bytes = new ExcelWriter().createWorkbookBuffer([{ data: [['view']] }]);
    const backing = new Uint8Array(bytes.length + 20);
    backing.set(bytes, 10);
    const view = backing.subarray(10, 10 + bytes.length);

    const parsed = await parseExcelInWorker(view, { transfer: true });
    expect(parsed.sheets[0].data[0][0].value).toBe('view');
    expect(backing.byteLength).toBe(bytes.length + 20);
  });

  it('rebuilds typed errors from the worker', async () => {
    const error = await parseExcelInWorker(new Uint8Array([1, 2, 3])).catch(caught => caught);
    expect(isExcelBridgeError(error)).toBe(true);
    expect(error).toMatchObject({ code: 'INVALID_FILE' });

    const limited = await parseExcelInWorker(
      new ExcelWriter().createWorkbookBuffer([{ data: [[1, 2, 3]] }]),
      { maxCells: 1 }
    ).catch(caught => caught);
    expect(limited).toMatchObject({ code: 'LIMIT_EXCEEDED', limit: 'maxCells' });

    await expect(
      createWorkbookInWorker([{ data: [[1]], notes: [{ note: { cell: 'A1' } }] as never }])
    ).rejects.toThrow('Create each entry of notes with note()');
    await expect(parseExcelInWorker(new Uint8Array(4), { images: true as never })).rejects.toThrow(
      'Create images with readImages() from excel-bridge'
    );
    await expect(
      createWorkbookInWorker([{ data: [[1]], images: [{ rebuild: 'image', data: {} }] as never }])
    ).rejects.toThrow('Create each entry of images with image()');
  });

  it('rejects input the structured clone cannot copy', async () => {
    await expect(createWorkbookInWorker([{ data: [[(() => 1) as never]] }])).rejects.toMatchObject({
      code: 'INVALID_INPUT',
    });
  });

  it('falls back to this thread when the worker fails, and starts a fresh worker next time', async () => {
    const bytes = new ExcelWriter().createWorkbookBuffer([{ data: [['ok']] }]);
    const pending = parseExcelInWorker(bytes);
    started[0].worker.dispatchEvent(errorEvent('blocked by Content-Security-Policy'));

    expect((await pending).sheets[0].data[0][0].value).toBe('ok');
    expect(started[0].terminated).toBe(true);
    expect((await parseExcelInWorker(bytes)).sheets[0].data[0][0].value).toBe('ok');
    expect(started.map(entry => entry.terminated)).toEqual([true, false]);
  });

  it('rejects pending requests when the worker fails and fallback is false', async () => {
    const pending = parseExcelInWorker(new Uint8Array(10), { fallback: false });
    started[0].worker.dispatchEvent(new Event('messageerror'));

    await expect(pending).rejects.toThrow(
      'The excel-bridge worker failed: a message could not be read'
    );
  });

  it('rejects pending requests on terminateExcelWorker()', async () => {
    const pending = createWorkbookInWorker([{ data: [['x']] }]);
    terminateExcelWorker();

    await expect(pending).rejects.toThrow(
      'terminateExcelWorker() stopped the worker before it answered'
    );
    expect(started[0].terminated).toBe(true);
  });

  it('uses the given workerUrl and shares one worker for both directions', async () => {
    const url = new URL('https://example.com/excel-bridge.worker.js');
    const bytes = await createWorkbookInWorker([{ data: [[1]] }], { workerUrl: url });
    await parseExcelInWorker(bytes, { workerUrl: url });

    expect(started.map(entry => entry.url)).toEqual([url.href]);
  });

  it('falls back when the Worker constructor throws', async () => {
    vi.stubGlobal(
      'Worker',
      class {
        constructor() {
          throw new Error('SecurityError');
        }
      }
    );
    const bytes = await createWorkbookInWorker([{ data: [['here']] }]);
    expect(parseExcel(bytes).sheets[0].data[0][0].value).toBe('here');
    await expect(
      createWorkbookInWorker([{ data: [['x']] }], {
        workerUrl: 'https://example.com/w.js',
        fallback: false,
      })
    ).rejects.toMatchObject({ code: 'UNSUPPORTED' });
  });
});

describe('serveTasks', () => {
  it('answers a task it does not run with an UNSUPPORTED error', async () => {
    const { port1, port2 } = new MessageChannel();
    serveTasks(port2 as unknown as WorkerScope, {});
    port2.start();
    const answer = new Promise<unknown>(resolve =>
      port1.addEventListener('message', event => resolve(event.data))
    );
    port1.start();
    port1.postMessage({ id: 7, task: 'parse', input: new Uint8Array(1), options: {} });

    expect(await answer).toEqual({
      id: 7,
      error: {
        name: 'ExcelBridgeError',
        message: 'This worker does not run the task "parse"',
        code: 'UNSUPPORTED',
      },
    });
    port1.close();
  });

  it('serializes plain errors and values', () => {
    expect(serializeError(new TypeError('bad'))).toEqual({ name: 'TypeError', message: 'bad' });
    expect(serializeError('text')).toEqual({ name: 'Error', message: 'text' });
    expect(restoreError({ name: 'TypeError', message: 'bad' })).toMatchObject({
      name: 'TypeError',
      message: 'bad',
    });
    expect(encodeReaderOptions({ maxCells: 5, images: readImages() })).toEqual({
      maxCells: 5,
      images: { kind: 'readImages' },
    });
  });
});

describe('in a real thread (node:worker_threads)', () => {
  const work = mkdtempSync(join(tmpdir(), 'excel-bridge-worker-'));

  afterAll(() => rmSync(work, { recursive: true, force: true }));

  beforeEach(() => {
    vi.stubGlobal('Worker', NodeThreadWorker);
  });

  it('runs the inline reader and writer workers', async () => {
    const bytes = await createWorkbookInWorker(richSheets(), writerOptions);
    const parsed = await parseExcelInWorker(new Blob([bytes as BlobPart]), allParts);

    expect(withoutDates(parsed)).toEqual(withoutDates(expectedWorkbook()));
    expect(started.map(entry => [entry.url.startsWith('blob:'), entry.terminated])).toEqual([
      [true, false],
      [true, false],
    ]);
  });

  it('runs the self-hosted worker file given as workerUrl', async () => {
    const script = join(work, 'excel-bridge.worker.js');
    const result = await build({
      entryPoints: [join(__dirname, '../src/worker/script.mts')],
      bundle: true,
      format: 'iife',
      platform: 'browser',
      write: false,
      logLevel: 'silent',
    });
    writeFileSync(script, result.outputFiles[0].text);
    const workerUrl = pathToFileURL(script);

    const bytes = await createWorkbookInWorker([{ data: [['self', 'hosted']] }], { workerUrl });
    const parsed = await parseExcelInWorker(bytes, { workerUrl });

    expect(parsed.sheets[0].data[0].map(cell => cell.value)).toEqual(['self', 'hosted']);
    expect(started.map(entry => [entry.url, entry.terminated])).toEqual([[workerUrl.href, false]]);
  });

  it('refs the worker while a request runs and unrefs it when idle', async () => {
    await createWorkbookInWorker([{ data: [[1]] }]);
    await createWorkbookInWorker([{ data: [[2]] }]);
    const worker = started[0].worker as NodeThreadWorker;

    expect(started).toHaveLength(1);
    expect(worker.refCounts).toEqual({ ref: 2, unref: 2 });
  });
});

describe('worker scripts', () => {
  it.each([
    ['reader-script', ['parse']],
    ['writer-script', ['create']],
    ['script', ['parse', 'create']],
  ])('%s serves %j on self', async (name, tasks) => {
    const listeners: Array<(event: { data: unknown }) => void> = [];
    const answers: unknown[] = [];
    vi.stubGlobal('self', {
      addEventListener: (_: string, listener: (event: { data: unknown }) => void) =>
        listeners.push(listener),
      postMessage: (message: unknown) => answers.push(message),
    });
    vi.resetModules();
    await import(`../src/worker/${name}.mts`);
    const bytes = new ExcelWriter().createWorkbookBuffer([{ data: [['s']] }]);
    listeners[0]({ data: { id: 1, task: 'parse', input: bytes, options: {} } });
    listeners[0]({ data: { id: 2, task: 'create', sheets: [{ data: [['s']] }], options: {} } });

    await vi.waitFor(() => expect(answers).toHaveLength(2));
    const served = answers
      .filter(answer => (answer as { result?: unknown }).result !== undefined)
      .map(answer => ((answer as { id: number }).id === 1 ? 'parse' : 'create'));
    expect(listeners).toHaveLength(1);
    expect(served.sort()).toEqual([...tasks].sort());
  });
});
