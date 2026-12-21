import { readFileSync } from 'node:fs';
import { resolveObjectURL } from 'node:buffer';
import { fileURLToPath } from 'node:url';
import { Worker as ThreadWorker } from 'node:worker_threads';
import { serveTasks } from '../../src/worker/serve';
import type { WorkerScope, WorkerTasks } from '../../src/worker/serve';
import { createTask, parseTask } from '../../src/worker/tasks';

const THREAD_SCOPE = `
const { parentPort } = require('node:worker_threads');
globalThis.self = {
  addEventListener: (type, listener) => parentPort.on(type, data => listener({ data })),
  postMessage: (message, transfer) => parentPort.postMessage(message, transfer),
};
`;

export interface StartedWorker {
  url: string;
  options?: WorkerOptions;
  terminated: boolean;
  worker: EventTarget;
}

export const started: StartedWorker[] = [];

export const errorEvent = (message: string): Event =>
  Object.assign(new Event('error'), { message });

export class ChannelWorker extends EventTarget {
  static tasks: WorkerTasks = { parse: parseTask, create: createTask };
  readonly record: StartedWorker;
  private readonly port: MessagePort;

  constructor(url: string | URL, options?: WorkerOptions) {
    super();
    this.record = { url: String(url), options, terminated: false, worker: this };
    started.push(this.record);
    const { port1, port2 } = new MessageChannel();
    this.port = port1;
    port1.addEventListener('message', event =>
      this.dispatchEvent(new MessageEvent('message', { data: event.data }))
    );
    port1.start();
    serveTasks(port2 as unknown as WorkerScope, ChannelWorker.tasks);
    port2.start();
  }

  postMessage(message: unknown, transfer: Transferable[] = []): void {
    this.port.postMessage(message, transfer);
  }

  terminate(): void {
    this.record.terminated = true;
    this.port.close();
  }
}

const sourceOf = async (url: string): Promise<string> =>
  url.startsWith('blob:')
    ? ((await resolveObjectURL(url)?.text()) ?? '')
    : readFileSync(fileURLToPath(url), 'utf8');

export class NodeThreadWorker extends EventTarget {
  readonly record: StartedWorker;
  private readonly thread: Promise<ThreadWorker>;
  private refs = { ref: 0, unref: 0 };

  constructor(url: string | URL, options?: WorkerOptions) {
    super();
    this.record = { url: String(url), options, terminated: false, worker: this };
    started.push(this.record);
    this.thread = sourceOf(String(url)).then(source => {
      const thread = new ThreadWorker(THREAD_SCOPE + source, { eval: true });
      thread.on('message', data => this.dispatchEvent(new MessageEvent('message', { data })));
      thread.on('error', error => this.dispatchEvent(errorEvent(error.message)));
      return thread;
    });
  }

  get refCounts() {
    return { ...this.refs };
  }

  ref(): void {
    this.refs.ref++;
  }

  unref(): void {
    this.refs.unref++;
  }

  postMessage(message: unknown, transfer: Transferable[] = []): void {
    void this.thread.then(thread => thread.postMessage(message, transfer as never));
  }

  terminate(): void {
    this.record.terminated = true;
    void this.thread.then(thread => thread.terminate());
  }
}
