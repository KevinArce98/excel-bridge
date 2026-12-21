import { ExcelBridgeError } from '../core/errors';
import { serializeError } from './protocol';
import type { WorkerRequest } from './protocol';
import type { TaskResult } from './tasks';

export interface WorkerScope {
  addEventListener(type: 'message', listener: (event: MessageEvent<WorkerRequest>) => void): void;
  postMessage(message: unknown, transfer?: Transferable[]): void;
}

export type WorkerTasks = {
  [Task in WorkerRequest['task']]?: (
    request: Extract<WorkerRequest, { task: Task }>
  ) => Promise<TaskResult>;
};

export const serveTasks = (scope: WorkerScope, tasks: WorkerTasks): void => {
  scope.addEventListener('message', async event => {
    const request = event.data;
    try {
      const run = tasks[request.task] as
        | ((request: WorkerRequest) => Promise<TaskResult>)
        | undefined;
      if (!run) {
        throw new ExcelBridgeError(
          'UNSUPPORTED',
          `This worker does not run the task "${request.task}"`
        );
      }
      const { result, transfer } = await run(request);
      scope.postMessage({ id: request.id, result }, transfer);
    } catch (error) {
      scope.postMessage({ id: request.id, error: serializeError(error) });
    }
  });
};
