import { serveTasks } from './serve';
import type { WorkerScope } from './serve';
import { createTask, parseTask } from './tasks';

serveTasks(self as unknown as WorkerScope, { parse: parseTask, create: createTask });
