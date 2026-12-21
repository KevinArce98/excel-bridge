import { serveTasks } from './serve';
import type { WorkerScope } from './serve';
import { createTask } from './tasks';

serveTasks(self as unknown as WorkerScope, { create: createTask });
