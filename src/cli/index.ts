import { runCli } from './migrate-sheetjs';
import type { CliFileSystem } from './migrate-sheetjs';

interface NodeProcess {
  argv: string[];
  exitCode?: number;
  stdout: { write(text: string): unknown };
  stderr: { write(text: string): unknown };
  getBuiltinModule(id: string): unknown;
}

const nodeProcess = (globalThis as unknown as { process: NodeProcess }).process;

nodeProcess.exitCode = runCli(nodeProcess.argv.slice(2), {
  fs: nodeProcess.getBuiltinModule('node:fs') as CliFileSystem,
  stdout: text => nodeProcess.stdout.write(text),
  stderr: text => nodeProcess.stderr.write(text),
});
