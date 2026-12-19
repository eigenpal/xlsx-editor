import { resolve } from 'node:path';
import { UsageError } from '../args.ts';
import { HELP, options, profile } from './options.ts';
import { followReads } from './watch-cli.ts';
import { checkWork, describeWork } from './work.ts';

const root = resolve(import.meta.dir, '../../..');
async function main(args: string[]): Promise<number> {
  if (args.length === 1 && (args[0] === '--help' || args[0] === '-h')) {
    console.log(HELP);
    return 0;
  }
  const controlled = profile(args);
  if (controlled) {
    const run = Bun.spawn(
      [process.execPath, 'scripts/bench/action-response/run.ts', ...controlled],
      {
        cwd: root,
        stdin: 'ignore',
        stdout: 'inherit',
        stderr: 'inherit',
      }
    );
    return run.exited;
  }
  const parsed = options(args);
  if (parsed.watch) {
    followReads(root, args);
    return 0;
  }
  if (parsed.mode === '--work' || parsed.mode === '--trace') {
    const result = await checkWork(root, parsed);
    const output =
      parsed.compare === undefined ? result.report : { ...result.review, failed: result.failed };
    console.log(parsed.json ? JSON.stringify(output) : describeWork(result));
    for (const line of result.diagnostics) console.error(line);
    return result.failed ? 1 : 0;
  }
  const { describeReads, inspectReads } = await import('./coverage.ts');
  const result = await inspectReads(root, parsed);
  console.log(parsed.json ? JSON.stringify(result.report) : describeReads(result, parsed));
  for (const line of result.diagnostics) console.error(line);
  return result.failed ? 1 : 0;
}

try {
  process.exitCode = await main(process.argv.slice(2));
} catch (error) {
  console.error(
    error instanceof UsageError
      ? error.message
      : 'Action checks could not finish. Check the source, dependencies and base revision.'
  );
  process.exitCode = error instanceof UsageError ? 2 : 1;
}
