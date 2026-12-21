import { watchInputs, watchQueue } from './watch.ts';

export function followReads(root: string, args: readonly string[]) {
  // Start a fresh process for every revision. A concurrent change invalidates a
  // result even when a check takes less time than the debounce interval.
  const queue = watchQueue({
    async run(_generation, signal) {
      const child = Bun.spawn(
        [process.execPath, import.meta.dir + '/main.ts', ...args.filter((a) => a !== '--watch')],
        {
          cwd: root,
          env: { ...process.env, XLSX_WATCH_CHILD: '1' },
          stdin: 'ignore',
          stdout: 'pipe',
          stderr: 'pipe',
          signal,
        }
      );
      const [code, output, diagnostics] = await Promise.all([
        child.exited,
        new Response(child.stdout).text(),
        new Response(child.stderr).text(),
      ]);
      return { code, output, diagnostics };
    },
    publish(generation, result) {
      console.error('Run ' + generation + ' exited with ' + result.code + '.');
      process.stderr.write(result.diagnostics);
      process.stdout.write(result.output);
    },
    superseded(generation) {
      console.error('Discarded superseded run ' + generation + '.');
    },
  });
  const close = watchInputs(
    root,
    () => queue.change(),
    () => {
      queue.close();
      process.exitCode = 1;
      console.error('Source monitoring stopped. Start the check again.');
    }
  );
  const finish = () => {
    queue.close();
    close();
  };
  process.once('SIGINT', finish);
  process.once('SIGTERM', finish);
  queue.change();
}
