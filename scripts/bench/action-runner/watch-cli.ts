import { spawn } from 'node:child_process';
import { mkdtempSync, rmSync } from 'node:fs';
import { constants, tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { watchInputs, watchQueue, type WatchResult } from './watch.ts';

/** How long processes of a finished check may take to leave before the watcher stops them. */
const GROUP_GRACE_MS = 1000;
/** How long the watcher waits for stopped processes and for the output pipes to close. */
const GROUP_STOP_MS = 2000;

type Environment = Record<string, string | undefined>;

/** True while a process of the group exists. EPERM means a member that we cannot signal. */
function groupAlive(group: number): boolean {
  try {
    process.kill(-group, 0);
    return true;
  } catch (error) {
    return (error as NodeJS.ErrnoException).code === 'EPERM';
  }
}

function stopGroup(group: number) {
  try {
    process.kill(-group, 'SIGKILL');
  } catch {
    // The group is already empty.
  }
}

async function groupLeft(group: number, ms: number, signal?: AbortSignal): Promise<boolean> {
  const end = performance.now() + ms;
  while (groupAlive(group)) {
    if (performance.now() >= end || signal?.aborted) return false;
    await Bun.sleep(20);
  }
  return true;
}

function within<T>(promise: Promise<T>, ms: number): Promise<T | undefined> {
  let timer: ReturnType<typeof setTimeout> | undefined;
  const late = new Promise<undefined>((done) => {
    timer = setTimeout(() => done(undefined), ms);
  });
  return Promise.race([promise, late]).finally(() => clearTimeout(timer));
}

/**
 * Run one check as a process that the watcher owns, and resolve after everything it
 * owns is gone. The child leads its own process group, so a terminal interrupt reaches
 * only the watcher, and a stop also reaches the processes that the child started. Its
 * temporary folder is private to the run and is removed after the group leaves. A
 * finished check that leaves processes fails, because its cleanup did not complete.
 * The signal stops the group at once: a forced stop discards the result.
 */
export async function ownedRun(
  command: readonly string[],
  cwd: string,
  env: Environment,
  signal: AbortSignal
): Promise<WatchResult> {
  const [file, ...args] = command;
  if (file === undefined) throw Error('A watched check needs a command.');
  const dir = mkdtempSync(join(resolve(tmpdir()), 'xlsx-watch-run-'));
  try {
    const child = spawn(file, args, {
      cwd,
      env: { ...env, TMPDIR: dir, TMP: dir, TEMP: dir },
      detached: true,
      stdio: ['ignore', 'pipe', 'pipe'],
    });
    let output = '';
    let diagnostics = '';
    child.stdout.setEncoding('utf8').on('data', (chunk: string) => (output += chunk));
    child.stderr.setEncoding('utf8').on('data', (chunk: string) => (diagnostics += chunk));
    const closed = new Promise<true>((done) => child.once('close', () => done(true)));
    const exited = new Promise<number>((done) => {
      child.once('exit', (code, name) =>
        done(code ?? 128 + ((name && constants.signals[name]) || 0))
      );
      child.once('error', () => done(1));
    });
    const group = child.pid;
    if (group === undefined) {
      await exited;
      return { code: 1, output: '', diagnostics: 'The work check did not start.\n' };
    }
    const abort = () => stopGroup(group);
    signal.addEventListener('abort', abort, { once: true });
    if (signal.aborted) abort();
    let code = await exited;
    const notes: string[] = [];
    if (!(await groupLeft(group, GROUP_GRACE_MS, signal))) {
      if (!signal.aborted) notes.push('The work check left processes. The watcher stopped them.');
      stopGroup(group);
      if (!(await groupLeft(group, GROUP_STOP_MS)))
        notes.push('Processes of the work check did not stop. Process group: ' + group + '.');
    }
    signal.removeEventListener('abort', abort);
    // A process outside the group can still hold a pipe. Do not wait for it forever.
    if ((await within(closed, GROUP_STOP_MS)) === undefined) {
      child.stdout.destroy();
      child.stderr.destroy();
      notes.push('A process outside the work check kept its output open.');
    }
    if (notes.length && code === 0) code = 1;
    return { code, output, diagnostics: diagnostics + notes.map((n) => n + '\n').join('') };
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
}

const SIGNALS = ['SIGINT', 'SIGTERM', 'SIGHUP'] as const;

/**
 * Check the latest revision of the sources under `root` with a fresh process for each
 * revision. A concurrent change invalidates a result even when a check takes less time
 * than the debounce interval. An interrupt waits for the active check and its cleanup.
 * A second interrupt, a termination or a hangup stops the check at once, and the
 * watcher still removes its processes and files before it exits.
 */
export function followCommand(root: string, command: readonly string[], env: Environment) {
  const queue = watchQueue({
    run: (_generation, signal) => ownedRun(command, root, env, signal),
    publish(generation, result) {
      console.error('Run ' + generation + ' exited with ' + result.code + '.');
      process.stderr.write(result.diagnostics);
      process.stdout.write(result.output);
    },
    superseded(generation) {
      console.error('Discarded superseded run ' + generation + '.');
    },
  });
  let stopping = false;
  function end(force: boolean) {
    closeInputs();
    const done = force ? queue.stop() : queue.close();
    void done.then(() => {
      for (const name of SIGNALS) process.off(name, onSignal);
    });
  }
  function onSignal(name: (typeof SIGNALS)[number]) {
    const force = stopping || name !== 'SIGINT';
    if (!stopping && !force && queue.busy())
      console.error('Stopping after the active run and its cleanup. Interrupt again to stop now.');
    stopping = true;
    end(force);
  }
  const closeInputs = watchInputs(
    root,
    () => queue.change(),
    () => {
      process.exitCode = 1;
      console.error('Source monitoring stopped. Start the check again.');
      stopping = true;
      end(false);
    }
  );
  for (const name of SIGNALS) process.on(name, onSignal);
  queue.change();
}

export function followReads(root: string, args: readonly string[]) {
  followCommand(
    root,
    [process.execPath, import.meta.dir + '/main.ts', ...args.filter((a) => a !== '--watch')],
    { ...process.env, XLSX_WATCH_CHILD: '1' }
  );
}
