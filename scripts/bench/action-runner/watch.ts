// The parent process observes the source while a fresh child loads each revision.
// Reusing the module cache would silently test the first version of every reader.
import { lstatSync, readdirSync, watch, type Dirent, type FSWatcher } from 'node:fs';
import { join } from 'node:path';

export interface WatchResult {
  readonly code: number;
  readonly output: string;
  readonly diagnostics: string;
}

interface Listener {
  /**
   * Run one revision. The signal aborts only on a forced stop. Resolve only after the
   * run and every process and file that it owns are gone, because the next run starts then.
   */
  run(generation: number, signal: AbortSignal): Promise<WatchResult>;
  publish(generation: number, result: WatchResult): void;
  superseded(generation: number): void;
}

/**
 * One active run, one pending revision and no polling when idle. A change marks the
 * active run stale but lets it finish: an interrupted check can leave processes and
 * temporary copies. Its result is discarded, and one run then checks the latest
 * revision, so runs never overlap. A listener error never stops the queue.
 */
export function watchQueue(listener: Listener, quietMs = 80) {
  let generation = 0;
  let active: { readonly controller: AbortController; readonly done: Promise<void> } | undefined;
  let timer: ReturnType<typeof setTimeout> | undefined;
  let closed = false;

  function schedule() {
    if (closed || active) return;
    if (timer !== undefined) clearTimeout(timer);
    timer = setTimeout(() => {
      timer = undefined;
      start();
    }, quietMs);
  }

  function report(action: () => void) {
    try {
      action();
    } catch {
      // A failed report must not leave the queue without a scheduled run.
    }
  }

  function start() {
    if (closed || active) return;
    const controller = new AbortController();
    let finish!: () => void;
    // Mark the run active before it starts: a listener can fail synchronously.
    active = { controller, done: new Promise<void>((done) => (finish = done)) };
    void run(generation, controller).finally(finish);
  }

  async function run(current: number, controller: AbortController) {
    let result: WatchResult;
    try {
      result = await listener.run(current, controller.signal);
    } catch {
      result = { code: 1, output: '', diagnostics: 'The work check did not finish.\n' };
    }
    active = undefined;
    if (closed) return;
    if (current === generation && !controller.signal.aborted) {
      report(() => listener.publish(current, result));
    } else {
      report(() => listener.superseded(current));
      schedule();
    }
  }

  function close(): Promise<void> {
    closed = true;
    if (timer !== undefined) clearTimeout(timer);
    timer = undefined;
    return active?.done ?? Promise.resolve();
  }

  return {
    change() {
      if (closed) return;
      generation += 1;
      schedule();
    },
    /** True while a run, or the cleanup of its processes and files, continues. */
    busy() {
      return active !== undefined;
    },
    /** Start no new run and publish nothing. Resolves after the active run ends. */
    close,
    /** Close, and abort the active run. Resolves after its cleanup ends. */
    stop(): Promise<void> {
      const done = close();
      active?.controller.abort();
      return done;
    },
  };
}

/** A file event without a path can be a directory change. Recheck all current cases. */
export function affectsReads(file: string | null): boolean {
  if (!file) return true;
  if (/(?:^|[/\\])(?:node_modules|dist|\.git|local|\.cache|test-results)(?:[/\\]|$)/.test(file))
    return false;
  return /(?:\.(?:[cm]?[jt]sx?|vue|json|css|html|toml|woff2?|wasm)$|(?:^|[/\\])[^./\\]+$)/.test(
    file
  );
}

// The staged input check reads these root entries (coverage.ts, stagedInputsMatch).
// Only exact names count, so an editor or tool temporary file never starts a run.
const ROOT_FILES = new Set([
  'package.json',
  'bun.lock',
  'bunfig.toml',
  'tsconfig.json',
  'tsconfig.base.json',
]);
const ROOT_FOLDERS = new Set(['packages', 'scripts']);
const SCRIPT_FOLDERS = ['bench', 'parity', 'fixtures', 'hang'] as const;
const PACKAGE_FOLDERS = ['src', 'compat'] as const;

// Use the same folders at commit time. A source digest covers the analyzed
// TypeScript, but a page also loads styles, translations and build settings.
export const READ_INPUTS = [
  ...ROOT_FILES,
  ...SCRIPT_FOLDERS.map((name) => 'scripts/' + name),
  ...PACKAGE_FOLDERS.map((name) => ':(glob)packages/*/' + name + '/**'),
  ...['*.json', '*.toml', '*.ts', '*.mjs'].map((name) => ':(glob)packages/*/' + name),
];

interface Target {
  /** Watch the whole subtree. A structural target watches only its direct entries. */
  readonly recursive: boolean;
  /** An event can add, remove or replace a watched folder. Recheck every handle. */
  readonly structural: (file: string | null) => boolean;
  readonly accept: (file: string | null) => boolean;
}

interface Handle {
  readonly watcher: FSWatcher;
  readonly identity: string;
}

/** A real folder, never a link. The device and inode pair detects a replacement. */
function folderIdentity(path: string): string | undefined {
  let stat;
  try {
    stat = lstatSync(path, { bigint: true, throwIfNoEntry: false });
  } catch {
    return undefined;
  }
  if (!stat || !stat.isDirectory() || stat.isSymbolicLink()) return undefined;
  return stat.dev + ':' + stat.ino;
}

function namedIn(names: ReadonlySet<string>) {
  return (file: string | null) => file === null || names.has(file);
}

const always = () => true;
const never = () => false;

/**
 * Watch the checked sources and the root manifest and lockfile. A folder that is
 * replaced, for example by an atomic rename, gets a new handle on the new folder,
 * and the handle on the old folder closes. Links are not followed.
 */
export function watchInputs(root: string, change: () => void, fail: () => void) {
  const handles = new Map<string, Handle>();
  let closed = false;

  function close() {
    closed = true;
    for (const handle of handles.values()) handle.watcher.close();
    handles.clear();
  }

  function stop() {
    if (closed) return;
    close();
    fail();
  }

  function targets(): Map<string, Target> {
    const wanted = new Map<string, Target>();
    const rootNames = new Set([...ROOT_FILES, ...ROOT_FOLDERS]);
    wanted.set(root, {
      recursive: false,
      structural: namedIn(ROOT_FOLDERS),
      accept: namedIn(rootNames),
    });
    const scripts = join(root, 'scripts');
    wanted.set(scripts, {
      recursive: false,
      structural: always,
      accept: namedIn(new Set(SCRIPT_FOLDERS)),
    });
    for (const name of SCRIPT_FOLDERS)
      wanted.set(join(scripts, name), { recursive: true, structural: never, accept: affectsReads });
    const packages = join(root, 'packages');
    wanted.set(packages, { recursive: false, structural: always, accept: affectsReads });
    let entries: Dirent[] = [];
    try {
      entries = readdirSync(packages, { withFileTypes: true });
    } catch (error) {
      // A missing folder is a normal state during a replacement. The root handle reports its return.
      if ((error as NodeJS.ErrnoException).code !== 'ENOENT') throw error;
    }
    for (const entry of entries) {
      if (!entry.isDirectory()) continue;
      const folder = join(packages, entry.name);
      wanted.set(folder, { recursive: false, structural: always, accept: affectsReads });
      for (const name of PACKAGE_FOLDERS)
        wanted.set(join(folder, name), {
          recursive: true,
          structural: never,
          accept: affectsReads,
        });
    }
    return wanted;
  }

  function register(path: string, target: Target) {
    // Read the identity before the handle opens. A replacement between the two
    // steps then shows as a mismatch on the next check and reattaches again.
    const identity = folderIdentity(path);
    if (identity === undefined) return;
    let watcher: FSWatcher;
    try {
      watcher = watch(path, { recursive: target.recursive }, (_event, file) =>
        notice(target, file === null ? null : String(file))
      );
    } catch (error) {
      const code = (error as NodeJS.ErrnoException).code;
      if (code === 'ENOENT' || code === 'ENOTDIR') return;
      throw error;
    }
    watcher.on('error', () => lost(path, watcher));
    handles.set(path, { watcher, identity });
  }

  function refresh() {
    if (closed) return;
    const wanted = targets();
    for (const [path, handle] of handles) {
      if (wanted.has(path) && folderIdentity(path) === handle.identity) continue;
      handle.watcher.close();
      handles.delete(path);
    }
    for (const [path, target] of wanted) if (!handles.has(path)) register(path, target);
  }

  function notice(target: Target, file: string | null) {
    if (closed || !target.accept(file)) return;
    if (target.structural(file)) {
      try {
        refresh();
      } catch {
        stop();
        return;
      }
    }
    if (!closed) change();
  }

  // A removed or replaced folder can end its handle. Reattach to the current
  // folder. An error on an unchanged folder means that monitoring is not reliable.
  function lost(path: string, watcher: FSWatcher) {
    if (closed) return;
    const handle = handles.get(path);
    if (!handle || handle.watcher !== watcher) return;
    if (folderIdentity(path) === handle.identity) {
      stop();
      return;
    }
    try {
      refresh();
    } catch {
      stop();
      return;
    }
    if (!closed) change();
  }

  try {
    refresh();
    return close;
  } catch (error) {
    close();
    throw error;
  }
}
