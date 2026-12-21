// A fake host for the guarded executor tests (server-workbook-calculation, tasks 1.3 and 1.4).
// Test-only. It starts no process, unit or container and reads no host file. Paths below
// `/proc`, `/sys` and `/run`, with the user study lock, live in an in-memory map; the work
// directory lives in a real temporary directory that the test owns. Tools, the supervisor, git
// and module imports are recorded and answered by the test.
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, readdirSync, rmSync, writeFileSync } from 'node:fs';
import { closeSync, openSync } from 'node:fs';
import { dirname, join } from 'node:path';
import type { BuiltBundle } from './build-bundles';
import type { HostPort, ToolResult } from './host-run';
import { DESIGN_ENVELOPE, expectedSliceFiles } from './study-envelope';

export const FAKE_UID = 1000;
export const FAKE_CGROUP_ROOT = `/sys/fs/cgroup/user.slice/user-${FAKE_UID}.slice/user@${FAKE_UID}.service`;
export const FAKE_IMAGE = `sha256:${'b'.repeat(64)}`;
export const FAKE_COMMIT = 'c'.repeat(40);

export interface FakeOptions {
  readonly root: string;
  readonly suffix?: string;
  readonly bundles?: readonly string[];
  /** Kernel files of a started slice: exact, wrong or absent. */
  readonly envelope?: 'exact' | 'wrong' | 'absent';
  readonly tool?: (args: readonly string[]) => ToolResult | undefined;
  readonly supervisor?: (args: readonly string[]) => number | null;
  readonly git?: (args: readonly string[]) => ToolResult;
  readonly modules?: Readonly<Record<string, unknown>>;
  readonly build?: () => void;
}

export interface FakeHost {
  readonly port: HostPort;
  readonly host: Map<string, string>;
  readonly tools: string[][];
  readonly supervisors: string[][];
  readonly printed: string[];
  readonly kills: string[];
}

const virtual = (p: string) => /^\/(proc|sys|run)\//.test(p);

export function fakeHost(opts: FakeOptions): FakeHost {
  const host = new Map<string, string>([
    ['/proc/meminfo', 'MemTotal: 33554432 kB\nMemAvailable: 25165824 kB\n'],
    ['/proc/pressure/cpu', 'some avg10=0.00 avg60=0.00 avg300=0.00 total=1\n'],
    [`${FAKE_CGROUP_ROOT}/cgroup.subtree_control`, 'cpu io memory pids\n'],
    [`/run/user/${FAKE_UID}/docker.sock`, ''],
  ]);
  const tools: string[][] = [];
  const supervisors: string[][] = [];
  const printed: string[] = [];
  const kills: string[] = [];
  const hasVirtual = (p: string) =>
    host.has(p) || [...host.keys()].some((k) => k.startsWith(`${p}/`));

  const startSlice = (unit: string) => {
    const ns = unit.replace(/(-work)?\.slice$/, '');
    const work = unit.endsWith('-work.slice');
    const dir = work ? `${FAKE_CGROUP_ROOT}/${ns}.slice/${unit}` : `${FAKE_CGROUP_ROOT}/${unit}`;
    if (opts.envelope === 'absent') return;
    const files = expectedSliceFiles(work ? DESIGN_ENVELOPE.work : DESIGN_ENVELOPE.parent);
    for (const [f, v] of Object.entries(files))
      host.set(`${dir}/${f}`, opts.envelope === 'wrong' && f === 'memory.max' ? 'max' : `${v}\n`);
    host.set(`${dir}/cgroup.controllers`, 'cpu memory pids\n');
  };

  const port: HostPort = {
    root: opts.root,
    uid: () => FAKE_UID,
    which: (tool) => {
      if (tool === 'docker') return '/usr/bin/docker';
      if (tool === 'node') return '/usr/bin/node';
      throw new Error('absent');
    },
    readText: (path) => {
      if (virtual(path)) {
        const v = host.get(path);
        if (v === undefined) throw new Error('absent');
        return v;
      }
      return readFileSync(path, 'utf8');
    },
    exists: (path) => (virtual(path) ? hasVirtual(path) : existsSync(path)),
    mkdir: (path, recursive) => mkdirSync(path, { recursive, mode: 0o700 }),
    remove: (path) => rmSync(path, { recursive: true, force: true }),
    writeFile: (path, text) => {
      if (virtual(path)) {
        if (path.endsWith('/cgroup.kill')) {
          kills.push(path);
          const dir = dirname(path);
          for (const k of [...host.keys()]) if (k.startsWith(`${dir}/`)) host.delete(k);
          return;
        }
        throw new Error('read-only');
      }
      writeFileSync(path, text, { mode: 0o600 });
    },
    listDir: (path) => {
      if (!virtual(path)) return readdirSync(path);
      const names = new Set<string>();
      for (const k of host.keys())
        if (k.startsWith(`${path}/`)) names.add(k.slice(path.length + 1).split('/')[0]);
      return [...names];
    },
    load: () => ({ load1: 0.1, cpus: 8 }),
    nodeVersion: () => 'v24.1.0',
    delay: async () => {},
    randomSuffix: () => opts.suffix ?? 'abc123',
    tool: (path, args) => {
      tools.push([path, ...args]);
      const answer = opts.tool?.(args);
      if (answer) return answer;
      if (args[0] === 'build') return { status: 0, stdout: `${FAKE_IMAGE}\n` };
      if (args.includes('StartTransientUnit')) {
        startSlice(args[args.indexOf('StartTransientUnit') + 2]);
        return { status: 0, stdout: '' };
      }
      return { status: 0, stdout: '' };
    },
    supervisor: (args) => {
      supervisors.push([...args]);
      return { status: opts.supervisor ? opts.supervisor(args) : 0 };
    },
    git: (args) =>
      opts.git?.(args) ??
      (args[0] === 'rev-parse'
        ? { status: 0, stdout: `${FAKE_COMMIT}\n` }
        : { status: 0, stdout: '' }),
    importModule: async (rel) => {
      const m = opts.modules?.[rel];
      if (m === undefined) throw new Error('absent');
      return m;
    },
    buildBundles: async (outDir) => {
      opts.build?.();
      mkdirSync(outDir, { recursive: true, mode: 0o700 });
      const out: Record<string, BuiltBundle> = {};
      for (const name of opts.bundles ?? ['gate', 'payload', 'study']) {
        const file = join(outDir, `${name}.mjs`);
        const text = `// ${name}\n`;
        writeFileSync(file, text);
        out[name] = {
          file,
          sha256: createHash('sha256').update(text).digest('hex'),
          bytes: text.length,
        };
      }
      return out;
    },
    stageImage: (_node, outDir) => {
      mkdirSync(outDir, { recursive: true, mode: 0o700 });
      writeFileSync(join(outDir, 'Containerfile'), 'FROM scratch\n');
    },
    // A lock below `/run` is a key of the in-memory map, so it is shared by every copy of this
    // port and never touches the real runtime directory. Other locks stay in the test directory.
    lock: (path) => {
      if (virtual(path)) {
        if (!hasVirtual(dirname(path)) || host.has(path)) return false;
        host.set(path, '');
        return true;
      }
      mkdirSync(dirname(path), { recursive: true, mode: 0o700 });
      try {
        closeSync(openSync(path, 'wx', 0o600));
        return true;
      } catch {
        return false;
      }
    },
    unlock: (path) => {
      if (virtual(path)) host.delete(path);
      else rmSync(path, { force: true });
    },
    print: (text) => {
      printed.push(text);
    },
  };
  return { port, host, tools, supervisors, printed, kills };
}
