/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// A trusted in-memory host for executor unit controls (server-workbook-calculation, task 1.3). It
// models the cgroup tree, the container runtime and the service manager closely enough to run the
// real executor and the real worker gate in one process. Tests change one fact at a time through
// `faults` and check the refusal. Nothing here touches the real host.
import { createHash } from 'node:crypto';
import type { CgroupFs, ReadOutcome } from '../cgroup';
import { type LinuxExecutorConfig, validateExecutorConfig } from '../config';
import {
  type ContainerPlan,
  WORKER_NODE_PATH,
  WORKER_USER,
  workerNodeArguments,
} from '../container-plan';
import { LinuxExecutor } from '../executor';
import { type GateIo, type PayloadModule, runGate } from '../gate';
import {
  type AttachedWorker,
  type HostOp,
  type HostOutput,
  type HostRunner,
  hostCommand,
} from '../host';
import type { ProfileLowering } from '../limits';
import { NAMESPACE_LABEL, WORKER_LABEL } from '../naming';
import type { StagingFiles } from '../staging';
import * as testPayload from '../test-payload';
import { nodeClock, nodeScheduler } from '../node-host';

export const NS = 'tst';
export const ROOT = '/sys/fs/cgroup/user.slice/user-1000.slice/user@1000.service';
export const PARENT = `${ROOT}/${NS}.slice`;
export const WORK = `${PARENT}/${NS}-work.slice`;
export const SUP = `${PARENT}/${NS}-sup.scope`;
const MOUNT = '/sys/fs/cgroup';
const GiB = 1024 * 1024 * 1024;

/** A profile with tiny time budgets so that unit controls stay fast. */
export const FAST: ProfileLowering = {
  budgets: { elapsedMs: 2_000, launchMs: 2_000, cancelAckMs: 60, cleanupMs: 300 },
};

/** A compatible system call profile, written for these tests. */
export const SECCOMP_PROFILE = {
  defaultAction: 'SCMP_ACT_ERRNO',
  syscalls: [
    { names: ['read', 'write', 'mmap', 'futex', 'execve'], action: 'SCMP_ACT_ALLOW' },
    {
      names: ['clone'],
      action: 'SCMP_ACT_ALLOW',
      args: [{ index: 0, op: 'SCMP_CMP_MASKED_EQ', value: 0x7e030000, valueTwo: 0x10000 }],
    },
    { names: ['clone3'], action: 'SCMP_ACT_ERRNO', errnoRet: 38 },
  ],
};

const enc = (s: string): Uint8Array => new TextEncoder().encode(s);
const sha = (b: Uint8Array): string => createHash('sha256').update(b).digest('hex');

export interface Faults {
  runtimeInfo?: (info: Record<string, unknown>) => void;
  image?: (image: Record<string, unknown>) => void;
  inspect?: (d: Record<string, unknown>) => void;
  createFails?: boolean;
  /** Replace a file of the worker slice or scope after creation, by file name. */
  sliceFile?: Record<string, string>;
  scopeFile?: Record<string, string>;
  procCgroup?: string;
  oomGroupWrite?: false;
  /** The worker gate writes this before `R1`. */
  preamble?: string;
  /** The worker ignores supervisor input after release. */
  deafAfterRelease?: boolean;
  /** `stop-unit` of a worker slice leaves the group in place. */
  sliceStays?: boolean;
  /** `remove` fails. */
  removeFails?: boolean;
  /** A replacement payload module. */
  payload?: PayloadModule;
  /** Worker writes this many bytes of noise to its error output after release. */
  stderrBytes?: number;
  /** The attach client stays after the worker group is killed, until it is stopped. */
  clientStuck?: boolean;
  /** Worker writes this after release, on its output. */
  stdoutAfterRelease?: string;
  /** The worker never receives a supervisor control record with this text. */
  dropControl?: string;
  /** Each container listing waits for this promise: it holds a reap open. */
  holdList?: Promise<void>;
  /** Every `cgroup.kill` write fails, as a read-write open of a write-only file does. */
  killWriteFails?: boolean;
  /** The gate reports this heap reading. Without it, the gate has no reading. */
  heapBytes?: number;
}

interface Container {
  id: string;
  plan: ContainerPlan;
  status: 'created' | 'running' | 'exited';
  pid: number;
  exitCode: number;
  kill?: () => void;
}

/**
 * A synthetic `memory.stat` with the two fault counters among other keys, as a cgroup v2 group
 * shows them: one `key value` line each.
 */
export function memoryStat(faults: number, majorFaults: number): string {
  return [
    'anon 0',
    'file 0',
    'kernel_stack 0',
    `pgfault ${faults}`,
    `pgmajfault ${majorFaults}`,
    'pgrefill 0',
    'thp_fault_alloc 0',
    '',
  ].join('\n');
}

/** The `memory.current` of a new worker group in this fake: a small, credible live value. */
export const WORKER_CURRENT_BYTES = 4096;

export class FakeWorld {
  readonly files = new Map<string, string>();
  readonly dirs = new Set<string>();
  readonly containers = new Map<string, Container>();
  readonly foreign: { id: string; name: string; labels: Record<string, string> }[] = [];
  readonly kills: string[] = [];
  readonly released: string[] = [];
  readonly hostCalls: string[] = [];
  faults: Faults = {};
  /** How many reads of any `memory.stat` file the supervisor made. */
  memoryStatReads = 0;
  supervisorGroup = SUP.slice(MOUNT.length);
  #next = 1;

  constructor() {
    this.dirs.add(MOUNT);
    this.files.set(`${MOUNT}/cgroup.controllers`, 'cpu io memory pids\n');
    this.dirs.add(`${MOUNT}/cgroup.controllers`);
    this.dirs.add(ROOT);
    this.files.set(`${ROOT}/cgroup.subtree_control`, 'cpu memory pids\n');
    this.group(PARENT, 4 * GiB, '400000 100000', 512);
    this.group(WORK, 2 * GiB, '200000 100000', 160);
    this.group(SUP, GiB, 'max 100000', 128);
  }

  group(dir: string, memory: number | 'max', cpu: string, pids: number): void {
    this.dirs.add(dir);
    this.files.set(`${dir}/memory.max`, `${memory}\n`);
    this.files.set(`${dir}/memory.swap.max`, '0\n');
    this.files.set(`${dir}/cpu.max`, `${cpu}\n`);
    this.files.set(`${dir}/pids.max`, `${pids}\n`);
    this.files.set(`${dir}/memory.peak`, '0\n');
    this.files.set(`${dir}/memory.current`, '0\n');
    this.files.set(
      `${dir}/memory.events`,
      'low 0\nhigh 0\nmax 0\noom 0\noom_kill 0\noom_group_kill 0\n'
    );
    this.files.set(
      `${dir}/cpu.stat`,
      'usage_usec 0\nuser_usec 0\nsystem_usec 0\nnr_periods 0\nnr_throttled 0\n'
    );
    this.files.set(`${dir}/pids.peak`, '0\n');
    this.files.set(`${dir}/pids.events`, 'max 0\n');
    this.files.set(`${dir}/memory.stat`, memoryStat(0, 0));
  }

  removeGroup(dir: string): void {
    for (const d of [...this.dirs]) if (d === dir || d.startsWith(`${dir}/`)) this.dirs.delete(d);
  }

  sliceDir(worker: number): string {
    return `${WORK}/${NS}-work-w${worker}.slice`;
  }

  cgroupFs(): CgroupFs {
    return {
      read: async (path: string): Promise<ReadOutcome> => {
        if (path === '/proc/self/cgroup')
          return { kind: 'text', text: `0::${this.supervisorGroup}\n` };
        const proc = /^\/proc\/(\d+)\/cgroup$/.exec(path);
        if (proc) {
          if (this.faults.procCgroup !== undefined)
            return { kind: 'text', text: this.faults.procCgroup };
          const c = [...this.containers.values()].find(
            (x) => x.pid === Number(proc[1]) && x.status === 'running'
          );
          if (!c) return { kind: 'missing' };
          return { kind: 'text', text: `0::${this.scopeDir(c).slice(MOUNT.length)}\n` };
        }
        const dir = path.slice(0, path.lastIndexOf('/'));
        if (path.endsWith('/memory.stat')) this.memoryStatReads += 1;
        if (!this.dirs.has(dir) || !this.files.has(path)) return { kind: 'missing' };
        return { kind: 'text', text: this.files.get(path) ?? '' };
      },
      write: async (path: string, text: string): Promise<boolean> => {
        const dir = path.slice(0, path.lastIndexOf('/'));
        if (!this.dirs.has(dir)) return false;
        if (path.endsWith('/cgroup.kill')) {
          if (this.faults.killWriteFails) return false;
          this.kills.push(dir);
          for (const c of this.containers.values()) {
            if (
              c.status === 'running' &&
              (this.scopeDir(c) === dir || this.sliceDir(c.plan.worker) === dir)
            )
              c.kill?.();
          }
          return true;
        }
        if (path.endsWith('/memory.oom.group')) {
          if (this.faults.oomGroupWrite === false) return false;
          this.files.set(path, `${text}\n`);
          return true;
        }
        return false;
      },
      exists: async (path: string): Promise<boolean> => this.dirs.has(path),
    };
  }

  scopeDir(c: Container): string {
    return `${this.sliceDir(c.plan.worker)}/docker-${c.id}.scope`;
  }

  describe(c: Container): Record<string, unknown> {
    const l = c.plan.limits;
    const d: Record<string, unknown> = {
      Id: c.id,
      Name: `/${c.plan.name}`,
      Image: c.plan.imageId,
      State: {
        Status: c.status,
        Running: c.status === 'running',
        Pid: c.status === 'running' ? c.pid : 0,
        ExitCode: c.exitCode,
      },
      Config: {
        User: WORKER_USER,
        Labels: { [NAMESPACE_LABEL]: c.plan.namespace, [WORKER_LABEL]: String(c.plan.worker) },
        Entrypoint: [WORKER_NODE_PATH],
        Cmd: [...workerNodeArguments(l)],
        Env: ['PATH=/usr/local/bin:/usr/bin:/bin', 'NODE_OPTIONS=', 'HOME=/scratch'],
      },
      HostConfig: {
        Memory: l.memoryBytes,
        MemorySwap: l.memoryBytes,
        NanoCpus: l.cpuQuotaMicros * 10_000,
        PidsLimit: l.pids,
        NetworkMode: 'none',
        ReadonlyRootfs: true,
        CapDrop: ['ALL'],
        CapAdd: null,
        Privileged: false,
        SecurityOpt: ['no-new-privileges', `seccomp=${JSON.stringify(SECCOMP_PROFILE)}`],
        Tmpfs: { '/scratch': `rw,size=${l.scratchBytes},mode=1777,noexec,nosuid,nodev` },
        Devices: [],
        IpcMode: 'none',
        CgroupnsMode: 'private',
        PidMode: '',
        UsernsMode: '',
        UTSMode: '',
        CgroupParent: c.plan.workerSlice,
        Ulimits: [
          { Name: 'nofile', Hard: l.openFiles, Soft: l.openFiles },
          { Name: 'core', Hard: 0, Soft: 0 },
        ],
        LogConfig: { Type: 'none', Config: {} },
        RestartPolicy: { Name: 'no', MaximumRetryCount: 0 },
        PortBindings: {},
        PublishAllPorts: false,
      },
      Mounts: [{ Type: 'bind', Source: c.plan.bundleDir, Destination: '/payload', RW: false }],
      NetworkSettings: { Ports: {} },
    };
    this.faults.inspect?.(d);
    return d;
  }

  host(): HostRunner {
    return {
      run: async (op: HostOp): Promise<HostOutput> => {
        hostCommand(op); // The real argument builder must accept every operation.
        this.hostCalls.push(op.kind);
        if (op.kind === 'list-containers' && this.faults.holdList) await this.faults.holdList;
        const out = (stdout: string): HostOutput => ({ ok: true, stdout });
        const fail: HostOutput = { ok: false, failure: 'exit' };
        switch (op.kind) {
          case 'runtime-info': {
            const info: Record<string, unknown> = {
              SecurityOptions: ['name=seccomp,profile=builtin', 'name=rootless', 'name=cgroupns'],
              CgroupDriver: 'systemd',
              CgroupVersion: '2',
            };
            this.faults.runtimeInfo?.(info);
            return out(JSON.stringify(info));
          }
          case 'image-inspect': {
            const image: Record<string, unknown> = {
              Id: op.imageId,
              Os: 'linux',
              Architecture: 'amd64',
              Config: { User: WORKER_USER, Env: ['PATH=/usr/bin'], Labels: null },
            };
            this.faults.image?.(image);
            return out(JSON.stringify([image]));
          }
          case 'start-slice': {
            const n = Number(/-w(\d+)\.slice$/.exec(op.unit)?.[1]);
            this.group(
              this.sliceDir(n),
              op.limits.memoryBytes,
              `${op.limits.cpuQuotaMicros} 100000`,
              op.limits.tasks
            );
            // A running worker group always holds memory: zero is not a credible reading. The
            // peak is never below the current value.
            this.files.set(`${this.sliceDir(n)}/memory.current`, `${WORKER_CURRENT_BYTES}\n`);
            this.files.set(`${this.sliceDir(n)}/memory.peak`, `${WORKER_CURRENT_BYTES}\n`);
            for (const [k, v] of Object.entries(this.faults.sliceFile ?? {}))
              this.files.set(`${this.sliceDir(n)}/${k}`, v);
            return out('o "/org/freedesktop/systemd1/job/1"\n');
          }
          case 'create': {
            if (this.faults.createFails) return fail;
            const id = (this.#next++).toString(16).padStart(64, 'a');
            this.containers.set(id, {
              id,
              plan: op.plan,
              status: 'created',
              pid: 4000 + this.#next,
              exitCode: 0,
            });
            return out(`${id}\n`);
          }
          case 'inspect': {
            const c = this.containers.get(op.containerId);
            if (c) return out(JSON.stringify([this.describe(c)]));
            const f = this.foreign.find((x) => x.id === op.containerId);
            if (f)
              return out(JSON.stringify([{ Name: `/${f.name}`, Config: { Labels: f.labels } }]));
            return fail;
          }
          case 'remove': {
            if (this.faults.removeFails) return fail;
            const c = this.containers.get(op.containerId);
            if (c?.status === 'running') c.kill?.();
            if (!this.containers.delete(op.containerId)) {
              const i = this.foreign.findIndex((x) => x.id === op.containerId);
              if (i < 0) return fail;
              this.foreign.splice(i, 1);
            }
            return out('');
          }
          case 'list-containers':
            return out(
              [
                ...[...this.containers.keys()],
                ...this.foreign
                  .filter((f) => f.labels[NAMESPACE_LABEL] === op.namespace)
                  .map((f) => f.id),
              ]
                .map((id) => `${id}\n`)
                .join('')
            );
          case 'stop-unit': {
            const m = /-w(\d+)\.slice$/.exec(op.unit);
            if (m && !this.faults.sliceStays) this.removeGroup(this.sliceDir(Number(m[1])));
            return out('');
          }
          case 'list-units': {
            const units = [`${NS}.slice`, `${NS}-sup.scope`, `${NS}-work.slice`];
            for (const d of this.dirs) {
              const m = /\/(tst-work-w\d+\.slice)$/.exec(d);
              if (m) units.push(m[1]);
            }
            return out(
              units.map((u) => `${u} loaded active active xlsx isolation group\n`).join('')
            );
          }
        }
      },
      attach: (id: string): AttachedWorker | null => this.#attach(id),
    };
  }

  #attach(id: string): AttachedWorker | null {
    const c = this.containers.get(id);
    if (!c || c.status !== 'created') return null;
    c.status = 'running';
    const scope = this.scopeDir(c);
    const l = c.plan.limits;
    this.group(scope, l.memoryBytes, `${l.cpuQuotaMicros} 100000`, l.pids);
    for (const [k, v] of Object.entries(this.faults.scopeFile ?? {}))
      this.files.set(`${scope}/${k}`, v);
    const stdout: ((b: Uint8Array) => void)[] = [];
    const stderr: ((b: Uint8Array) => void)[] = [];
    const exits: (() => void)[] = [];
    let input: ((b: Uint8Array) => void) | null = null;
    let inputEnd: (() => void) | null = null;
    let clientGone = false;
    let dead = false;
    let releasedSeen = false;
    const clientExit = (): void => {
      if (clientGone) return;
      clientGone = true;
      setTimeout(() => {
        for (const l2 of exits.splice(0)) l2();
      }, 0);
    };
    const stop = (code: number): void => {
      if (dead) return;
      dead = true;
      c.status = 'exited';
      c.exitCode = code;
      this.removeGroup(scope);
      if (!this.faults.clientStuck) clientExit();
    };
    c.kill = () => stop(137);
    const faults = this.faults;
    const io: GateIo = {
      write: (data, done) => {
        if (dead) return false;
        const bytes = data.slice();
        setTimeout(() => {
          if (!clientGone) for (const l2 of stdout) l2(bytes);
          done?.();
        }, 0);
        return true;
      },
      onDrain: () => undefined,
      onInput: (l2) => {
        input = l2;
      },
      onInputEnd: (l2) => {
        inputEnd = l2;
      },
      pauseInput: () => undefined,
      exit: (code) => setTimeout(() => stop(code), 0),
      setTimer: (ms, fn) => {
        const t = setTimeout(() => {
          if (!dead) fn();
        }, ms);
        (t as { unref?: () => void }).unref?.();
        return { cancel: () => clearTimeout(t) };
      },
      load: async () => faults.payload ?? (testPayload as PayloadModule),
      ...(faults.heapBytes === undefined ? {} : { heapBytes: () => faults.heapBytes ?? null }),
    };
    setTimeout(() => {
      if (faults.preamble) io.write(enc(faults.preamble));
      runGate(io);
    }, 0);
    const released = this.released;
    return {
      write: (data, done) => {
        if (clientGone) return false;
        const text = typeof data === 'string' ? data : '';
        if (text.startsWith('G') || text.startsWith('H')) {
          released.push(id);
          releasedSeen = true;
          setTimeout(() => {
            if (faults.stdoutAfterRelease && !dead)
              for (const l2 of stdout) l2(enc(faults.stdoutAfterRelease));
            if (faults.stderrBytes && !dead)
              for (const l2 of stderr) l2(new Uint8Array(faults.stderrBytes));
          }, 0);
        } else if (releasedSeen && faults.deafAfterRelease) {
          return true;
        } else if (
          releasedSeen &&
          faults.dropControl !== undefined &&
          typeof data !== 'string' &&
          data[0] === 1 &&
          new TextDecoder().decode(data.subarray(5)) === faults.dropControl
        ) {
          return true;
        }
        const bytes = typeof data === 'string' ? enc(data) : data.slice();
        setTimeout(() => {
          if (!dead) input?.(bytes);
          done?.();
        }, 0);
        return true;
      },
      get closed() {
        return clientGone;
      },
      onDrain: () => undefined,
      endInput: () => {
        setTimeout(() => {
          if (!dead) inputEnd?.();
        }, 0);
      },
      onStdout: (l2) => stdout.push(l2),
      onStderr: (l2) => stderr.push(l2),
      onExit: (l2) => {
        if (clientGone) setTimeout(l2, 0);
        else exits.push(l2);
      },
      stopClient: clientExit,
    };
  }

  /** In-memory staging with the pinned files of this world. */
  staging(overrides: { seccomp?: string; gate?: string; payload?: string } = {}): StagingFiles {
    const store = new Map<string, Uint8Array | 'dir'>();
    store.set('/pin/seccomp.json', enc(overrides.seccomp ?? JSON.stringify(SECCOMP_PROFILE)));
    store.set('/pin/gate.mjs', enc(overrides.gate ?? 'gate bundle'));
    store.set('/pin/payload.mjs', enc(overrides.payload ?? 'payload bundle'));
    this.staged = store;
    return {
      readPinned: async (p, max) => {
        const v = store.get(p);
        return v instanceof Uint8Array && v.length <= max ? v : null;
      },
      makeDir: async (p) => (store.has(p) ? false : (store.set(p, 'dir'), true)),
      writeNew: async (p, b) => (store.has(p) ? false : (store.set(p, b), true)),
      setMode: async (p) => store.has(p),
      exists: async (p) => store.has(p),
      list: async (p) =>
        [...store.keys()].filter(
          (k) => k.startsWith(`${p}/`) && !k.slice(p.length + 1).includes('/')
        ),
      removeFile: async (p) => store.delete(p),
      removeDir: async (p) => {
        if ([...store.keys()].some((k) => k.startsWith(`${p}/`))) return false;
        return store.delete(p);
      },
    };
  }
  staged = new Map<string, Uint8Array | 'dir'>();
}

export function testConfig(
  profile: ProfileLowering = FAST,
  pins: { seccomp?: string } = {}
): LinuxExecutorConfig {
  const r = validateExecutorConfig({
    namespace: NS,
    containerTool: '/usr/bin/container-tool',
    serviceTool: '/usr/bin/service-tool',
    busTool: '/usr/bin/bus-tool',
    containerSocket: '/run/user/1000/runtime.sock',
    userRuntimeDir: '/run/user/1000',
    cgroupRoot: ROOT,
    stateDir: '/state',
    imageId: `sha256:${'b'.repeat(64)}`,
    seccompProfile: {
      path: '/pin/seccomp.json',
      sha256: sha(enc(pins.seccomp ?? JSON.stringify(SECCOMP_PROFILE))),
    },
    gateBundle: { path: '/pin/gate.mjs', sha256: sha(enc('gate bundle')) },
    payloadBundle: { path: '/pin/payload.mjs', sha256: sha(enc('payload bundle')) },
    profile,
  });
  if (!r.ok) throw new Error(`config ${r.reason}`);
  return r.value;
}

export function makeExecutor(
  world: FakeWorld,
  config: LinuxExecutorConfig = testConfig(),
  staging: StagingFiles = world.staging()
): LinuxExecutor {
  return new LinuxExecutor(config, {
    host: world.host(),
    cgroupFs: world.cgroupFs(),
    files: staging,
    clock: nodeClock,
    scheduler: nodeScheduler,
    arch: 'x64',
  });
}

export const sleep = (ms: number): Promise<void> => new Promise((r) => setTimeout(r, ms));
