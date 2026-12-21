/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The worker container profile (server-workbook-calculation, design section 6): the arguments of
 * one container creation and the check of the created container before it starts.
 *
 * The worker gets no network, no capabilities, no new privileges, a read-only root, one read-only
 * bundle mount, one memory-backed scratch mount, a fixed user, a private group namespace and its
 * own group below the run's work slice. Every argument comes from the validated configuration
 * and from executor ordinals. A request never contributes an argument.
 */
import { isDeepStrictEqual } from 'node:util';
import type { WorkerLimits } from './limits';
import { NAMESPACE_LABEL, WORKER_LABEL, isPositiveOrdinal } from './naming';

/** Inside the worker image: the only executable. */
export const WORKER_NODE_PATH = '/opt/node/bin/node';
/** Inside the worker: the read-only mount of the staged bundle. */
export const WORKER_BUNDLE_DIR = '/payload';
/** Inside the worker: the only writable directory. */
export const WORKER_SCRATCH_DIR = '/scratch';
/** File names inside the staged bundle directory. */
export const GATE_FILE = 'gate.mjs';
export const PAYLOAD_FILE = 'payload.mjs';
/** The unprivileged user and group of the worker. */
export const WORKER_USER = '65534:65534';

export interface ContainerPlan {
  readonly name: string;
  readonly namespace: string;
  readonly worker: number;
  readonly imageId: string;
  readonly workerSlice: string;
  /** Host path of the staged, read-only bundle directory. */
  readonly bundleDir: string;
  /** Host path of the staged copy of the pinned system call profile. */
  readonly seccompPath: string;
  readonly limits: WorkerLimits;
}

function tmpfsOptions(limits: WorkerLimits): string {
  return `rw,size=${limits.scratchBytes},mode=1777,noexec,nosuid,nodev`;
}

/** The Node.js arguments of the worker. The permission model is a second layer only. */
export function workerNodeArguments(limits: WorkerLimits): readonly string[] {
  return [
    '--permission',
    `--allow-fs-read=${WORKER_BUNDLE_DIR}`,
    `--allow-fs-write=${WORKER_SCRATCH_DIR}`,
    '--disallow-code-generation-from-strings',
    `--max-old-space-size=${limits.heapMiB}`,
    `${WORKER_BUNDLE_DIR}/${GATE_FILE}`,
  ];
}

/** Arguments of `create`. The caller prefixes the tool path. */
export function containerCreateArguments(plan: ContainerPlan): readonly string[] {
  if (!isPositiveOrdinal(plan.worker)) throw new RangeError('worker ordinal');
  const l = plan.limits;
  return [
    'create',
    '--pull',
    'never',
    '--name',
    plan.name,
    '--label',
    `${NAMESPACE_LABEL}=${plan.namespace}`,
    '--label',
    `${WORKER_LABEL}=${plan.worker}`,
    '--interactive',
    '--network',
    'none',
    '--read-only',
    '--cap-drop',
    'ALL',
    '--security-opt',
    'no-new-privileges',
    '--security-opt',
    `seccomp=${plan.seccompPath}`,
    '--user',
    WORKER_USER,
    '--ipc',
    'none',
    '--cgroupns',
    'private',
    '--hostname',
    'worker',
    '--log-driver',
    'none',
    '--restart',
    'no',
    '--ulimit',
    'core=0',
    '--ulimit',
    `nofile=${l.openFiles}:${l.openFiles}`,
    '--memory',
    String(l.memoryBytes),
    '--memory-swap',
    String(l.memoryBytes),
    '--cpus',
    String(l.cpuQuotaMicros / 100_000),
    '--pids-limit',
    String(l.pids),
    '--cgroup-parent',
    plan.workerSlice,
    '--tmpfs',
    `${WORKER_SCRATCH_DIR}:${tmpfsOptions(l)}`,
    '--mount',
    `type=bind,src=${plan.bundleDir},dst=${WORKER_BUNDLE_DIR},readonly`,
    '--workdir',
    WORKER_SCRATCH_DIR,
    '--entrypoint',
    WORKER_NODE_PATH,
    plan.imageId,
    ...workerNodeArguments(l),
  ];
}

/** Names of the checks of a created container. Each one is a fixed code. */
export const INSPECT_CHECKS = [
  'shape',
  'image',
  'name',
  'labels',
  'user',
  'entrypoint',
  'command',
  'environment',
  'memory',
  'swap',
  'cpu',
  'pids',
  'network',
  'read-only-root',
  'capabilities',
  'privileged',
  'no-new-privileges',
  'seccomp',
  'mounts',
  'scratch',
  'devices',
  'namespaces',
  'group-parent',
  'ulimits',
  'logging',
  'restart',
  'ports',
  'state',
] as const;
export type InspectCheck = (typeof INSPECT_CHECKS)[number];

const ENV_ALLOWED = /^(PATH=[A-Za-z0-9/:._-]{1,256}|HOME=\/scratch|NODE_OPTIONS=)$/;

type Rec = Readonly<Record<string, unknown>>;
const rec = (v: unknown): Rec =>
  v !== null && typeof v === 'object' && !Array.isArray(v) ? (v as Rec) : Object.freeze({});

const emptyish = (v: unknown): boolean =>
  v === undefined ||
  v === null ||
  v === '' ||
  (Array.isArray(v) && v.length === 0) ||
  (typeof v === 'object' && v !== null && Object.keys(v).length === 0);

/**
 * Check one container description from the runtime before start. Returns the failed checks; an
 * empty list means the container matches the plan. `seccompProfile` is the parsed pinned profile:
 * the runtime stores the profile content, so it is compared as data.
 */
export function checkCreatedContainer(
  inspect: unknown,
  plan: ContainerPlan,
  seccompProfile: unknown
): readonly InspectCheck[] {
  const failed: InspectCheck[] = [];
  if (inspect === null || typeof inspect !== 'object' || Array.isArray(inspect)) return ['shape'];
  const i = rec(inspect);
  if (rec(i.HostConfig) !== i.HostConfig || rec(i.Config) !== i.Config) return ['shape'];
  const h = rec(i.HostConfig);
  const c = rec(i.Config);
  const l = plan.limits;
  const fail = (check: InspectCheck, pass: boolean): void => {
    if (!pass) failed.push(check);
  };
  fail('image', i.Image === plan.imageId);
  fail('name', i.Name === `/${plan.name}`);
  const labels = rec(c.Labels);
  fail(
    'labels',
    isDeepStrictEqual(Object.keys(labels).sort(), [NAMESPACE_LABEL, WORKER_LABEL].sort()) &&
      labels[NAMESPACE_LABEL] === plan.namespace &&
      labels[WORKER_LABEL] === String(plan.worker)
  );
  fail('user', c.User === WORKER_USER);
  fail('entrypoint', isDeepStrictEqual(c.Entrypoint, [WORKER_NODE_PATH]));
  fail('command', isDeepStrictEqual(c.Cmd, [...workerNodeArguments(l)]));
  fail(
    'environment',
    Array.isArray(c.Env) &&
      c.Env.every((e: unknown) => typeof e === 'string' && ENV_ALLOWED.test(e))
  );
  fail('memory', h.Memory === l.memoryBytes);
  fail('swap', h.MemorySwap === l.memoryBytes);
  fail('cpu', h.NanoCpus === l.cpuQuotaMicros * 10_000 && !h.CpuQuota && !h.CpuPeriod);
  fail('pids', h.PidsLimit === l.pids);
  fail(
    'network',
    h.NetworkMode === 'none' &&
      emptyish(rec(i.NetworkSettings).Ports) &&
      emptyish(h.ExtraHosts) &&
      emptyish(h.Links)
  );
  fail('read-only-root', h.ReadonlyRootfs === true);
  fail('capabilities', isDeepStrictEqual(h.CapDrop, ['ALL']) && emptyish(h.CapAdd));
  fail('privileged', h.Privileged === false);
  const opts: unknown[] = Array.isArray(h.SecurityOpt) ? h.SecurityOpt : [];
  fail(
    'no-new-privileges',
    opts.includes('no-new-privileges') || opts.includes('no-new-privileges:true')
  );
  const seccomp = opts.filter((o): o is string => typeof o === 'string' && o.startsWith('seccomp'));
  let seccompOk = false;
  if (seccomp.length === 1 && seccomp[0].startsWith('seccomp=')) {
    try {
      seccompOk = isDeepStrictEqual(
        JSON.parse(seccomp[0].slice('seccomp='.length)),
        seccompProfile
      );
    } catch {
      seccompOk = false;
    }
  }
  fail('seccomp', seccompOk && opts.length === 2);
  const mounts: unknown[] = Array.isArray(i.Mounts) ? i.Mounts : [];
  const m = mounts[0] as Record<string, unknown> | undefined;
  fail(
    'mounts',
    mounts.length === 1 &&
      m?.Type === 'bind' &&
      m.Source === plan.bundleDir &&
      m.Destination === WORKER_BUNDLE_DIR &&
      m.RW === false &&
      emptyish(h.Binds) &&
      emptyish(h.VolumesFrom) &&
      emptyish(c.Volumes)
  );
  fail(
    'scratch',
    isDeepStrictEqual(Object.keys(rec(h.Tmpfs)), [WORKER_SCRATCH_DIR]) &&
      rec(h.Tmpfs)[WORKER_SCRATCH_DIR] === tmpfsOptions(l)
  );
  fail(
    'devices',
    emptyish(h.Devices) && emptyish(h.DeviceRequests) && emptyish(h.DeviceCgroupRules)
  );
  fail(
    'namespaces',
    h.IpcMode === 'none' &&
      h.CgroupnsMode === 'private' &&
      emptyish(h.PidMode) &&
      emptyish(h.UsernsMode) &&
      emptyish(h.UTSMode)
  );
  fail('group-parent', h.CgroupParent === plan.workerSlice);
  const ulimits = Array.isArray(h.Ulimits)
    ? [...(h.Ulimits as unknown[])].sort((a, b) =>
        String(rec(a).Name).localeCompare(String(rec(b).Name))
      )
    : null;
  fail(
    'ulimits',
    isDeepStrictEqual(ulimits, [
      { Name: 'core', Hard: 0, Soft: 0 },
      { Name: 'nofile', Hard: l.openFiles, Soft: l.openFiles },
    ])
  );
  fail('logging', rec(h.LogConfig).Type === 'none');
  fail('restart', rec(h.RestartPolicy).Name === 'no' || rec(h.RestartPolicy).Name === '');
  fail('ports', emptyish(h.PortBindings) && h.PublishAllPorts !== true && emptyish(c.ExposedPorts));
  fail('state', rec(i.State).Status === 'created' && rec(i.State).Running === false);
  return failed;
}
