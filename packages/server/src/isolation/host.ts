/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The fixed host operations of the Linux executor (server-workbook-calculation, design section 6).
 *
 * The executor can ask the host for these operations only. Each one maps to one fixed argument
 * list for one configured tool. No shell runs. A name or an ID is checked against its pattern
 * before it enters an argument. Output is bounded and every call has a timeout. Tools run with a
 * fixed small environment, not the supervisor environment.
 */
import { type ContainerPlan, containerCreateArguments } from './container-plan';
import type { LinuxExecutorConfig } from './config';
import { CONTAINER_ID_PATTERN, NAMESPACE_LABEL, NAMESPACE_PATTERN } from './naming';

/** A unit of a run namespace: `<ns>.slice`, `<ns>-work.slice`, `<ns>-work-w<n>.slice`, `<ns>-sup.scope`. */
export const UNIT_PATTERN = /^[a-z][a-z0-9]{2,15}(-[a-z0-9]{1,16}){0,3}\.(slice|scope)$/;

export interface SliceLimits {
  readonly memoryBytes: number;
  readonly cpuQuotaMicros: number;
  readonly tasks: number;
}

export type HostOp =
  | { readonly kind: 'runtime-info' }
  | { readonly kind: 'image-inspect'; readonly imageId: string }
  | { readonly kind: 'create'; readonly plan: ContainerPlan }
  | { readonly kind: 'inspect'; readonly containerId: string }
  | { readonly kind: 'remove'; readonly containerId: string }
  | { readonly kind: 'list-containers'; readonly namespace: string }
  | { readonly kind: 'start-slice'; readonly unit: string; readonly limits: SliceLimits }
  | { readonly kind: 'stop-unit'; readonly unit: string }
  | { readonly kind: 'list-units'; readonly patterns: readonly string[] };

export type HostTool = 'container' | 'service' | 'bus';

export interface HostCommand {
  readonly tool: HostTool;
  readonly args: readonly string[];
  readonly timeoutMs: number;
  readonly maxOutputBytes: number;
}

export type HostOutput =
  | { readonly ok: true; readonly stdout: string }
  | {
      readonly ok: false;
      readonly failure: 'exit' | 'timeout' | 'output-too-large' | 'spawn' | 'refused';
    };

const MiB = 1024 * 1024;
const SLICE_DESCRIPTION = 'xlsx isolation group';

function checkedId(id: string): string {
  if (!CONTAINER_ID_PATTERN.test(id)) throw new RangeError('container id');
  return id;
}
function checkedUnit(unit: string): string {
  if (!UNIT_PATTERN.test(unit)) throw new RangeError('unit name');
  return unit;
}
function checkedLimit(n: number): string {
  if (!Number.isSafeInteger(n) || n <= 0) throw new RangeError('slice limit');
  return String(n);
}

/** The exact command of one operation. Throws `RangeError` when a value fails its pattern. */
export function hostCommand(op: HostOp): HostCommand {
  switch (op.kind) {
    case 'runtime-info':
      return {
        tool: 'container',
        args: ['info', '--format', '{{json .}}'],
        timeoutMs: 15_000,
        maxOutputBytes: MiB,
      };
    case 'image-inspect':
      if (!/^sha256:[0-9a-f]{64}$/.test(op.imageId)) throw new RangeError('image id');
      return {
        tool: 'container',
        args: ['image', 'inspect', op.imageId],
        timeoutMs: 15_000,
        maxOutputBytes: MiB,
      };
    case 'create':
      return {
        tool: 'container',
        args: containerCreateArguments(op.plan),
        timeoutMs: 15_000,
        maxOutputBytes: 4096,
      };
    case 'inspect':
      return {
        tool: 'container',
        args: ['container', 'inspect', checkedId(op.containerId)],
        timeoutMs: 15_000,
        maxOutputBytes: MiB,
      };
    case 'remove':
      return {
        tool: 'container',
        args: ['container', 'rm', '--force', '--volumes', checkedId(op.containerId)],
        timeoutMs: 15_000,
        maxOutputBytes: 4096,
      };
    case 'list-containers':
      if (!NAMESPACE_PATTERN.test(op.namespace)) throw new RangeError('namespace');
      return {
        tool: 'container',
        args: [
          'container',
          'ls',
          '--all',
          '--quiet',
          '--no-trunc',
          '--filter',
          `label=${NAMESPACE_LABEL}=${op.namespace}`,
        ],
        timeoutMs: 15_000,
        maxOutputBytes: 64 * 1024,
      };
    case 'start-slice': {
      const props = [
        ['Description', 's', SLICE_DESCRIPTION],
        ['MemoryMax', 't', checkedLimit(op.limits.memoryBytes)],
        ['MemorySwapMax', 't', '0'],
        ['CPUQuotaPerSecUSec', 't', checkedLimit(op.limits.cpuQuotaMicros * 10)],
        ['TasksMax', 't', checkedLimit(op.limits.tasks)],
        ['CollectMode', 's', 'inactive-or-failed'],
      ];
      const unit = checkedUnit(op.unit);
      if (!unit.endsWith('.slice')) throw new RangeError('unit name');
      return {
        tool: 'bus',
        args: [
          '--user',
          'call',
          'org.freedesktop.systemd1',
          '/org/freedesktop/systemd1',
          'org.freedesktop.systemd1.Manager',
          'StartTransientUnit',
          'ssa(sv)a(sa(sv))',
          unit,
          'fail',
          String(props.length),
          ...props.flat(),
          '0',
        ],
        timeoutMs: 15_000,
        maxOutputBytes: 4096,
      };
    }
    case 'stop-unit':
      return {
        tool: 'service',
        args: ['--user', '--no-pager', 'stop', checkedUnit(op.unit)],
        timeoutMs: 30_000,
        maxOutputBytes: 4096,
      };
    case 'list-units': {
      for (const p of op.patterns) {
        if (!UNIT_PATTERN.test(p) && !/^[a-z][a-z0-9]{2,15}-\*$/.test(p))
          throw new RangeError('unit pattern');
      }
      return {
        tool: 'service',
        args: [
          '--user',
          '--no-pager',
          'list-units',
          '--all',
          '--plain',
          '--no-legend',
          ...op.patterns,
        ],
        timeoutMs: 15_000,
        maxOutputBytes: 64 * 1024,
      };
    }
  }
}

/** The fixed environment of each tool. Nothing comes from the supervisor environment. */
export function toolEnvironment(
  tool: HostTool,
  config: LinuxExecutorConfig
): Readonly<Record<string, string>> {
  if (tool === 'container') {
    return {
      PATH: '/usr/bin:/bin',
      DOCKER_HOST: `unix://${config.containerSocket}`,
      DOCKER_CONFIG: `${config.stateDir}/${config.namespace}/client`,
      DOCKER_CLI_HINTS: 'false',
    };
  }
  return {
    PATH: '/usr/bin:/bin',
    XDG_RUNTIME_DIR: config.userRuntimeDir,
    DBUS_SESSION_BUS_ADDRESS: `unix:path=${config.userRuntimeDir}/bus`,
    SYSTEMD_PAGER: '',
    SYSTEMD_COLORS: '0',
  };
}

export function toolPath(tool: HostTool, config: LinuxExecutorConfig): string {
  return tool === 'container'
    ? config.containerTool
    : tool === 'service'
      ? config.serviceTool
      : config.busTool;
}

/** The stdio of one attached worker. Output arrives as bytes; nothing is decoded here. */
export interface AttachedWorker {
  /**
   * Write to the worker input. Returns false when the input is closed or its buffer is full;
   * `closed` tells the two apart. `done` runs when the bytes leave this process.
   */
  write(data: string | Uint8Array, done?: () => void): boolean;
  readonly closed: boolean;
  onDrain(listener: () => void): void;
  endInput(): void;
  onStdout(listener: (chunk: Uint8Array) => void): void;
  onStderr(listener: (chunk: Uint8Array) => void): void;
  onExit(listener: () => void): void;
  /** Stop the attach client. The worker group is killed separately through its group. */
  stopClient(): void;
}

/** Host access of the executor. A test supplies a fake. */
export interface HostRunner {
  run(op: HostOp): Promise<HostOutput>;
  /** Start a created container with its input and output attached. */
  attach(containerId: string): AttachedWorker | null;
}

/** Parse the ID that `create` prints. */
export function parseCreatedId(stdout: string): string | null {
  const id = stdout.trim();
  return CONTAINER_ID_PATTERN.test(id) ? id : null;
}

/** Parse a one-element description array, as `inspect` prints it. */
export function parseInspect(stdout: string): Record<string, unknown> | null {
  try {
    const v: unknown = JSON.parse(stdout);
    if (!Array.isArray(v) || v.length !== 1 || v[0] === null || typeof v[0] !== 'object')
      return null;
    return v[0] as Record<string, unknown>;
  } catch {
    return null;
  }
}

/** Parse a list of container IDs, one per line. Any other line refuses the whole list. */
export function parseIdList(stdout: string): readonly string[] | null {
  const ids = stdout.split('\n').filter((l) => l !== '');
  return ids.every((id) => CONTAINER_ID_PATTERN.test(id)) ? ids : null;
}

/** Parse a plain unit listing: the first word of each line must be a unit of the pattern. */
export function parseUnitList(stdout: string): readonly string[] | null {
  const units: string[] = [];
  for (const line of stdout.split('\n')) {
    const first = line.trim().split(/\s+/)[0];
    if (!first) continue;
    if (!UNIT_PATTERN.test(first)) return null;
    units.push(first);
  }
  return units;
}
