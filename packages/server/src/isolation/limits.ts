/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The hard resource profile of one worker and of the run envelope
 * (server-workbook-calculation, design section 6, "Resource limits and failure containment", and
 * validation.md, "Checks to add before release"). These are project decisions: the standard does
 * not describe a server.
 *
 * Only trusted configuration can lower a value. A value from a workbook, a request or a worker
 * never reaches this module. A lowered profile is still checked exactly against the kernel.
 */
import { type Result, err, ok } from './codes';

export const KIB = 1024;
export const MIB = 1024 * KIB;
export const GIB = 1024 * MIB;

/** The cgroup v2 CPU period that the profile uses, in microseconds. */
export const CPU_PERIOD_MICROS = 100_000;

/** At most two resident workers, idle and terminating workers included (design section 6). */
export const MAX_WORKERS = 2;

export interface WorkerLimits {
  /** `memory.max` of the worker group, in bytes. Scratch storage is charged here too. */
  readonly memoryBytes: number;
  /** `cpu.max` quota for one period of `CPU_PERIOD_MICROS`. 100,000 is one CPU core. */
  readonly cpuQuotaMicros: number;
  /** `pids.max` of the worker group. */
  readonly pids: number;
  /** Size of the only writable mount, a memory-backed scratch directory. */
  readonly scratchBytes: number;
  /** Open file descriptors in the worker. */
  readonly openFiles: number;
  /** V8 old space size. A soft limit only: the group memory limit is the hard one. */
  readonly heapMiB: number;
}

export interface EnvelopeLimits {
  /** The run parent group: workers, the supervisor and the spare reserve. */
  readonly parentMemoryBytes: number;
  readonly parentCpuQuotaMicros: number;
  readonly parentTasks: number;
  /** The group that holds every worker group. */
  readonly workMemoryBytes: number;
  readonly workCpuQuotaMicros: number;
  readonly workTasks: number;
  /** Highest `memory.max` accepted for the supervisor group. */
  readonly supervisorMemoryBytes: number;
}

export interface JobBudgets {
  /** CPU charged to the worker group after release, in microseconds. */
  readonly cpuMicros: number;
  /** Monotonic wall time after release, in milliseconds. */
  readonly elapsedMs: number;
  /** Time from launch to release, in milliseconds. */
  readonly launchMs: number;
  /** Time to acknowledge a cancellation before the group is killed, in milliseconds. */
  readonly cancelAckMs: number;
  /** Time from kill or exit to verified cleanup, in milliseconds. */
  readonly cleanupMs: number;
  /** A resident worker without an operation for this long shuts down (design section 6, 5 minutes). */
  readonly residentIdleMs: number;
  /** Protective ceiling: CPU of one resident worker over its whole life, in microseconds. */
  readonly residentCpuMicros: number;
  /** Protective ceiling: wall time of one resident worker after release, in milliseconds. */
  readonly residentLifetimeMs: number;
}

export interface IsolationProfile {
  readonly worker: WorkerLimits;
  readonly envelope: EnvelopeLimits;
  readonly budgets: JobBudgets;
  readonly maxWorkers: number;
  /** Jobs whose CPU the executor keeps across attempts. A full ledger refuses new jobs. */
  readonly jobLedger: number;
}

/** Share of a resident ceiling at which the executor advises a checkpoint and a recycle. */
export const RECYCLE_ADVICE_PERCENT = 80;

/** The initial acceptance profile of design section 6. */
export const DESIGN_PROFILE: IsolationProfile = Object.freeze({
  worker: Object.freeze({
    memoryBytes: GIB,
    cpuQuotaMicros: CPU_PERIOD_MICROS,
    pids: 64,
    scratchBytes: 64 * MIB,
    openFiles: 256,
    heapMiB: 768,
  }),
  envelope: Object.freeze({
    parentMemoryBytes: 4 * GIB,
    parentCpuQuotaMicros: 4 * CPU_PERIOD_MICROS,
    parentTasks: 512,
    workMemoryBytes: 2 * GIB,
    workCpuQuotaMicros: 2 * CPU_PERIOD_MICROS,
    workTasks: 160,
    supervisorMemoryBytes: GIB,
  }),
  budgets: Object.freeze({
    cpuMicros: 30_000_000,
    elapsedMs: 60_000,
    launchMs: 20_000,
    cancelAckMs: 250,
    cleanupMs: 10_000,
    residentIdleMs: 300_000,
    residentCpuMicros: 300_000_000,
    residentLifetimeMs: 3_600_000,
  }),
  maxWorkers: MAX_WORKERS,
  jobLedger: 1024,
});

/** Trusted lower values. Every field is optional. A higher value is refused, never clamped. */
export interface ProfileLowering {
  readonly worker?: Partial<WorkerLimits>;
  readonly envelope?: Partial<EnvelopeLimits>;
  readonly budgets?: Partial<JobBudgets>;
  readonly maxWorkers?: number;
  readonly jobLedger?: number;
}

export type ProfileRefusal =
  'profile-field-unknown' | 'profile-value-invalid' | 'profile-value-raised';

/** Lowest values that still let a Node.js worker start. Lower values are refused. */
const FLOORS: Readonly<Record<string, number>> = Object.freeze({
  memoryBytes: 64 * MIB,
  cpuQuotaMicros: 1_000,
  pids: 8,
  scratchBytes: MIB,
  openFiles: 32,
  heapMiB: 16,
  parentMemoryBytes: 128 * MIB,
  parentCpuQuotaMicros: 1_000,
  parentTasks: 16,
  workMemoryBytes: 64 * MIB,
  workCpuQuotaMicros: 1_000,
  workTasks: 8,
  supervisorMemoryBytes: 32 * MIB,
  cpuMicros: 1_000,
  elapsedMs: 10,
  launchMs: 100,
  cancelAckMs: 10,
  cleanupMs: 100,
  residentIdleMs: 10,
  residentCpuMicros: 1_000,
  residentLifetimeMs: 100,
  maxWorkers: 1,
  jobLedger: 1,
});

function lowerSection<T extends object>(
  base: T,
  lowering: object | undefined
): Result<T, ProfileRefusal> {
  if (lowering === undefined) return ok(base);
  if (lowering === null || typeof lowering !== 'object' || Array.isArray(lowering)) {
    return err('profile-value-invalid');
  }
  const out: Record<string, number> = { ...(base as Record<string, number>) };
  for (const key of Object.keys(lowering)) {
    if (!Object.prototype.hasOwnProperty.call(base, key)) return err('profile-field-unknown');
    const value = (lowering as Record<string, unknown>)[key];
    if (value === undefined) continue;
    if (typeof value !== 'number' || !Number.isSafeInteger(value) || value < (FLOORS[key] ?? 1)) {
      return err('profile-value-invalid');
    }
    if (value > out[key]) return err('profile-value-raised');
    out[key] = value;
  }
  return ok(Object.freeze(out) as T);
}

/**
 * Apply trusted lower values to the design profile. Unknown fields, non-integers, values under a
 * floor and raised values are refused, so a typo cannot silently keep or loosen a limit.
 */
export function resolveIsolationProfile(
  lowering: ProfileLowering = {}
): Result<IsolationProfile, ProfileRefusal> {
  if (lowering === null || typeof lowering !== 'object') return err('profile-value-invalid');
  for (const key of Object.keys(lowering)) {
    if (!['worker', 'envelope', 'budgets', 'maxWorkers', 'jobLedger'].includes(key))
      return err('profile-field-unknown');
  }
  const worker = lowerSection(DESIGN_PROFILE.worker, lowering.worker);
  if (!worker.ok) return worker;
  const envelope = lowerSection(DESIGN_PROFILE.envelope, lowering.envelope);
  if (!envelope.ok) return envelope;
  const budgets = lowerSection(DESIGN_PROFILE.budgets, lowering.budgets);
  if (!budgets.ok) return budgets;
  const top = lowerSection(
    { maxWorkers: DESIGN_PROFILE.maxWorkers, jobLedger: DESIGN_PROFILE.jobLedger },
    { maxWorkers: lowering.maxWorkers, jobLedger: lowering.jobLedger }
  );
  if (!top.ok) return top;
  // The scratch mount is charged to the worker memory limit, so it must fit inside it.
  if (worker.value.scratchBytes >= worker.value.memoryBytes) return err('profile-value-invalid');
  if (worker.value.heapMiB * MIB >= worker.value.memoryBytes) return err('profile-value-invalid');
  return ok(
    Object.freeze({
      worker: worker.value,
      envelope: envelope.value,
      budgets: budgets.value,
      maxWorkers: top.value.maxWorkers,
      jobLedger: top.value.jobLedger,
    })
  );
}

/** `cpu.max` text for a quota of one `CPU_PERIOD_MICROS` period. */
export function cpuMaxText(quotaMicros: number): string {
  return `${quotaMicros} ${CPU_PERIOD_MICROS}`;
}
