/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Independent readings of cgroup v2 groups, taken by the supervisor from outside the worker
 * (server-workbook-calculation, design section 6, and validation.md, "Checks to add before
 * release"). Every read is bounded. Every parser is strict and returns `null` on an unexpected
 * form, so a reading never guesses. File access goes through `CgroupFs`, so unit tests use a fake
 * tree and the real tree needs no privileges.
 */
import { isAbsolute, normalize } from 'node:path';
import { cpuMaxText } from './limits';

/** Largest cgroup interface file that the supervisor reads. Larger content is refused. */
export const MAX_CGROUP_FILE_BYTES = 4 * 1024;

export type ReadOutcome =
  | { readonly kind: 'text'; readonly text: string }
  | { readonly kind: 'missing' }
  | { readonly kind: 'too-large' }
  | { readonly kind: 'error' };

/** File access for cgroup files and `/proc/<pid>/cgroup`. No method throws. */
export interface CgroupFs {
  read(path: string, maxBytes: number): Promise<ReadOutcome>;
  /** Write a short control value. Returns false on any failure. */
  write(path: string, text: string): Promise<boolean>;
  exists(path: string): Promise<boolean>;
}

/** `true` for a normalized absolute path inside the cgroup v2 mount. */
export function isCgroupPath(path: string): boolean {
  return (
    typeof path === 'string' &&
    isAbsolute(path) &&
    normalize(path) === path &&
    (path === '/sys/fs/cgroup' || path.startsWith('/sys/fs/cgroup/'))
  );
}

export type MaxValue = number | 'max';

/** `memory.max`, `memory.swap.max` and `pids.max`: a decimal integer or `max`. */
export function parseMaxValue(text: string): MaxValue | null {
  const t = text.trim();
  if (t === 'max') return 'max';
  if (!/^\d{1,16}$/.test(t)) return null;
  const n = Number(t);
  return Number.isSafeInteger(n) ? n : null;
}

/** `cpu.max`: quota (or `max`) and period in microseconds. */
export function parseCpuMax(
  text: string
): { readonly quota: MaxValue; readonly period: number } | null {
  const m = /^(max|\d{1,12}) (\d{1,12})$/.exec(text.trim());
  if (!m) return null;
  const period = Number(m[2]);
  if (period <= 0) return null;
  return { quota: m[1] === 'max' ? 'max' : Number(m[1]), period };
}

/** A single decimal counter such as `memory.peak` or `pids.peak`. */
export function parseCounter(text: string): number | null {
  const v = parseMaxValue(text);
  return typeof v === 'number' ? v : null;
}

/**
 * A flat keyed file such as `memory.events` or `cpu.stat`. Only the listed keys are kept. A
 * malformed line or a value outside the safe integer range refuses the whole file.
 */
export function parseFlatKeyed<K extends string>(
  text: string,
  keys: readonly K[]
): Record<K, number> | null {
  const out = Object.create(null) as Record<K, number>;
  const wanted = new Set<string>(keys);
  for (const line of text.split('\n')) {
    if (line === '') continue;
    // Keys such as `core_sched.force_idle_usec` hold a dot.
    const m = /^([a-z][a-z0-9_.]{0,63}) (\d{1,20})$/.exec(line);
    if (!m) return null;
    const value = Number(m[2]);
    if (!Number.isSafeInteger(value)) return null;
    if (wanted.has(m[1])) out[m[1] as K] = value;
  }
  for (const key of keys) if (!(key in out)) return null;
  return out;
}

/** The unified hierarchy entry of `/proc/<pid>/cgroup`: `0::/path`. */
export function parseProcCgroup(text: string): string | null {
  const lines = text.split('\n').filter((l) => l !== '');
  if (lines.length !== 1) return null;
  const m = /^0::(\/[^\n]*)$/.exec(lines[0]);
  if (!m) return null;
  const p = m[1];
  return normalize(p) === p ? p : null;
}

export const MEMORY_EVENT_KEYS = ['max', 'oom', 'oom_kill'] as const;
export const CPU_STAT_KEYS = [
  'usage_usec',
  'user_usec',
  'system_usec',
  'nr_periods',
  'nr_throttled',
] as const;
export const PIDS_EVENT_KEYS = ['max'] as const;
/**
 * The two fault counters of `memory.stat`: all page faults and major page faults charged to the
 * group and its descendants since the group was created. The other keys are skipped unparsed
 * beyond the strict line check of `parseFlatKeyed`.
 */
export const MEMORY_FAULT_KEYS = ['pgfault', 'pgmajfault'] as const;

/** Cumulative fault counters of one group at one reading. */
export interface MemoryFaults {
  readonly faults: number;
  readonly majorFaults: number;
}

export interface GroupLimits {
  readonly memoryMax: MaxValue | null;
  readonly swapMax: MaxValue | null;
  readonly cpuMax: { readonly quota: MaxValue; readonly period: number } | null;
  readonly pidsMax: MaxValue | null;
}

export interface GroupUsage {
  readonly memoryPeakBytes: number | null;
  readonly memoryCurrentBytes: number | null;
  readonly oom: number | null;
  readonly oomKill: number | null;
  readonly memoryMaxEvents: number | null;
  readonly cpuUsageMicros: number | null;
  readonly cpuThrottled: number | null;
  readonly pidsPeak: number | null;
  readonly pidsMaxEvents: number | null;
}

/** Bounded reads of one group directory. */
export class CgroupReader {
  readonly #fs: CgroupFs;
  constructor(fs: CgroupFs) {
    this.#fs = fs;
  }

  async text(path: string): Promise<string | null> {
    if (!isCgroupPath(path) && !/^\/proc\/(self|\d{1,10})\/cgroup$/.test(path)) return null;
    const r = await this.#fs.read(path, MAX_CGROUP_FILE_BYTES);
    return r.kind === 'text' ? r.text : null;
  }

  exists(dir: string): Promise<boolean> {
    return isCgroupPath(dir) ? this.#fs.exists(dir) : Promise.resolve(false);
  }

  async limits(dir: string): Promise<GroupLimits> {
    const [mem, swap, cpu, pids] = await Promise.all([
      this.text(`${dir}/memory.max`),
      this.text(`${dir}/memory.swap.max`),
      this.text(`${dir}/cpu.max`),
      this.text(`${dir}/pids.max`),
    ]);
    return {
      memoryMax: mem === null ? null : parseMaxValue(mem),
      swapMax: swap === null ? null : parseMaxValue(swap),
      cpuMax: cpu === null ? null : parseCpuMax(cpu),
      pidsMax: pids === null ? null : parseMaxValue(pids),
    };
  }

  async usage(dir: string): Promise<GroupUsage> {
    const [peak, current, events, cpu, pidsPeak, pidsEvents] = await Promise.all([
      this.text(`${dir}/memory.peak`),
      this.text(`${dir}/memory.current`),
      this.text(`${dir}/memory.events`),
      this.text(`${dir}/cpu.stat`),
      this.text(`${dir}/pids.peak`),
      this.text(`${dir}/pids.events`),
    ]);
    const ev = events === null ? null : parseFlatKeyed(events, MEMORY_EVENT_KEYS);
    const st = cpu === null ? null : parseFlatKeyed(cpu, CPU_STAT_KEYS);
    const pe = pidsEvents === null ? null : parseFlatKeyed(pidsEvents, PIDS_EVENT_KEYS);
    return {
      memoryPeakBytes: peak === null ? null : parseCounter(peak),
      memoryCurrentBytes: current === null ? null : parseCounter(current),
      oom: ev?.oom ?? null,
      oomKill: ev?.oom_kill ?? null,
      memoryMaxEvents: ev?.max ?? null,
      cpuUsageMicros: st?.usage_usec ?? null,
      cpuThrottled: st?.nr_throttled ?? null,
      pidsPeak: pidsPeak === null ? null : parseCounter(pidsPeak),
      pidsMaxEvents: pe?.max ?? null,
    };
  }

  /** CPU charged to a group, in microseconds, or `null` when unreadable. */
  async cpuMicros(dir: string): Promise<number | null> {
    const st = await this.text(`${dir}/cpu.stat`);
    return st === null ? null : (parseFlatKeyed(st, ['usage_usec'] as const)?.usage_usec ?? null);
  }

  /**
   * The `max` count of `pids.events`: how often a fork failed at `pids.max`, or `null`. An
   * observation only: it does not show that the limit stopped the work.
   */
  async pidsMaxEvents(dir: string): Promise<number | null> {
    const t = await this.text(`${dir}/pids.events`);
    return t === null ? null : (parseFlatKeyed(t, PIDS_EVENT_KEYS)?.max ?? null);
  }

  /**
   * The fault counters of a group from one bounded read of `memory.stat`, or `null` when the file
   * is missing, larger than `MAX_CGROUP_FILE_BYTES`, malformed, or lacks a key. A diagnostic
   * reading only: it never enforces a limit.
   */
  async memoryFaults(dir: string): Promise<MemoryFaults | null> {
    const t = await this.text(`${dir}/memory.stat`);
    const st = t === null ? null : parseFlatKeyed(t, MEMORY_FAULT_KEYS);
    return st === null ? null : { faults: st.pgfault, majorFaults: st.pgmajfault };
  }

  /** `memory.peak` of a group, in bytes: its exact high-water since creation, or `null`. */
  async memoryPeak(dir: string): Promise<number | null> {
    const t = await this.text(`${dir}/memory.peak`);
    return t === null ? null : parseCounter(t);
  }

  /** Current and peak memory of a group, in bytes, each `null` when unreadable. */
  async memory(dir: string): Promise<{ current: number | null; peak: number | null }> {
    const [current, peak] = await Promise.all([
      this.text(`${dir}/memory.current`),
      this.text(`${dir}/memory.peak`),
    ]);
    return {
      current: current === null ? null : parseCounter(current),
      peak: peak === null ? null : parseCounter(peak),
    };
  }

  /** The unified group path of a process, relative to the cgroup mount. */
  async processGroup(pid: number | 'self'): Promise<string | null> {
    if (pid !== 'self' && !(Number.isSafeInteger(pid) && pid > 0)) return null;
    const t = await this.text(`/proc/${pid}/cgroup`);
    return t === null ? null : parseProcCgroup(t);
  }

  /** Kill every process in a group and its descendants at once. */
  kill(dir: string): Promise<boolean> {
    return isCgroupPath(dir) ? this.#fs.write(`${dir}/cgroup.kill`, '1') : Promise.resolve(false);
  }

  /** Make the kernel kill the whole group on an out-of-memory event, then read it back. */
  async setOomGroup(dir: string): Promise<boolean> {
    if (!isCgroupPath(dir)) return false;
    if (!(await this.#fs.write(`${dir}/memory.oom.group`, '1'))) return false;
    return (await this.text(`${dir}/memory.oom.group`))?.trim() === '1';
  }

  async controllers(dir: string): Promise<readonly string[] | null> {
    const t = await this.text(`${dir}/cgroup.subtree_control`);
    if (t === null) return null;
    const words = t.trim() === '' ? [] : t.trim().split(' ');
    return words.every((w) => /^[a-z_]{1,16}$/.test(w)) ? words : null;
  }
}

/** Exact expected limits of one group. `null` in a field means that field is not checked. */
export interface ExpectedLimits {
  readonly memoryBytes: number | null;
  readonly swapBytes: number | null;
  readonly cpuQuotaMicros: number | null;
  readonly pids: number | null;
}

/** `true` when every checked field of a reading equals the expected value exactly. */
export function limitsMatch(actual: GroupLimits, expected: ExpectedLimits): boolean {
  if (expected.memoryBytes !== null && actual.memoryMax !== expected.memoryBytes) return false;
  if (expected.swapBytes !== null && actual.swapMax !== expected.swapBytes) return false;
  if (expected.cpuQuotaMicros !== null) {
    const c = actual.cpuMax;
    if (c === null || `${c.quota} ${c.period}` !== cpuMaxText(expected.cpuQuotaMicros))
      return false;
  }
  if (expected.pids !== null && actual.pidsMax !== expected.pids) return false;
  return true;
}

/** `true` when `child` is `ancestor` or lies below it. Both are normalized group paths. */
export function isWithin(child: string, ancestor: string): boolean {
  return child === ancestor || child.startsWith(`${ancestor}/`);
}
