// One pass of the formula benchmark study (workbook-formulas task 7.1, design D6, "Target").
// Development-only. The pass is pure orchestration over `PassDeps`: the study supplies a live
// resident worker and outside readings; the tests supply fakes and the in-memory payload.
//
// Before any operation, the pass reads the worker group from outside: its limits must equal the
// profile of the pass, and its memory events must be readable. Then, for each workload, in order:
// 1. a usable `cpu.stat`, then `prepare`: the synthetic source, outside every timed window;
// 2. calibration: a fresh `cpu.stat`, the timed `measure`, `cpu.stat` again;
// 3. `verify`: the work check of the timed result itself, with its four bound counts;
// 4. slowdown window: `cpu.stat`, `repeats` timed `measure` operations, `cpu.stat`, then
//    `confirm` that the last result has the bound summary. Extend the normal window once
//    if its initial repeats used less CPU than the target. Keep every timed operation.
// Every operation must end with exactly its start and complete meter records, in time order, and
// only `verify` adds its four work records between them. A dropped, failed or extra record
// stops the pass. The worker group must stay the same group throughout. The pass stops at the
// first operation that does not complete, the first records that do not bind to it, or the first
// reading that is missing, before any further engine operation: a later sample would measure a
// worker in an unknown state. The memory events and peak are read last, from outside.
import type { CaseId } from './cases';
import {
  type CpuStat,
  type OpSample,
  type WindowSample,
  type WorkCounts,
  type WorkerLimitsText,
  expectedCounts,
  expectedLimits,
  validMeasurement,
  windowRepeats,
} from './evidence';
import { type BenchOp, benchRevision } from './payload';
import { BENCH_PROFILE } from './profile';
import type { Workload, WorkloadSize } from './workload-types';

/** One worker meter record of an operation: kind, gate time and value. */
export interface MeterRecord {
  readonly kind: number;
  readonly tMicros: number;
  readonly value: number;
}

/** The worker group `memory.events` counters that a pass reads. */
export interface MemoryEvents {
  readonly oom: number;
  readonly oomKill: number;
  readonly max: number;
}

export interface PassDeps {
  /** Submit one compute operation and wait for its end. `wallMicros` spans submit to end. */
  submit(revision: number): Promise<{
    readonly completed: boolean;
    readonly wallMicros: number;
    readonly records: readonly MeterRecord[];
  }>;
  /** An opaque handle of the single live worker group, or null. */
  group(): Promise<string | null>;
  /** The worker group limits, raw kernel text, read from outside. Null when unreadable. */
  limits(): Promise<WorkerLimitsText | null>;
  /** The worker group `cpu.stat`, read from outside. Null when unreadable. */
  cpu(): Promise<CpuStat | null>;
  /** The worker group `memory.events`, read from outside. Null when unreadable. */
  memoryEvents(): Promise<MemoryEvents | null>;
  /** The worker group `memory.peak`, read from outside. Null when unreadable. */
  memoryPeak(): Promise<number | null>;
}

export interface PassMeasurement {
  readonly case: CaseId;
  readonly size: WorkloadSize;
  readonly limits: WorkerLimitsText | null;
  readonly samples: readonly OpSample[];
  readonly memoryEvents: {
    readonly before: MemoryEvents | null;
    readonly after: MemoryEvents | null;
  };
  readonly memoryPeakBytes: number | null;
  readonly groupStable: boolean;
  /** The meter records that the operations of the pass returned. */
  readonly records: number;
  /** The first step that did not complete, or null. */
  readonly stopped: { readonly workload: string; readonly op: string } | null;
}

const START = 1;
const WORK = 2;
const COMPLETE = 3;

/** The gate time of a completed operation: from its start record to its complete record. */
export function workerMicros(records: readonly MeterRecord[]): number | null {
  const start = records.filter((r) => r.kind === START);
  const end = records.filter((r) => r.kind === COMPLETE);
  if (start.length !== 1 || end.length !== 1 || records.some((r) => r.kind > COMPLETE)) return null;
  const d = end[0]!.tMicros - start[0]!.tMicros;
  return Number.isSafeInteger(d) && d >= 0 ? d : null;
}

/**
 * The counts of a verify operation: exactly a start record, four work records in the order of
 * `VERIFY_RECORDS`, and a complete record, with no dropped or other record. Else null.
 */
export function reportedCounts(
  records: readonly MeterRecord[]
): (WorkCounts & { digest: number }) | null {
  const kinds = records.map((r) => r.kind).join(',');
  if (kinds !== `${START},${WORK},${WORK},${WORK},${WORK},${COMPLETE}`) return null;
  const [size, units, results, digest] = records.slice(1, 5).map((r) => r.value);
  const ok = [size, units, results, digest].every((v) => Number.isSafeInteger(v) && v! >= 0);
  return ok ? { size: size!, units: units!, results: results!, digest: digest! } : null;
}

const sameLimits = (a: WorkerLimitsText | null, b: WorkerLimitsText): boolean =>
  a !== null &&
  a.memoryMax === b.memoryMax &&
  a.swapMax === b.swapMax &&
  a.cpuMax === b.cpuMax &&
  a.pidsMax === b.pidsMax;

/**
 * True when the records of a completed operation are exactly its start record, the four work
 * records of `verify` only, and its complete record, in time order. A dropped record (kind 7), a
 * refused, cancelled or failed end, a missing end or an extra record is false.
 */
export function recordsBound(op: BenchOp, records: readonly MeterRecord[]): boolean {
  const work = op === 'verify' ? [WORK, WORK, WORK, WORK] : [];
  const want = [START, ...work, COMPLETE];
  return (
    records.length === want.length &&
    records.every(
      (r, i) =>
        r.kind === want[i] &&
        Number.isSafeInteger(r.tMicros) &&
        r.tMicros >= 0 &&
        (i === 0 || r.tMicros >= records[i - 1]!.tMicros)
    )
  );
}

/**
 * The normal pass sets the final count from the CPU readings. The slowdown pass requires
 * that count for each workload and repeats the same work.
 */
export async function runPass(
  id: CaseId,
  table: readonly Workload[],
  size: WorkloadSize,
  deps: PassDeps,
  repeats: ReadonlyMap<string, number> = new Map()
): Promise<PassMeasurement> {
  const samples: OpSample[] = [];
  const memoryBefore = await deps.memoryEvents();
  const group = await deps.group();
  const limits = await deps.limits();
  let stopped: PassMeasurement['stopped'] = null;
  let groupStable = group !== null;
  let records = 0;
  const stop = (workload: string, op: string) => {
    stopped = { workload, op };
  };
  /** Submit one operation. It counts only when it completed with exactly its own records. */
  const run = async (op: BenchOp, revision: number) => {
    const r = await deps.submit(revision);
    records += r.records.length;
    const bound = r.completed && recordsBound(op, r.records);
    if (bound && op === 'measure' && !validMeasurement(r.wallMicros, workerMicros(r.records)))
      return { ...r, bound: false, problem: 'measure-wall' };
    return { ...r, bound, problem: r.completed ? `${op}-records` : op };
  };
  if (group === null) stop('', 'preflight-group');
  else if (!sameLimits(limits, expectedLimits(id))) stop('', 'preflight-limits');
  else if (memoryBefore === null) stop('', 'preflight-memory');
  for (let index = 0; stopped === null && index < table.length; index++) {
    const w = table[index]!;
    const rev = (op: BenchOp) => benchRevision({ op, size, index });
    // No engine operation of a workload starts without a usable outside CPU reading.
    if ((await deps.cpu()) === null) {
      stop(w.id, 'cpu');
      break;
    }
    const prepared = await run('prepare', rev('prepare'));
    if (!prepared.bound) {
      stop(w.id, prepared.problem);
      break;
    }
    // A fresh baseline right before the timed operation.
    const before = await deps.cpu();
    if (before === null) {
      stop(w.id, 'cpu');
      break;
    }
    const measured = await run('measure', rev('measure'));
    const after = await deps.cpu();
    if (!measured.bound) {
      stop(w.id, measured.problem);
      break;
    }
    if (after === null) {
      stop(w.id, 'cpu');
      break;
    }
    const verified = await run('verify', rev('verify'));
    const sample: OpSample = {
      workload: w.id,
      cap: w.cap,
      expected: expectedCounts(w, size),
      reported: verified.bound ? reportedCounts(verified.records) : null,
      wallMicros: measured.wallMicros,
      workerMicros: workerMicros(measured.records),
      before,
      after,
      verified: verified.bound,
      window: null,
    };
    if (!verified.bound) {
      samples.push(sample);
      stop(w.id, verified.problem);
      break;
    }
    const n =
      id === 'normal' ? windowRepeats(after.usageMicros - before.usageMicros) : repeats.get(w.id);
    if (n === undefined || !Number.isSafeInteger(n) || n < 1 || n > BENCH_PROFILE.maxRepeats) {
      samples.push(sample);
      stop(w.id, 'window-repeats');
      break;
    }
    const window = await runWindow(deps, run, rev('measure'), rev('confirm'), n, id === 'normal');
    samples.push({ ...sample, window: window.sample });
    if (window.stopped) {
      stop(w.id, window.stopped);
      break;
    }
    if ((await deps.group()) !== group) {
      groupStable = false;
      stop(w.id, 'group-changed');
      break;
    }
  }
  return {
    case: id,
    size,
    limits,
    samples,
    memoryEvents: { before: memoryBefore, after: await deps.memoryEvents() },
    memoryPeakBytes: await deps.memoryPeak(),
    groupStable,
    records,
    stopped,
  };
}

type Run = (
  op: BenchOp,
  revision: number
) => Promise<{ readonly bound: boolean; readonly wallMicros: number; readonly problem: string }>;

async function runWindow(
  deps: PassDeps,
  run: Run,
  measure: number,
  confirm: number,
  estimate: number,
  normal: boolean
): Promise<{ sample: WindowSample | null; stopped: string | null }> {
  const before = await deps.cpu();
  if (before === null) return { sample: null, stopped: 'window-cpu' };
  let wall = 0;
  let repeats = 0;
  let target = estimate;
  let atEstimate: CpuStat | undefined;
  let after: CpuStat | null;
  do {
    while (repeats < target) {
      const r = await run('measure', measure);
      if (!r.bound) return { sample: null, stopped: `window-${r.problem}` };
      wall += r.wallMicros;
      repeats++;
    }
    after = await deps.cpu();
    if (!normal || !after || atEstimate) break;
    target = windowRepeats(after.usageMicros - before.usageMicros, repeats);
    if (target > repeats) atEstimate = after;
  } while (target > repeats);
  // No confirm operation without the closing reading of the window.
  if (after === null)
    return {
      sample: { repeats, wallMicros: wall, before, after, confirmed: false },
      stopped: 'window-cpu',
    };
  const confirmed = await run('confirm', confirm);
  const sample: WindowSample = {
    repeats,
    ...(atEstimate ? { atEstimate } : {}),
    wallMicros: wall,
    before,
    after,
    confirmed: confirmed.bound,
  };
  return { sample, stopped: confirmed.bound ? null : confirmed.problem };
}
