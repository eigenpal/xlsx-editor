// The worker opens of one workbook study case (server-workbook-calculation task 2.2;
// diagnostics.md: compressed and expanded bytes, parsed elements, existing cells, page faults,
// temporary bytes and peak memory of each open; cold open, warm reuse and recovery apart).
// Development-only.
//
// The supervisor emits one `workbook-opened` event after each completed and decoded open, with
// the open mode and the work of the package read, and one `operation-ended` event for the `open`
// operation, with its boundary readings. This module follows each worker through its phases in
// event order, matches each operation end with the begin of the same operation, worker and
// command, counts the completed `view` operations that each worker served while ready (warm
// reuse: a view on the same resident worker after its own open, never another open), and keeps
// only numbers under fixed keys and a mode from a fixed list. Worker ordinals pair events here and never leave this module. Anything that does
// not pair exactly, or any field outside the contract, is a fault; the evidence check refuses a
// case with any fault. Nothing here reads, scans or parses a workbook.
import type { SupervisorEvent } from '../../packages/server/src/supervisor/telemetry';
import {
  MAX_ACTIVATIONS,
  OPEN_MODES,
  OPEN_WORK_KEYS,
  type OpenMode,
  type OpenWorkKey,
} from './cases';

/** The boundary readings of one `open` operation, as its `operation-ended` event gives them. */
export const OPEN_READING_KEYS = [
  'elapsedMs',
  'cpuMicros',
  'peakMemoryBytes',
  'memorySampleCount',
  'memoryPeakAtBeginBytes',
  'memoryPeakAtEndBytes',
  'pageFaults',
  'majorPageFaults',
] as const;
export type OpenReadingKey = (typeof OPEN_READING_KEYS)[number];

export interface Activation {
  readonly mode: OpenMode;
  readonly work: Readonly<Record<OpenWorkKey, number>>;
  /** A missing or unreadable reading stays `null`: it is never a zero. */
  readonly open: Readonly<Record<OpenReadingKey, number | null>>;
  /** Completed `view` operations on this worker: the warm reuse of this open. */
  readonly views: number;
}

export interface ActivationSummary {
  /** In the order of their `workbook-opened` events, at most `MAX_ACTIVATIONS`. */
  readonly activations: readonly Activation[];
  /** Events that did not pair exactly or broke the contract. Must be 0. */
  readonly faults: number;
}

/** The exact keys of the work of a `workbook-opened` event. */
const WORK_KEYS: readonly string[] = OPEN_WORK_KEYS;

const isCount = (v: unknown): v is number =>
  typeof v === 'number' && Number.isSafeInteger(v) && v >= 0;
const isWorker = (v: unknown): v is number =>
  typeof v === 'number' && Number.isSafeInteger(v) && v > 0;

/** An executor operation ordinal. The runner reserves 0 for an operation that never began. */
const isOp = (v: unknown): v is number => typeof v === 'number' && Number.isSafeInteger(v) && v > 0;

/**
 * The retire causes of a lost worker: the link closed first, or the exit came first. A recovery
 * open follows only such a loss.
 */
const LOSS_CAUSES: readonly unknown[] = ['lost', 'connection-closed'];
/** The retire cause of the last worker of a case: the session close. */
const CLOSE_CAUSE = 'close';
/** The retire causes of a worker that a later worker of the same case follows. */
const HANDOFF_CAUSES: readonly unknown[] = [...LOSS_CAUSES, 'evict'];
/**
 * The retire causes that each open mode after the first requires of the worker before it. A
 * `new` open is only ever the first.
 */
const PREVIOUS_CAUSES: Readonly<Record<OpenMode, readonly unknown[]>> = {
  new: [],
  restore: ['evict'],
  recover: LOSS_CAUSES,
};

/**
 * The phases of one worker, in the order that the supervisor reports them: its `open` operation
 * begins and completes, `workbook-opened` follows, then `worker-ready`; client operations run
 * only while it is ready; `worker-retired` ends it. A failed open ends in `failed`.
 */
type Phase = 'opening' | 'loaded' | 'opened' | 'ready' | 'failed' | 'retired';

interface WorkerState {
  phase: Phase;
  readings: Record<OpenReadingKey, number | null> | null;
  /** The operation that runs on it now: a resident worker runs one at a time. */
  busy: number | null;
  /** Its retire cause, once retired. */
  cause: unknown;
  views: number;
}

/**
 * A duration of the supervisor clock: fractional milliseconds, finite, not negative and below
 * `Number.MAX_SAFE_INTEGER`. It is kept exactly as measured, never rounded: a short open stays
 * below the watchdog interval when it was below it.
 */
const isDuration = (v: unknown): v is number =>
  typeof v === 'number' && Number.isFinite(v) && v >= 0 && v < Number.MAX_SAFE_INTEGER;

/**
 * The readings of a completed `open`. The elapsed time is a duration (`isDuration`); every other
 * reading is a whole count. Absent or null: not measured. Any other value breaks the contract and
 * stays missing.
 */
function openReadings(r: Readonly<Record<string, unknown>>): {
  readings: Record<OpenReadingKey, number | null>;
  faults: number;
} {
  let faults = 0;
  const readings = Object.create(null) as Record<OpenReadingKey, number | null>;
  for (const k of OPEN_READING_KEYS) {
    const v = r[k];
    const valid = k === 'elapsedMs' ? isDuration(v) : isCount(v);
    if (v !== undefined && v !== null && !valid) faults++;
    readings[k] = valid ? (v as number) : null;
  }
  return { readings, faults };
}

/** The work of a `workbook-opened` event: exactly the work keys, each a whole count. */
function openWork(v: unknown): Record<OpenWorkKey, number> | null {
  const work = v !== null && typeof v === 'object' ? (v as Record<string, unknown>) : null;
  if (
    work === null ||
    Object.keys(work).length !== WORK_KEYS.length ||
    !WORK_KEYS.every((k) => Object.prototype.hasOwnProperty.call(work, k) && isCount(work[k]))
  )
    return null;
  const copy = Object.create(null) as Record<OpenWorkKey, number>;
  for (const k of OPEN_WORK_KEYS) copy[k] = work[k] as number;
  return copy;
}

/**
 * Pair the open events of one case. Pure; reads only the contract fields of each event. Each
 * operation end must match the begin of the same operation, worker, job and command, and a worker
 * runs one operation at a time. Each worker must pass its phases in order, and a view counts only
 * while its worker is ready, after its own successful open and before its retirement. Workers
 * follow each other: a worker opens only after every earlier one retired, the first open is
 * `new`, a later open has the mode that the retire cause of the worker before it requires, and
 * the last worker retires at the session close. Anything else is a fault.
 */
/**
 * One client job of a case. The admission job ordinal is 0 for a maintenance operation (the open
 * of a worker), and positive for a client operation. Jobs begin in increasing order, and each
 * runs attempts one at a time: a new attempt only after one that did not complete. Each job ends
 * once, after its last attempt, in the order that the jobs began.
 */
interface JobState {
  attempts: number;
  running: boolean;
  lastEnd: unknown;
  ended: boolean;
}

/** The job, attempt and order checks of one `operation-began` event. The count of faults. */
function beginJob(
  jobs: Map<number, JobState>,
  order: number[],
  command: unknown,
  job: number,
  attempt: unknown
): number {
  if (!isWorker(attempt)) return 1;
  // An open is maintenance (job 0); every other operation serves a client job.
  if (command === 'open') return job === 0 ? 0 : 1;
  if (job === 0) return 1;
  const j = jobs.get(job);
  if (j === undefined) {
    if (attempt !== 1 || (order.length > 0 && job < order.at(-1)!)) return 1;
    jobs.set(job, { attempts: 1, running: true, lastEnd: null, ended: false });
    order.push(job);
    return 0;
  }
  if (j.ended || j.running || j.lastEnd === 'completed' || attempt !== j.attempts + 1) return 1;
  j.attempts++;
  j.running = true;
  return 0;
}

export function summarizeActivations(events: readonly SupervisorEvent[]): ActivationSummary {
  let faults = 0;
  const jobs = new Map<number, JobState>();
  /** The client jobs in the order that they began, and the next one that may end. */
  const jobOrder: number[] = [];
  let nextEnded = 0;
  /** Supervisor clock milliseconds: monotonic, so never earlier than the event before. */
  let lastAt = 0;
  const workers = new Map<number, WorkerState>();
  const running = new Map<number, { worker: number; job: number; command: unknown }>();
  /** The workers in the order that their opens began. */
  const order: WorkerState[] = [];
  const seenOps = new Set<number>();
  const opened: { mode: OpenMode; work: Record<OpenWorkKey, number>; worker: number }[] = [];
  for (const e of events) {
    const r = e as unknown as Record<string, unknown>;
    const w = r.worker;
    const s = isWorker(w) ? workers.get(w) : undefined;
    if (!isDuration(r.atMs) || r.atMs < lastAt) faults++;
    else lastAt = r.atMs;
    switch (r.kind) {
      case 'operation-began': {
        if (!isWorker(w) || !isOp(r.op) || !isCount(r.job) || seenOps.has(r.op)) {
          faults++;
          break;
        }
        seenOps.add(r.op);
        faults += beginJob(jobs, jobOrder, r.command, r.job, r.attempt);
        running.set(r.op, { worker: w, job: r.job, command: r.command });
        if (r.command === 'open') {
          // The open begins on a new worker, once every earlier worker has retired.
          if (s !== undefined || order.some((x) => x.phase !== 'retired')) {
            faults++;
            break;
          }
          const fresh: WorkerState = {
            phase: 'opening',
            readings: null,
            views: 0,
            busy: r.op,
            cause: null,
          };
          workers.set(w, fresh);
          order.push(fresh);
        } else if (s?.phase !== 'ready' || s.busy !== null) {
          // Every other operation needs a ready and idle worker.
          faults++;
        } else s.busy = r.op;
        break;
      }
      case 'operation-ended': {
        const began = isOp(r.op) ? running.get(r.op) : undefined;
        if (
          began === undefined ||
          began.worker !== w ||
          began.job !== r.job ||
          began.command !== r.command
        ) {
          faults++;
          break;
        }
        running.delete(r.op as number);
        if (s !== undefined && s.busy === r.op) s.busy = null;
        const job = jobs.get(began.job);
        if (job !== undefined && job.running) {
          job.running = false;
          job.lastEnd = r.end;
        }
        // A completed operation always replies: a framed reply is never empty.
        if (r.end === 'completed' && !(isCount(r.replyBytes) && r.replyBytes > 0)) faults++;
        if (r.command === 'open' && s?.phase === 'opening') {
          if (r.end !== 'completed') {
            s.phase = 'failed';
            break;
          }
          const read = openReadings(r);
          faults += read.faults;
          s.readings = read.readings;
          s.phase = 'loaded';
        } else if (r.command === 'view' && r.end === 'completed') {
          if (s?.phase === 'ready') s.views++;
          else faults++;
        }
        break;
      }
      case 'workbook-opened': {
        const work = openWork(r.work);
        const mode = r.mode;
        if (
          s?.phase !== 'loaded' ||
          typeof mode !== 'string' ||
          !(OPEN_MODES as readonly string[]).includes(mode) ||
          work === null ||
          opened.length >= MAX_ACTIVATIONS
        ) {
          faults++;
          break;
        }
        // The first worker opens `new`; a later one by the mode that the loss or eviction of the
        // worker before it requires.
        const previous = order[order.indexOf(s) - 1];
        if (
          previous === undefined
            ? mode !== 'new'
            : !PREVIOUS_CAUSES[mode as OpenMode].includes(previous.cause)
        )
          faults++;
        s.phase = 'opened';
        opened.push({ mode: mode as OpenMode, work, worker: w as number });
        break;
      }
      case 'job-ended': {
        // Once, after its last attempt ended, in the order that the jobs began. A completed job
        // has a completed last attempt.
        const job = jobs.get(r.job as number);
        if (
          job === undefined ||
          job.ended ||
          job.running ||
          jobOrder[nextEnded] !== r.job ||
          (r.cause === 'completed' && job.lastEnd !== 'completed')
        )
          faults++;
        if (job !== undefined && !job.ended) {
          job.ended = true;
          if (jobOrder[nextEnded] === r.job) nextEnded++;
        }
        break;
      }
      case 'worker-ready':
        if (s?.phase === 'opened') s.phase = 'ready';
        else faults++;
        break;
      case 'worker-retired':
        // A worker retires once, and never while an operation runs on it.
        if (s === undefined || s.phase === 'retired') faults++;
        else {
          if (s.busy !== null) faults++;
          s.phase = 'retired';
          s.cause = r.cause;
        }
        break;
    }
  }
  // Every operation ended, every job ended, and every worker of the case retired by its end.
  faults += running.size;
  for (const j of jobs.values()) if (!j.ended) faults++;
  for (const s of workers.values()) if (s.phase !== 'retired') faults++;
  // The session close retires the last worker. Every earlier one was lost or evicted: the case
  // went on without it.
  order.forEach((x, i) => {
    if (x.phase !== 'retired') return;
    if (i === order.length - 1 ? x.cause !== CLOSE_CAUSE : !HANDOFF_CAUSES.includes(x.cause))
      faults++;
  });
  const activations = opened.map(({ mode, work, worker }): Activation => {
    const s = workers.get(worker)!;
    const open = Object.create(null) as Record<OpenReadingKey, number | null>;
    for (const k of OPEN_READING_KEYS) open[k] = s.readings![k];
    return { mode, work, open, views: s.views };
  });
  return { activations, faults };
}
