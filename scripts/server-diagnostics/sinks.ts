// Event sinks that feed the supervisor and residency diagnostic events into a recorder
// (`openspec/changes/server-workbook-calculation/diagnostics.md`, "Account for each boundary",
// supervisor row, and "Correlation without authority"; tasks 1.3 and 8.1). Test-side only.
//
// Pass `supervisorSink(recorder).sink` as `SupervisorOptions.onEvent`, and
// `residencySink(recorder).sink` as `SupervisorOptions.onResidencyEvent` (or
// `ResidencyOptions.onEvent` for a residency manager on its own). A sink:
// - never throws and never waits, whatever it receives. It reads each field once inside a guard.
//   An event that it cannot read, or that has an unknown kind, becomes one refused record, so the
//   loss shows in the recorder (`loss.refused`) and in the reconciliation (`records-refused`).
// - writes only codes, run-local ordinals and bounded numbers. It copies no field it does not
//   name, so an extra field on an event never reaches a record.
// - keeps one bounded map: the job, attempt and command of each open operation, so the CPU
//   reading of an operation end names its attempt. Past `DIAGNOSTIC_LIMITS.operations` open
//   operations it counts an overflow and the CPU reading is refused, never guessed. An operation
//   end whose job or command differs from its begin contradicts it: the sink counts it as
//   unreadable (one refused record) and attributes no CPU.
//
// Mapping of a supervisor event (`supervisor/telemetry.ts`, `SupervisorEvent`):
// - `refused`: one `refuse` record. Its author is the most specific boundary that named a
//   reason: admission, then residency, then the supervisor.
// - `operation-began`: `operation-begin` with the command, the operation, the worker and, for a
//   job, its job and attempt; the value is the wait in milliseconds. A maintenance operation has
//   job 0 and names no job.
// - `operation-ended`: `operation-end` with the end and the reply bytes; `elapsed` with the
//   executor elapsed time; then the outside CPU reading as `cpu` for a job, and the sampled
//   group peak as `memory-sampled`. A missing executor reading is null. A measured zero
//   remains zero even if the operation has no memory or CPU reading.
// - `job-ended`: `end` with the cause and no attempt. Its job CPU is unavailable (null). Then
//   `contributors` with the request count, which proves no membership, and `shutdown` when the
//   job ended because of a close.
// - `preempted`: `preempt` of the job. The event names no replacement job.
// - `worker-ready`: `worker-ready`.
// - `worker-retired`: `retire` with the cause; then, when admission charged a limit, a
//   `limit-event` (the supervisor charges one only from outside evidence); then `exit` with the
//   attribution, unless it is `none` or `refused`; then `cleanup`; then the outside readings
//   that exist: `memory-peak` (the group high-water mark), `worker-cpu` and `pids-observed`. A
//   pids observation is never a cause, so it is only an observation.
// - `reclaim-confirmed`: `reclaim` with the count of workers.
// - `workbook-opened`: `workbook-open` with the mode and the worker, then one `open-work` for each
//   key of `OPEN_WORK_KEYS`, in that order, with its count. The sink checks the whole event first:
//   a mode outside `OPEN_MODES`, a worker that is not a positive ordinal, or work that is not
//   exactly those keys, each a whole count, makes the event unreadable and writes no other record.
//   The counts are numbers only: no package entry, part name or text crosses. The reconciliation
//   checks the counts against each other (`open-work-incomplete`, `open-work-mismatch`).
//
// - The writer events `journal-appended`, `writer-answered`, `save-ended` and `writer-replayed`
//   (`writer-trace.ts`, `mapWriterEvent`): the writer records of author `supervisor`. An event of
//   that kind with another shape is unreadable.
//
// A residency event (`residency/manager-types.ts`, `ResidencyEvent`) becomes one
// `residency-step` with the step, the action and the charged storage bytes, and for the step
// `refused`, one `refuse` record with the residency reason.

import { DIAGNOSTIC_LIMITS, type EventKind } from './catalog.ts';
import { OPEN_MODES, OPEN_WORK_KEYS, type OpenWorkKey } from './codes.ts';
import { isPositiveId } from './namespace.ts';
import type { EventInput, Recorder } from './recorder.ts';
import { mapWriterEvent, writerRecords } from './writer-trace.ts';

export interface SinkStats {
  /** Events read and mapped. */
  readonly events: number;
  /** Events that could not be read, or had an unknown kind. Each one is a refused record too. */
  readonly unreadable: number;
  /** Operation ends whose attempt the sink no longer followed. */
  readonly overflow: number;
}

export interface DiagnosticSink<E> {
  /** The sink to pass to an owner. Typed for the owner, safe for any value. */
  readonly sink: (event: E) => void;
  stats(): SinkStats;
}

/** Reads `key` of `value` once. A getter that throws, or a non-object, gives `undefined`. */
function field(value: unknown, key: string): unknown {
  try {
    return value !== null && typeof value === 'object'
      ? (value as Record<string, unknown>)[key]
      : undefined;
  } catch {
    return undefined;
  }
}

const isCount = (v: unknown): v is number =>
  typeof v === 'number' && Number.isSafeInteger(v) && v >= 0;

/** A string field, or `undefined` for any other value. Codes are checked by the recorder. */
const code = (v: unknown): string | undefined => (typeof v === 'string' ? v : undefined);

/**
 * The work of a `workbook-opened` event: exactly the keys of `OPEN_WORK_KEYS`, each read once and
 * each a whole count. Any other shape gives null, so an extra or a missing key never reaches a
 * record. A getter or proxy that throws is caught by the sink.
 */
function openWork(value: unknown): Readonly<Record<OpenWorkKey, number>> | null {
  if (value === null || typeof value !== 'object' || Array.isArray(value)) return null;
  const keys: readonly string[] = Object.keys(value);
  const known: readonly string[] = OPEN_WORK_KEYS;
  if (keys.length !== known.length || !keys.every((k) => known.includes(k))) return null;
  const work = Object.create(null) as Record<OpenWorkKey, number>;
  for (const key of OPEN_WORK_KEYS) {
    const n = field(value, key);
    if (!isCount(n)) return null;
    work[key] = n;
  }
  return work;
}

/** One malformed record: refused by the recorder, counted, and never echoing the input. */
const UNREADABLE: EventInput = Object.freeze({ author: 'harness', kind: 'refuse', code: null });

function counting(recorder: Recorder): {
  write(input: EventInput): void;
  unreadable(): void;
  stats: { events: number; unreadable: number; overflow: number };
} {
  const stats = { events: 0, unreadable: 0, overflow: 0 };
  return {
    write(input) {
      recorder.record(input);
    },
    unreadable() {
      stats.unreadable += 1;
      recorder.record(UNREADABLE);
    },
    stats,
  };
}

/** A sink for `SupervisorOptions.onEvent`. */
export function supervisorSink<E = unknown>(recorder: Recorder): DiagnosticSink<E> {
  const out = counting(recorder);
  const open = new Map<number, { job: number; attempt: unknown; command: unknown }>();
  const writer = writerRecords(recorder, 'supervisor');
  const write = (kind: EventKind, rest: Omit<EventInput, 'author' | 'kind'>): void =>
    out.write({ author: 'supervisor', kind, ...rest });

  const map = (event: unknown): boolean => {
    const kind = field(event, 'kind');
    switch (kind) {
      case 'refused': {
        const admission = code(field(event, 'admission'));
        const residency = code(field(event, 'residency'));
        const reason = code(field(event, 'reason'));
        if (admission === undefined || residency === undefined || reason === undefined)
          return false;
        if (admission !== 'none')
          out.write({ author: 'admission', kind: 'refuse', code: admission });
        else if (residency !== 'none')
          out.write({ author: 'residency', kind: 'refuse', code: residency });
        else write('refuse', { code: reason });
        return true;
      }
      case 'operation-began': {
        const op = field(event, 'op');
        const job = field(event, 'job');
        const attempt = field(event, 'attempt');
        const worker = field(event, 'worker');
        const wait = field(event, 'waitMs');
        if (!isCount(job)) return false;
        const forJob = job > 0;
        write('operation-begin', {
          code: code(field(event, 'command')) ?? null,
          operation: op,
          worker,
          job: forJob ? job : undefined,
          attempt: forJob ? attempt : undefined,
          value: typeof wait === 'number' ? wait : null,
        });
        if (isCount(op)) {
          if (open.size >= DIAGNOSTIC_LIMITS.operations) out.stats.overflow += 1;
          else open.set(op, { job, attempt, command: field(event, 'command') });
        }
        return true;
      }
      case 'operation-ended': {
        const op = field(event, 'op');
        const worker = field(event, 'worker');
        const cpu = field(event, 'cpuMicros');
        const peak = field(event, 'peakMemoryBytes');
        const elapsed = field(event, 'elapsedMs');
        if (op === 0 && field(event, 'end') === 'not-started') {
          // No execution means no operation ordinal and no elapsed reading.
          const job = field(event, 'job');
          if (
            !isCount(job) ||
            !isPositiveId(worker) ||
            cpu !== null ||
            elapsed !== null ||
            peak !== null ||
            field(event, 'replyBytes') !== 0
          )
            return false;
          write('operation-skipped', {
            code: code(field(event, 'command')) ?? null,
            worker,
            job: job || undefined,
          });
          return true;
        }
        write('operation-end', {
          code: code(field(event, 'end')) ?? null,
          operation: op,
          worker,
          value: field(event, 'replyBytes') as number,
        });
        write('elapsed', {
          operation: op,
          worker,
          value: elapsed as number | null,
        });
        const subject = isCount(op) ? open.get(op) : undefined;
        if (isCount(op)) open.delete(op);
        const job = field(event, 'job');
        // The end must name the job and command of its begin.
        const contradicted =
          subject !== undefined &&
          (subject.job !== job || subject.command !== field(event, 'command'));
        if (contradicted) out.unreadable();
        else if (cpu !== null && isCount(job) && job > 0) {
          if (subject === undefined) out.stats.overflow += 1;
          else write('cpu', { job: subject.job, attempt: subject.attempt, value: cpu as number });
        }
        if (peak !== null)
          write('memory-sampled', { worker, operation: op, value: peak as number });
        return true;
      }
      case 'job-ended': {
        const job = field(event, 'job');
        const shutdown = field(event, 'shutdown');
        if (typeof shutdown !== 'boolean') return false;
        write('end', { code: code(field(event, 'cause')) ?? null, job });
        write('contributors', { job, value: field(event, 'contributors') as number });
        if (shutdown) write('shutdown', { job });
        return true;
      }
      case 'preempted':
        write('preempt', { job: field(event, 'job') });
        return true;
      case 'worker-ready':
        write('worker-ready', { worker: field(event, 'worker') });
        return true;
      case 'worker-retired': {
        const worker = field(event, 'worker');
        const limit = code(field(event, 'limit'));
        const attribution = code(field(event, 'attribution'));
        const peak = field(event, 'peakMemoryBytes');
        const cpu = field(event, 'cpuMicros');
        const pids = field(event, 'pidsEvents');
        if (limit === undefined || attribution === undefined) return false;
        write('retire', { code: code(field(event, 'cause')) ?? null, worker });
        if (limit !== 'none') write('limit-event', { code: limit, worker });
        if (attribution !== 'none' && attribution !== 'refused')
          write('exit', { code: attribution, worker });
        write('cleanup', { code: code(field(event, 'cleanup')) ?? null, worker });
        if (peak !== null) write('memory-peak', { worker, value: peak as number });
        if (cpu !== null) write('worker-cpu', { worker, value: cpu as number });
        if (pids !== null) write('pids-observed', { worker, value: pids as number });
        return true;
      }
      case 'reclaim-confirmed':
        write('reclaim', { value: field(event, 'workers') as number });
        return true;
      case 'workbook-opened': {
        const worker = field(event, 'worker');
        const mode = code(field(event, 'mode'));
        const work = openWork(field(event, 'work'));
        const modes: readonly string[] = OPEN_MODES;
        if (!isPositiveId(worker) || mode === undefined || !modes.includes(mode) || work === null)
          return false;
        const writer = field(event, 'writer');
        const revision = field(event, 'revision');
        if (writer !== undefined && (!isPositiveId(writer) || !isPositiveId(revision)))
          return false;
        write('workbook-open', { code: mode, worker, session: writer });
        for (const key of OPEN_WORK_KEYS)
          write('open-work', { code: key, worker, value: work[key] });
        if (writer !== undefined)
          write('writer-open', { code: mode, worker, session: writer, value: revision as number });
        return true;
      }
      default:
        return mapWriterEvent(writer, event) === true;
    }
  };

  return {
    sink(event) {
      try {
        if (map(event)) out.stats.events += 1;
        else out.unreadable();
      } catch {
        out.unreadable();
      }
    },
    stats: () => Object.freeze({ ...out.stats }),
  };
}

/** A sink for `ResidencyOptions.onEvent`. */
export function residencySink<E = unknown>(recorder: Recorder): DiagnosticSink<E> {
  const out = counting(recorder);
  return {
    sink(event) {
      try {
        const step = code(field(event, 'step'));
        const action = field(event, 'action');
        const reason = field(event, 'reason');
        if (step === undefined) {
          out.unreadable();
          return;
        }
        out.write({
          author: 'residency',
          kind: 'residency-step',
          code: step,
          action,
          value: field(event, 'chargedBytes') as number,
        });
        if (step === 'refused')
          out.write({ author: 'residency', kind: 'refuse', code: code(reason) ?? null });
        out.stats.events += 1;
      } catch {
        out.unreadable();
      }
    },
    stats: () => Object.freeze({ ...out.stats }),
  };
}
