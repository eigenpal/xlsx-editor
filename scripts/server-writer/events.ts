// The event checks of one writer study case (server-workbook-calculation task 2.3; server
// diagnostics, "Account for each boundary"). Development-only. ECMA-376 is silent on server
// events.
//
// The worker opens are paired by the workbook study (`summarizeActivations`). An editable
// session adds two commands: `write`, a client job like `view`, and `confirm`, a maintenance
// operation (job 0) that makes a committed edit durable right after its write. The workbook
// pairing refuses any maintenance operation but an open, so this module checks the confirms
// itself and hands the other events to it, one session at a time. A confirm must begin on a ready, idle worker right
// after a completed write of that worker, run once (attempt 1), end completed with a reply, and
// end before any other operation of the worker begins. Anything else is a fault. The writes of
// each worker are checked at the outside readings of the study (`study-run.ts`).
//
// Each case also has one exact event sequence (`expectedEvents`): every operation with its
// command and worker, every confirm right after the job of its committed write, new and growing
// operation ids and client jobs, times that never go back, and each retirement after the last
// operation of its worker. Any other order, a confirm moved to another write or worker, an
// operation id used twice, or an event after a retirement fails the case (`sequenceFaults`).
//
// A save (task 2.4) that reaches the supervisor runs one `save`, a client job like `view`, under
// the save lock of residency (`save-acquired`, then `save-released`). A save that the worker
// refuses still completes its operation with a reply: the refusal is the reply. A reopen closes
// the session, which retires its worker as `close`, then opens a new session on a new worker.
import type { SupervisorEvent } from '../../packages/server/src/supervisor/telemetry';
import { type Activation, summarizeActivations } from '../server-calculation/activations';
import { LOSS_CAUSES, TELEMETRY_KEYS, type Telemetry } from '../server-calculation/telemetry';
import { CASE_PLAN, OPERATION_PLAN, type WriterCaseId, expectedLaunches } from './cases';

export interface WriterActivations {
  /** The worker opens, in order, in the record shape of the workbook study. */
  readonly activations: readonly Activation[];
  /** Events that did not pair exactly or broke the contract. Must be 0. */
  readonly faults: number;
}

const isPositive = (v: unknown): v is number =>
  typeof v === 'number' && Number.isSafeInteger(v) && v > 0;

// The general study counts operations. The exact sequence below checks all
// writer events, including the attempt that could not start a worker job.
const WRITER_KINDS = [
  'writer-attempt',
  'writer-stopped',
  'writer-answered',
  'journal-appended',
  'writer-replayed',
  'save-ended',
  'delivery-ended',
] as const satisfies readonly SupervisorEvent['kind'][];
type WriterKind = (typeof WRITER_KINDS)[number];

export function generalEvent(event: SupervisorEvent): boolean {
  return !WRITER_KINDS.some((kind) => event.kind === kind);
}

/** Pair the events of one case. Pure; reads only the contract fields of each event. */
export function summarizeWriterActivations(events: readonly SupervisorEvent[]): WriterActivations {
  let faults = 0;
  const others: SupervisorEvent[] = [];
  /** The operation that runs on each worker now, and its command. */
  const busy = new Map<number, { op: number; command: unknown }>();
  /** The last completed operation of each worker, while nothing else began since. */
  const lastEnded = new Map<number, unknown>();
  const ready = new Set<number>();
  for (const e of events) {
    const r = e as unknown as Record<string, unknown>;
    const w = r.worker;
    const confirm = r.command === 'confirm';
    if (!confirm && generalEvent(e)) others.push(e);
    if (r.kind === 'worker-ready' && isPositive(w)) ready.add(w);
    if (r.kind === 'worker-retired' && isPositive(w)) ready.delete(w);
    if (r.kind === 'operation-began') {
      if (!isPositive(w) || !isPositive(r.op)) {
        faults += confirm ? 1 : 0;
        continue;
      }
      // A resident worker runs one operation at a time, a confirm too.
      if (busy.has(w)) faults++;
      if (
        confirm &&
        (r.job !== 0 || r.attempt !== 1 || !ready.has(w) || lastEnded.get(w) !== 'write')
      )
        faults++;
      busy.set(w, { op: r.op, command: r.command });
      lastEnded.delete(w);
    } else if (r.kind === 'operation-ended') {
      if (!isPositive(w)) {
        faults += confirm ? 1 : 0;
        continue;
      }
      const began = busy.get(w);
      if (began === undefined || began.op !== r.op || began.command !== r.command) {
        faults += confirm ? 1 : 0;
        continue;
      }
      busy.delete(w);
      const completed = r.end === 'completed';
      if (confirm) {
        if (!completed || r.job !== 0 || !isPositive(r.replyBytes)) faults++;
      }
      if (completed) lastEnded.set(w, r.command);
    }
  }
  faults += busy.size;
  // The workbook pairing knows one session: its last worker retires at the close. A reopen
  // starts a new session after that close, so each session is paired alone, in order. The exact
  // sequence of the case (`sequenceFaults`) fixes where each close may fall.
  const activations: Activation[] = [];
  let start = 0;
  for (let i = 0; i <= others.length; i++) {
    const r = others[i] as unknown as Record<string, unknown> | undefined;
    const closes = r !== undefined && r.kind === 'worker-retired' && r.cause === 'close';
    if (!closes && i < others.length) continue;
    const part = others.slice(start, i + (closes ? 1 : 0));
    start = i + 1;
    if (part.length === 0) continue;
    const workbook = summarizeActivations(part);
    activations.push(...workbook.activations);
    faults += workbook.faults;
  }
  return { activations, faults };
}

/** One event of the exact sequence of a case. */
export interface ExpectedEvent {
  readonly kind:
    | 'operation-began'
    | 'operation-ended'
    | 'job-ended'
    | 'workbook-opened'
    | 'worker-ready'
    | 'worker-retired'
    | WriterKind;
  /** Exact writer fields from the workload, independent of the recorded events. */
  readonly fields?: Readonly<Record<string, string | number | boolean | null>>;
  /** The worker in launch order (1 for the cold open), or null without a worker. */
  readonly worker: number | null;
  /** The command of an operation event. */
  readonly command?: 'open' | 'write' | 'confirm' | 'view' | 'save';
  /** The mode of an open. */
  readonly mode?: 'new' | 'recover';
  /** The retire causes that this retirement may give. */
  readonly causes?: readonly string[];
}

/** The retire causes of a planned loss, and of the session close. */
const LOST: readonly string[] = Object.freeze(['lost', 'connection-closed']);
const CLOSED: readonly string[] = Object.freeze(['close']);

/**
 * The exact supervisor events of a case, in order (`OPERATION_PLAN`). Each operation begins and
 * ends on its worker before the next event; a client job ends right after its operation; a
 * confirm follows the job of its committed write; a worker retires only after its last
 * operation, and a new worker opens only after the one before it retired.
 */
export function expectedEvents(id: WriterCaseId): readonly ExpectedEvent[] {
  const out: ExpectedEvent[] = [];
  let worker = 1;
  let writer = 0;
  let action = 0;
  let revision = 1;
  let saves = 0;
  let answers = 0;
  const refused = ['request-reused', 'stale-revision', 'store-refused'];
  const operation = (command: 'open' | 'write' | 'confirm' | 'view' | 'save') => {
    out.push({ kind: 'operation-began', worker, command });
    out.push({ kind: 'operation-ended', worker, command });
    if (command !== 'open' && command !== 'confirm') out.push({ kind: 'job-ended', worker: null });
  };
  const open = (mode: 'new' | 'recover') => {
    operation('open');
    if (mode === 'new') {
      writer++;
      revision = 1;
    }
    out.push({ kind: 'workbook-opened', worker, mode, fields: { writer, revision } });
    if (mode === 'recover')
      out.push({
        kind: 'writer-replayed',
        worker,
        fields: { mode, writer, revision, commands: revision - 1 },
      });
    out.push({ kind: 'worker-ready', worker });
  };
  open('new');
  for (const step of OPERATION_PLAN[id]) {
    if (step === 'loss') {
      out.push({ kind: 'worker-retired', worker, causes: LOST });
      action++;
      out.push({ kind: 'writer-attempt', worker: null, fields: { writer, action, worker: null } });
      out.push({
        kind: 'writer-stopped',
        worker: null,
        fields: { writer, action, reason: 'not-resident', job: null },
      });
      worker++;
      open('recover');
    } else if (step === 'reopen') {
      out.push({ kind: 'worker-retired', worker, causes: CLOSED });
      worker++;
      open('new');
    } else if (step === 'view') operation(step);
    else if (step === 'save') {
      operation(step);
      action++;
      saves++;
      if (id === 'save-stale' && saves === 1) {
        out.push({
          kind: 'save-ended',
          worker: null,
          fields: {
            writer,
            action,
            outcome: 'calculation-required',
            revision: null,
            caches: null,
            bytes: null,
          },
        });
      } else {
        out.push({
          kind: 'save-ended',
          worker: null,
          fields: {
            writer,
            action,
            outcome: 'saved',
            revision,
            caches: revision === 1 ? 'none' : 'kept',
          },
        });
        out.push({
          kind: 'delivery-ended',
          worker: null,
          fields: { writer, action, outcome: 'delivered', released: true },
        });
      }
    } else {
      action++;
      out.push({ kind: 'writer-attempt', worker, fields: { writer, action } });
      operation('write');
      if (step === 'commit') {
        const command = revision === 1 ? 'edit' : revision === 2 ? 'undo' : 'redo';
        revision++;
        const effect = {
          writer,
          action,
          origin: action,
          revision,
          command,
          history: command === 'edit' ? 'added' : 'moved',
          outcome: 'accepted',
        };
        out.push({ kind: 'journal-appended', worker, fields: effect });
        operation('confirm');
        out.push({
          kind: 'writer-answered',
          worker,
          fields: { ...effect, answer: 'committed', code: 'none' },
        });
      } else {
        // Only the first retry reuses the first edit. The remaining requests
        // in the receipt exercise have distinct reasons for refusal.
        const first = answers++ === 0;
        out.push({
          kind: 'writer-answered',
          worker,
          fields: {
            writer,
            action,
            revision,
            origin: first ? 1 : null,
            command: first ? 'edit' : 'none',
            answer: first ? 'duplicate' : 'refused',
            outcome: 'none',
            history: 'none',
            code: first ? 'none' : refused[answers - 2]!,
          },
        });
      }
    }
  }
  out.push({ kind: 'worker-retired', worker, causes: CLOSED });
  return Object.freeze(out);
}

const isTime = (v: unknown): v is number =>
  typeof v === 'number' && Number.isFinite(v) && v >= 0 && v < Number.MAX_SAFE_INTEGER;

/**
 * The events of a case that break its exact sequence: a missing or extra event, another kind,
 * command, worker, mode or retire cause, a time earlier than the event before, an operation id
 * that is not new and larger than every earlier one, an end that does not match its begin, an
 * attempt other than the first, a maintenance operation (open, confirm) outside job 0, a client
 * job that is not new and larger, or a job end of another job, cause or contributor count.
 * Each event counts at most once. Pure; reads only the contract fields.
 */
export function sequenceFaults(id: WriterCaseId, events: readonly SupervisorEvent[]): number {
  const want = expectedEvents(id);
  let faults = Math.abs(events.length - want.length);
  let lastAt = 0;
  let lastOp = 0;
  let lastJob = 0;
  let sequence = 0;
  let copyBytes: number | null = null;
  let endedJob: number | null = null;
  let running: { op: number; job: number } | null = null;
  const workers = new Map<number, unknown>();
  const used = new Set<unknown>();
  const n = Math.min(events.length, want.length);
  for (let i = 0; i < n; i++) {
    const r = events[i] as unknown as Record<string, unknown>;
    const t = want[i]!;
    let ok = r.kind === t.kind && isTime(r.atMs) && r.atMs >= lastAt;
    if (isTime(r.atMs) && r.atMs >= lastAt) lastAt = r.atMs;
    if (t.worker !== null) {
      const known = workers.get(t.worker);
      if (known === undefined) {
        // A worker is named first by the begin of its open: a new worker id.
        ok &&= isPositive(r.worker) && !used.has(r.worker);
        if (isPositive(r.worker)) {
          workers.set(t.worker, r.worker);
          used.add(r.worker);
        }
      } else ok &&= r.worker === known;
    }
    if (t.fields) for (const [key, value] of Object.entries(t.fields)) ok &&= r[key] === value;
    switch (t.kind) {
      case 'journal-appended':
        ok &&=
          r.job === lastJob &&
          isPositive(r.bytes) &&
          isPositive(r.sequence) &&
          (sequence === 0 || r.sequence === sequence + 1);
        if (isPositive(r.sequence)) sequence = r.sequence;
        break;
      case 'writer-answered':
        ok &&= r.job === lastJob;
        break;
      case 'save-ended':
        if (t.fields?.outcome === 'saved') {
          ok &&= isPositive(r.bytes);
          copyBytes = isPositive(r.bytes) ? r.bytes : null;
        }
        break;
      case 'delivery-ended':
        ok &&= copyBytes !== null && r.bytes === copyBytes;
        copyBytes = null;
        break;
      case 'operation-began': {
        const maintenance = t.command === 'open' || t.command === 'confirm';
        const job = r.job;
        ok &&=
          r.command === t.command &&
          isPositive(r.op) &&
          r.op > lastOp &&
          r.attempt === 1 &&
          (maintenance ? job === 0 : isPositive(job) && job > lastJob);
        if (isPositive(r.op)) lastOp = Math.max(lastOp, r.op);
        if (!maintenance && isPositive(job)) lastJob = Math.max(lastJob, job);
        running = isPositive(r.op) && typeof job === 'number' ? { op: r.op, job } : null;
        break;
      }
      case 'operation-ended':
        ok &&=
          running !== null &&
          r.op === running.op &&
          r.job === running.job &&
          r.command === t.command &&
          r.end === 'completed' &&
          isPositive(r.replyBytes);
        endedJob = running === null || running.job === 0 ? null : running.job;
        running = null;
        break;
      case 'job-ended':
        ok &&=
          endedJob !== null &&
          r.job === endedJob &&
          r.cause === 'completed' &&
          r.shutdown === false &&
          r.contributors === 1;
        endedJob = null;
        break;
      case 'workbook-opened':
        ok &&= r.mode === t.mode;
        break;
      case 'worker-ready':
        break;
      case 'worker-retired':
        ok &&= typeof r.cause === 'string' && (t.causes ?? []).includes(r.cause);
        break;
    }
    if (!ok) faults++;
  }
  return faults;
}

/**
 * The summary that the workload of a case requires. Each activation runs one `open` operation on
 * a new worker. Each delivered page runs one `view` and each delivered write one `write`; each
 * ends one job. Each commit runs one `confirm`, a maintenance operation that ends no job. A
 * refusal at admission never reaches the supervisor. A write that finds no resident session
 * restores it before admission and emits no refusal. The session close retires the last worker.
 * Every worker exits as `closed` with no limit charged and verified cleanup. Residency is the
 * workbook study's: nothing is checkpointed by eviction, preempted or refused, and at most one
 * worker is resident. Loss causes are in `LOSS_CAUSES`, counted together. Each save that reaches
 * the supervisor runs one `save` and ends one job, under one save lock. Each session (the first,
 * and one for each reopen) opens new, closes, and reserves, hands off and releases its active
 * residency once.
 */
export function expectedTelemetry(id: WriterCaseId): Telemetry {
  const p = CASE_PLAN[id];
  const launches = expectedLaunches(id);
  const writes = p.commits + p.duplicates + p.refusedAnswers;
  const saves = p.saves + p.saveRefusals;
  const sessions = 1 + p.reopens;
  const out: Record<string, number> = Object.create(null);
  for (const k of TELEMETRY_KEYS) out[k] = 0;
  Object.assign(out, {
    'began.open': launches,
    'ended.open.completed': launches,
    'began.view': p.pages,
    'ended.view.completed': p.pages,
    'began.write': writes,
    'ended.write.completed': writes,
    'began.confirm': p.commits,
    'ended.confirm.completed': p.commits,
    'began.save': saves,
    'ended.save.completed': saves,
    'jobs.completed': p.pages + writes + saves,
    workersReady: launches,
    'opened.new': sessions,
    'opened.recover': p.losses,
    'retired.close': sessions,
    'exit.closed': launches,
    'limit.none': launches,
    'cleanup.verified': launches,
    'residency.activate-begin': launches,
    'residency.active-reserved': sessions,
    'residency.slot-reserved': launches,
    'residency.launch-begin': launches,
    'residency.launched': launches,
    'residency.completed': 2 * launches,
    'residency.worker-lost': p.losses,
    'residency.worker-reclaimed': launches,
    'residency.slot-released': launches,
    'residency.save-acquired': saves,
    'residency.save-released': saves,
    'residency.handoff-confirmed': sessions,
    'residency.exit-requested': sessions,
    'residency.active-released': sessions,
    peakResidentWorkers: 1,
  });
  return Object.freeze(out);
}

/** The keys of a summary that differ from the workload. The loss causes are compared as a sum. */
export function telemetryMismatches(id: WriterCaseId, t: Telemetry): string[] {
  const want = expectedTelemetry(id);
  const loss = new Set<string>(LOSS_CAUSES);
  const out = TELEMETRY_KEYS.filter((k) => !loss.has(k) && t[k] !== want[k]);
  const lost = LOSS_CAUSES.reduce((n, k) => n + (t[k] ?? Number.NaN), 0);
  if (lost !== CASE_PLAN[id].losses) out.push('retired.loss');
  return out;
}
