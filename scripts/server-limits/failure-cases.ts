// Real-workload evidence producers of the failure harness (server-workbook-calculation task 1.4;
// design.md section 6, "Resource limits and failure containment"; validation.md, "Checks to add
// before release" and "Size and failure matrix", rows "Process loss" and "Retention"; spec
// "Bounded resource use"; diagnostics.md, "Local cases and expected diagnoses", case 4). ECMA-376
// is silent on server resources: design section 1 makes them project decisions.
//
// One producer for each of the cases `memory`, `cpu`, `cancel-ack`, `cancel-timeout` and
// `second-session`. Each drives one supervisor through fixed synthetic steps and writes one case
// row in the shape of `cases.ts` and `evidence.ts`:
// - `external`: readings that the harness took itself from outside the worker groups
//   (`outside.ts`) and the harness clock.
// - `supervisor`: codes and counters of the supervisor: sink ends, events and counters.
// - `diagnostics`: the full task 8.1 bridge summary. A lost final record also needs a
//   separate `interruption` description with the cause that outside readings prove.
//
// Safety:
// - The workload is the trusted payload `payload.ts`. Its branches and sizes are fixed. A revision
//   that this module builds only selects a branch. Nothing here reads a request or a workbook.
// - Before any adverse step, the producer reads the worker group limits from outside and refuses
//   the step unless they show the reduced hard profile (`checkWorkerLimits`). The case then ends
//   `skipped`, which `evidence.ts` reports as a gap. No adverse step runs without that check.
// - Every wait is bounded by a constant. Nothing here starts a process, opens a socket or writes
//   host state. The live rig composes the production supervisor over an executor that the caller
//   opened, so the isolated gate and its release barrier apply to every worker.
//
// Provenance: only a rig from `createLiveRig` makes a live result. A result of any other rig is
// synthetic, and `liveEvidenceRow` refuses it, so a unit result never enters live evidence.
import type { LinuxExecutor } from '../../packages/server/src/isolation/executor';
import type { WorkerMeterRecord } from '../../packages/server/src/isolation/meter-receiver';
import type { ProfileLowering } from '../../packages/server/src/isolation/limits';
import {
  type RegionLayout,
  type RegionStore,
  layoutFor,
} from '../../packages/server/src/residency/region-store';
import type { EndCause } from '../../packages/server/src/admission/codes';
import { createProductionSupervisor } from '../../packages/server/src/supervisor/linux-port';
import { CAPSULE_TRANSPORT_LIMITS } from '../../packages/server/src/supervisor/capsule-payload';
import {
  type SupervisorLimitsInput,
  resolveSupervisorLimits,
} from '../../packages/server/src/supervisor/limits';
import type {
  CommandSink,
  SupervisorOptions,
  WorkbookSupervisor,
} from '../../packages/server/src/supervisor/supervisor';
import type { SupervisorEvent } from '../../packages/server/src/supervisor/telemetry';
import type { IncomingBody } from '../../packages/server/src/transport/incoming';
import { type BridgeResult, createDiagnosticBridge } from '../server-diagnostics/bridge';
import {
  KILLED_JOB_CASES,
  describeInterruption,
  type Interruption,
  killedJobProven,
} from './case-check';
import {
  CANCEL_KILL_SLACK_MS,
  type CaseId,
  HELD_REPLY_BYTES,
  type Gap,
  MIN_REDUCED_MEMORY_BYTES,
  SECOND_SESSION_FAILURES,
  checkCase,
} from './cases';
import type { GroupLimitsReading, OutsideProbe, PublishedSentinel } from './outside';
import {
  ALLOCATE_CAP_BYTES,
  ALLOCATE_CHUNK_BYTES,
  ALLOCATE_PAUSE_MS,
  BRANCH,
  BRANCH_MODULUS,
  type BranchName,
  CASE_REVISION_BASE,
  IGNORE_CAP_MS,
  MAX_REVISION,
  REDUCED_WORKER_MEMORY_BYTES,
  SPIN_CAP_MS,
} from './payload';
import { LIMITS_PROFILE as P } from './profile';

const KIB = 1024;
const MIB = 1024 * KIB;

export const PRODUCED_CASES = [
  'memory',
  'cpu',
  'cancel-ack',
  'cancel-timeout',
  'second-session',
] as const satisfies readonly CaseId[];
export type ProducedCaseId = (typeof PRODUCED_CASES)[number];

// ---- Profiles -------------------------------------------------------------------------------

/**
 * The executor lowering for every produced case: a disposable reduced-memory worker. The release
 * barrier proves these values from outside before any byte reaches the worker. Every other value
 * stays at the design profile. Lowering only: `resolveIsolationProfile` refuses a raise.
 */
export const LIMITS_EXECUTOR_LOWERING: ProfileLowering = Object.freeze({
  worker: Object.freeze({
    memoryBytes: REDUCED_WORKER_MEMORY_BYTES,
    heapMiB: 64,
    scratchBytes: 16 * MIB,
  }),
});

/** The CPU budget of the `cpu` case. The `spin` branch would run past it. */
export const CPU_CASE_BUDGET_MICROS = 400_000;
/** The idle period after which residency checkpoints the memory case session. */
export const MEMORY_CASE_IDLE_MS = 10_000;

/** Small disposable storage: two active, four idle regions and one save slot fit 4 MiB. */
const CASE_STORAGE = Object.freeze({
  activeStorageBytes: MIB,
  idleStorageBytes: 64 * KIB,
  saveSlotBytes: MIB,
  totalStorageBytes: 4 * MIB,
  ioChunkBytes: 64 * KIB,
});

/**
 * Trusted supervisor limits of one case (lowering only; the transport stays the capsule's). The
 * reservations fit the reduced worker: its soft limit is three quarters of 256 MiB.
 */
export function caseLimits(id: ProducedCaseId): Omit<SupervisorLimitsInput, 'transport'> {
  const supervisor: Record<string, number> = {
    residentReserveBytes: 16 * MIB,
    computeBytes: 8 * MIB,
  };
  const residency: Record<string, number> = { ...CASE_STORAGE };
  const admission: Record<string, number> = {};
  if (id === 'memory') {
    residency.idleWorkerTimeoutMs = MEMORY_CASE_IDLE_MS;
    residency.idleRetentionMs = 120_000;
  }
  if (id === 'cpu') {
    admission.jobCpuMicros = CPU_CASE_BUDGET_MICROS;
    supervisor.maintenanceCpuMicros = CPU_CASE_BUDGET_MICROS;
  }
  return Object.keys(admission).length === 0
    ? { residency, supervisor }
    : { admission, residency, supervisor };
}

/**
 * The region layout of one case, for `FileRegionStore.create(path, layout, chunk)`. Null when the
 * case limits do not resolve with the capsule transport limits.
 */
export function caseStoreLayout(id: ProducedCaseId): RegionLayout | null {
  const limits = resolveSupervisorLimits({
    ...caseLimits(id),
    transport: CAPSULE_TRANSPORT_LIMITS,
  });
  return limits.ok ? layoutFor(limits.value.residency) : null;
}

// ---- Rig ------------------------------------------------------------------------------------

/** The supervisor members that a producer uses. */
export type CaseSupervisor = Pick<
  WorkbookSupervisor,
  'open' | 'submit' | 'cancel' | 'counters' | 'records' | 'close' | 'limits'
>;

// Keep the full summary. Acceptance rechecks the fields independently of the case outcome.
export type DiagnosticsRow = Pick<BridgeResult, 'summary' | 'reconciliation'>;

export interface CaseRig {
  readonly caseId: ProducedCaseId;
  readonly supervisor: CaseSupervisor;
  /** Supervisor events in order, as the supervisor emitted them. */
  readonly events: readonly SupervisorEvent[];
  readonly outside: OutsideProbe;
  /** The prior published bytes, when the run keeps one. Required by the memory case. */
  readonly sentinel: PublishedSentinel | null;
  /** The harness clock, in milliseconds. */
  now(): number;
  /** The supervisor clock, in milliseconds: the clock of event `atMs`. */
  supervisorNow(): number;
  /** Waits on the harness clock. */
  pause(ms: number): Promise<void>;
  /** Close the supervisor, then read the summary and the job outcomes once. */
  finish(): Promise<DiagnosticsRow>;
}

const LIVE_RIGS = new WeakSet<CaseRig>();

/** The executor members that the live rig uses. A `LinuxExecutor` after a successful `open`. */
export type LiveExecutor = Pick<
  LinuxExecutor,
  'ready' | 'startResident' | 'forgetJob' | 'reap' | 'snapshot'
>;

export interface LiveRigOptions {
  readonly caseId: ProducedCaseId;
  /** Opened with `LIMITS_EXECUTOR_LOWERING` and the bundle of `payload.ts`. The caller closes it. */
  readonly executor: LiveExecutor;
  /** A new disposable store with the layout `layoutFor` of `caseLimits(caseId).residency`. */
  readonly store: RegionStore;
  readonly outside: OutsideProbe;
  readonly sentinel?: PublishedSentinel;
  readonly handoff?: SupervisorOptions['handoff'];
}

/** A live rig also takes the worker meter records of its executor, for its bridge. */
export interface LiveCaseRig extends CaseRig {
  /** Pass to the executor's `onWorkerMeter` while this rig runs its case. */
  onWorkerMeter(record: WorkerMeterRecord): void;
}

export type RigResult =
  | { readonly ok: true; readonly rig: LiveCaseRig }
  | { readonly ok: false; readonly reason: string };

/**
 * Composes the production supervisor for one case, with the diagnostic bridge on both sinks. One
 * rig serves one case. The supervisor clock is the process clock of `systemClock`.
 */
export function createLiveRig(options: LiveRigOptions): RigResult {
  if (!(PRODUCED_CASES as readonly string[]).includes(options?.caseId)) {
    return { ok: false, reason: 'case-unknown' };
  }
  const events: SupervisorEvent[] = [];
  const clock = (): number => performance.now();
  const bridge = createDiagnosticBridge({ maxWorkers: P.host.maxWorkers, clock });
  const created = createProductionSupervisor({
    executor: options.executor,
    store: options.store,
    limits: caseLimits(options.caseId),
    ...(options.handoff === undefined ? {} : { handoff: options.handoff }),
    onEvent: (event) => {
      events.push(event);
      bridge.onEvent(event);
    },
    onResidencyEvent: bridge.onResidencyEvent,
  });
  if (!created.ok) return { ok: false, reason: created.reason };
  const supervisor = created.value;
  let finished: Promise<DiagnosticsRow> | null = null;
  const rig: LiveCaseRig = {
    onWorkerMeter({ op, ...record }) {
      bridge.onWorkerRecord({ ...record, operation: op });
    },
    caseId: options.caseId,
    supervisor,
    events,
    outside: options.outside,
    sentinel: options.sentinel ?? null,
    now: clock,
    supervisorNow: clock,
    pause: (ms) => new Promise((resolve) => setTimeout(resolve, ms)),
    finish() {
      finished ??= (async () => {
        await supervisor.close();
        return bridge.finish({
          counters: supervisor.counters(),
          records: supervisor.records(),
          isolation: options.executor.snapshot(),
          memoryLimitBytes: REDUCED_WORKER_MEMORY_BYTES,
        });
      })();
      return finished;
    },
  };
  LIVE_RIGS.add(rig);
  return { ok: true, rig };
}

// ---- Results --------------------------------------------------------------------------------

export interface Step {
  readonly name: string;
  readonly pass: boolean;
}

export type Outcome = 'pass' | 'fail' | 'skipped';

export interface CaseRow {
  readonly id: ProducedCaseId;
  readonly outcome: Outcome;
  readonly external: Record<string, unknown>;
  readonly supervisor: Record<string, unknown>;
  readonly diagnostics: BridgeResult['summary'];
  readonly interruption: Interruption | null;
}

export interface ProducedCase {
  readonly id: ProducedCaseId;
  readonly source: 'live' | 'synthetic';
  readonly row: CaseRow;
  /** The gaps of `checkCase` for this row. */
  readonly gaps: readonly Gap[];
  /**
   * The worker group limits that the checked-limits gate read from outside, one per checked
   * group, in order. The reduced memory limit is `memoryMaxBytes`.
   */
  readonly observedLimits: readonly GroupLimitsReading[];
  /** Fixed step names of the run, in order. They decide the outcome with the gaps. */
  readonly steps: readonly Step[];
}

const LIVE_RESULTS = new WeakSet<ProducedCase>();

/** The evidence row of a live result, or null for a synthetic one. */
export function liveEvidenceRow(result: ProducedCase): CaseRow | null {
  return LIVE_RESULTS.has(result) ? result.row : null;
}

// ---- Bounds ---------------------------------------------------------------------------------

/** Poll period of outside readings and of sink ends. */
export const POLL_MS = 10;
/** Longest wait for an activation, a short job or a sink end. */
const STEP_LIMIT_MS = 15_000;
/** Longest wait for the allocate branch to end: every chunk and pause, plus margin. */
const ALLOCATE_LIMIT_MS =
  (ALLOCATE_CAP_BYTES / ALLOCATE_CHUNK_BYTES) * (ALLOCATE_PAUSE_MS + 50) + 5_000;
/** Longest wait for the outside listing to show a removed group. */
const GONE_LIMIT_MS = 5_000;

/** Fixed session keys. No value comes from outside this module. */
const A: Key = Object.freeze({ tenant: 1, workbook: 11, session: 101 });
const B: Key = Object.freeze({ tenant: 2, workbook: 22, session: 202 });
type Key = { readonly tenant: number; readonly workbook: number; readonly session: number };
const ECHO_BODY = Object.freeze([1, 2, 3, 4]);
// The fixed edit body whose echo the slow reader of the cpu case holds unread. Its size is shared
// with the case check (`cases.ts`).
export { HELD_REPLY_BYTES };
const heldReplyBody = (): Uint8Array =>
  Uint8Array.from({ length: HELD_REPLY_BYTES }, (_, i) => (i * 29 + 11) & 0xff);

/** The reader of the cpu case: `hold` it unread; controls `drain` it at once or take `absent`. */
export type CpuReader = 'hold' | 'drain' | 'absent';

/**
 * An edit and its echo: sent bytes, reader, sink ends, a late reply, the reply body, its declared
 * (outstanding while unread) and read bytes, first read time, byte equality, and reading stopped.
 */
interface HeldEdit extends Job {
  readonly sent: Uint8Array;
  readonly reader: CpuReader;
  ends: number;
  replyAfterEnd: boolean;
  body: IncomingBody | null;
  declaredBytes: number;
  readBytes: number;
  firstReadAt: number | null;
  intact: boolean;
  drained: boolean;
}

// ---- Run ------------------------------------------------------------------------------------

interface Job {
  readonly request: number;
  readonly mark: number;
  readonly accepted: boolean;
  ended: { readonly cause: EndCause; readonly at: number } | null;
  replies: number;
}

interface Opened {
  readonly ok: boolean;
  readonly mode: string | null;
  readonly worker: number | null;
  readonly group: string | null;
}

class Run {
  readonly steps: Step[] = [];
  /** Every edit, the held one too: `finishCase` requires one exact echo of each. */
  readonly edits: HeldEdit[] = [];
  readonly observed: GroupLimitsReading[] = [];
  #request = 0;
  #revision = 0;
  constructor(readonly rig: CaseRig) {}

  step(name: string, pass: boolean): boolean {
    this.steps.push({ name, pass });
    return pass;
  }

  get mark(): number {
    return this.rig.events.length;
  }

  /** Waits until `done` is true, at most `limitMs` on the harness clock. */
  async until(done: () => boolean | Promise<boolean>, limitMs: number): Promise<boolean> {
    const end = this.rig.now() + limitMs;
    for (;;) {
      if (await done()) return true;
      if (this.rig.now() >= end) return false;
      await this.rig.pause(POLL_MS);
    }
  }

  /** A fresh increasing revision that selects one payload branch. */
  revision(branch: BranchName | 'edit'): number {
    this.#revision++;
    const code = branch === 'edit' ? 0 : BRANCH[branch];
    const revision = CASE_REVISION_BASE + this.#revision * BRANCH_MODULUS + code;
    if (revision > MAX_REVISION) throw new Error('revision bound');
    return revision;
  }

  /** Opens a session and finds its worker and its new outside group. */
  async open(key: Key): Promise<Opened> {
    const before = new Set((await this.rig.outside.workerGroups()) ?? []);
    const mark = this.mark;
    // Poll on the harness clock: the wait stays bounded, and a manual clock keeps moving.
    const held: { result: Awaited<ReturnType<CaseSupervisor['open']>> | null } = { result: null };
    void this.rig.supervisor.open(key).then(
      (r) => {
        held.result = r;
      },
      () => undefined
    );
    await this.until(() => held.result !== null, STEP_LIMIT_MS);
    const opened = held.result;
    if (opened === null || !opened.ok) return { ok: false, mode: null, worker: null, group: null };
    const ready = this.rig.events
      .slice(mark)
      .filter((e) => e.kind === 'worker-ready')
      .at(-1);
    const after = (await this.rig.outside.workerGroups()) ?? [];
    const fresh = after.filter((g) => !before.has(g));
    return {
      ok: true,
      mode: opened.value.mode,
      worker: ready?.kind === 'worker-ready' ? ready.worker : null,
      group: fresh.length === 1 ? (fresh[0] ?? null) : null,
    };
  }

  #sink(job: { ended: Job['ended']; replies: number; ends?: number }, read: boolean): CommandSink {
    const sink: CommandSink = {
      ended: (end) => {
        if (job.ends !== undefined) job.ends++;
        job.ended ??= { cause: end.cause, at: this.rig.now() };
      },
    };
    if (!read) return sink;
    return {
      ...sink,
      reply: (reply) => {
        job.replies++;
        reply.body.discard();
      },
    };
  }

  /** A compute of one branch. `read: false` leaves the reply unread: a blocked reader. */
  compute(key: Key, branch: BranchName, read = true): Job {
    const state = { ended: null as Job['ended'], replies: 0 };
    const mark = this.mark;
    const request = ++this.#request;
    const sent = this.rig.supervisor.submit({
      kind: 'compute',
      ...key,
      request,
      revision: this.revision(branch),
      sink: this.#sink(state, read),
    });
    return Object.assign(state, { request, mark, accepted: sent.ok });
  }

  /** A small fixed edit: four bytes through the bounded echo, read and checked at once. */
  edit(key: Key): HeldEdit {
    return this.heldEdit(key, 'drain', Uint8Array.from(ECHO_BODY));
  }
  /** Exact echo: one `completed` end, one reply before it, exactly the sent bytes, read fully. */
  echoExact(e: HeldEdit): boolean {
    const n = e.sent.length;
    const reply = e.replies === 1 && !e.replyAfterEnd && e.declaredBytes === n;
    const read = e.drained && e.intact && e.readBytes === n;
    return e.accepted && e.ends === 1 && e.ended?.cause === 'completed' && reply && read;
  }

  /**
   * A fixed nonempty edit whose echo reply the sink keeps without reading. Controls: `drain`
   * reads the whole reply at once; `absent` gives a sink without a reply callback. A second reply
   * is a fault: the sink drops it, and the edit is no longer intact.
   */
  heldEdit(key: Key, reader: CpuReader, sent: Uint8Array = heldReplyBody()): HeldEdit {
    const request = ++this.#request;
    const job = { request, mark: this.mark, accepted: false, ended: null, replies: 0, ends: 0 };
    const extra = { body: null, declaredBytes: 0, readBytes: 0, firstReadAt: null };
    const flags = { replyAfterEnd: false, intact: true, drained: false };
    const state: HeldEdit = { ...job, ...extra, ...flags, sent: sent.slice(), reader };
    this.edits.push(state);
    const sink: CommandSink = this.#sink(state, false);
    if (reader !== 'absent') {
      sink.reply = (reply) => {
        state.replyAfterEnd ||= state.ends > 0;
        if (++state.replies > 1) return void ((state.intact = false), reply.body.discard());
        state.body = reply.body;
        state.declaredBytes = reply.body.declaredMaxBytes;
        if (reader === 'drain') this.drain(state).catch(() => void (state.intact = false));
      };
    }
    const body = sent.slice();
    const revision = this.revision('edit');
    const result = this.rig.supervisor.submit({
      kind: 'echo',
      ...key,
      request,
      revision,
      body,
      sink,
    });
    return Object.assign(state, { accepted: result.ok });
  }

  /** Reads the held reply to its end and compares it with the sent body. Bounded by its pages. */
  async drain(edit: HeldEdit): Promise<void> {
    const sent = edit.sent;
    for (let pages = 0; edit.body !== null && pages <= sent.length; pages++) {
      const read = await edit.body.next();
      if (read.kind !== 'page') {
        return void ((edit.intact &&= read.kind === 'end'), (edit.drained = true));
      }
      edit.firstReadAt ??= this.rig.now();
      const bytes = read.page.bytes;
      edit.intact &&= bytes.every((b, i) => sent[edit.readBytes + i] === b);
      edit.readBytes += bytes.length;
      read.page.release();
    }
    if (edit.body !== null) edit.intact = false;
    edit.drained = edit.body !== null;
  }

  async ended(job: Job, limitMs = STEP_LIMIT_MS): Promise<EndCause | null> {
    if (!job.accepted) return null;
    await this.until(() => job.ended !== null, limitMs);
    const edit = this.edits.find((e) => e === job && e.reader === 'drain' && e.replies > 0);
    if (edit !== undefined) await this.until(() => edit.drained, limitMs);
    return job.ended?.cause ?? null;
  }

  /** The executor operation of a job: the first compute or echo begin on the worker after it. */
  began(
    job: Job,
    worker: number | null
  ): Extract<SupervisorEvent, { kind: 'operation-began' }> | null {
    for (const e of this.rig.events.slice(job.mark)) {
      if (e.kind === 'operation-began' && e.worker === worker && e.job > 0) return e;
    }
    return null;
  }

  retired(
    worker: number | null,
    from = 0
  ): Extract<SupervisorEvent, { kind: 'worker-retired' }> | null {
    for (const e of this.rig.events.slice(from)) {
      if (e.kind === 'worker-retired' && e.worker === worker) return e;
    }
    return null;
  }

  /** No job, operation or transport reservation is held. */
  released(): boolean {
    const c = this.rig.supervisor.counters();
    return (
      c.supervisor.jobs === 0 &&
      c.supervisor.activeOperations === 0 &&
      c.transport.reservedBytes === 0
    );
  }

  async groupListed(group: string | null): Promise<boolean | null> {
    if (group === null) return null;
    const groups = await this.rig.outside.workerGroups();
    return groups === null ? null : groups.includes(group);
  }

  /**
   * The checked-limits gate before an adverse step: the worker group shows the reduced hard
   * profile from outside. Memory within the reduced bound and at least the isolation floor, no
   * swap, one CPU core at most and the design task limit at most.
   */
  async limitsChecked(
    group: string | null
  ): Promise<{ ok: boolean; memoryMaxBytes: number | null }> {
    if (group === null) return { ok: false, memoryMaxBytes: null };
    const l = await this.rig.outside.limits(group);
    this.observed.push({ ...l });
    const ok =
      l.memoryMaxBytes !== null &&
      l.memoryMaxBytes >= MIN_REDUCED_MEMORY_BYTES &&
      l.memoryMaxBytes <= REDUCED_WORKER_MEMORY_BYTES &&
      l.swapMaxBytes === 0 &&
      l.cpuQuotaMicros !== null &&
      l.cpuPeriodMicros !== null &&
      l.cpuQuotaMicros > 0 &&
      l.cpuPeriodMicros > 0 &&
      l.cpuQuotaMicros <= l.cpuPeriodMicros &&
      l.pidsMax !== null &&
      l.pidsMax > 0 &&
      l.pidsMax <= Number(P.cgroup.worker.pidsMax);
    return { ok, memoryMaxBytes: l.memoryMaxBytes };
  }
}

/** Whole milliseconds, rounded up: a bound never shrinks. */
const ceilMs = (ms: number): number => Math.max(0, Math.ceil(ms));

function finishCase(
  run: Run,
  id: ProducedCaseId,
  skipped: boolean,
  external: Record<string, unknown>,
  supervisor: Record<string, unknown>,
  diagnostics: DiagnosticsRow
): ProducedCase {
  const gaps = checkCase(id, { external, supervisor });
  const interruption = describeInterruption(diagnostics);
  if (KILLED_JOB_CASES.includes(id) && !skipped) {
    // The worker was killed: its trace must show exactly one interrupted operation of the
    // failed job, with the end cause of the case and the exit that outside records prove.
    run.step('interruption proven', killedJobProven(id, interruption, supervisor.endCause));
  }
  if (run.edits.length > 0) run.step('edits echoed exactly', run.edits.every(run.echoExact, run));
  const stepsOk = run.steps.length > 0 && run.steps.every((s) => s.pass);
  const outcome: Outcome = skipped ? 'skipped' : stepsOk && gaps.length === 0 ? 'pass' : 'fail';
  const result: ProducedCase = {
    id,
    source: LIVE_RIGS.has(run.rig) ? 'live' : 'synthetic',
    row: {
      id,
      outcome,
      external,
      supervisor,
      diagnostics: diagnostics.summary,
      interruption,
    },
    gaps,
    observedLimits: run.observed,
    steps: run.steps,
  };
  if (result.source === 'live') LIVE_RESULTS.add(result);
  return result;
}

// ---- Producers ------------------------------------------------------------------------------

/**
 * Memory: one accepted synthetic change becomes durable in an idle checkpoint and is restored and
 * verified. Then the `allocate` branch crosses the reduced hard limit. The outside `oom_kill`
 * count of the work group must rise. After the loss, the session recovers from its checkpoint,
 * the change verifies again, the failed calculation does not run again, an edit completes, and
 * the prior published sentinel keeps its bytes.
 */
export async function produceMemory(rig: CaseRig): Promise<ProducedCase> {
  const run = new Run(rig);
  const external: Record<string, unknown> = {};
  const supervisor: Record<string, unknown> = {};
  const sentinelBefore = rig.sentinel === null ? null : await rig.sentinel.read();
  run.step(
    'sentinel intact before',
    sentinelBefore !== null && sentinelBefore === rig.sentinel?.expectedSha256
  );
  const first = await run.open(A);
  run.step('open new', first.ok && first.mode === 'new');
  run.step('change applied', (await run.ended(run.compute(A, 'apply'))) === 'completed');
  const idleLimit = MEMORY_CASE_IDLE_MS + 10 * rig.supervisor.limits.own.sweepMs;
  run.step(
    'idle checkpoint durable',
    await run.until(() => {
      const c = rig.supervisor.counters();
      return c.supervisor.events.checkpointsDurable >= 1 && c.residency.evictionsCompleted >= 1;
    }, idleLimit)
  );
  const restored = await run.open(A);
  run.step('restore', restored.ok && restored.mode === 'restore');
  run.step('restored change verified', (await run.ended(run.compute(A, 'verify'))) === 'completed');

  const gate = await run.limitsChecked(restored.group);
  run.step('limits checked', gate.ok);
  if (!gate.ok) return finishCase(run, 'memory', true, external, supervisor, await rig.finish());
  external.memoryMaxBytes = gate.memoryMaxBytes;

  const oomBefore = (await rig.outside.workGroup()).oomKills;
  const failMark = run.mark;
  const alloc = run.compute(A, 'allocate');
  let memoryPeak: number | null = null;
  let swapPeak: number | null = null;
  await run.until(async () => {
    const p = await rig.outside.peaks(restored.group as string);
    if (p.memoryPeakBytes !== null) memoryPeak = Math.max(memoryPeak ?? 0, p.memoryPeakBytes);
    if (p.swapPeakBytes !== null) swapPeak = Math.max(swapPeak ?? 0, p.swapPeakBytes);
    return alloc.ended !== null;
  }, ALLOCATE_LIMIT_MS);
  const allocOp = run.began(alloc, restored.worker);
  await run.until(() => run.retired(restored.worker, failMark) !== null, STEP_LIMIT_MS);
  const oomAfter = (await rig.outside.workGroup()).oomKills;
  if (oomBefore !== null && oomAfter !== null) external.oomKillDelta = oomAfter - oomBefore;
  if (memoryPeak !== null) external.memoryPeakBytes = memoryPeak;
  if (swapPeak !== null) external.swapPeakBytes = swapPeak;

  const retired = run.retired(restored.worker, failMark);
  if (retired !== null) supervisor.attribution = retired.attribution;
  if (alloc.ended !== null) supervisor.endCause = alloc.ended.cause;
  supervisor.reservationsReleased = await run.until(() => run.released(), STEP_LIMIT_MS);

  const recovered = await run.open(A);
  supervisor.supervisorAlive = recovered.ok;
  const verified = (await run.ended(run.compute(A, 'verify'))) === 'completed';
  supervisor.acceptedEditsRecovered = recovered.ok && recovered.mode === 'recover' && verified;
  supervisor.failedCalculationReplayed =
    allocOp === null
      ? true
      : run.rig.events
          .slice(failMark)
          .some(
            (e) => e.kind === 'operation-began' && e.job === allocOp.job && e.op !== allocOp.op
          );
  run.step('failed operation identified', allocOp !== null);
  const next = await run.ended(run.edit(A));
  if (next !== null) supervisor.nextJobCause = next;
  const sentinelAfter = rig.sentinel === null ? null : await rig.sentinel.read();
  supervisor.publishedFileUnchanged = sentinelBefore !== null && sentinelAfter === sentinelBefore;
  return finishCase(run, 'memory', false, external, supervisor, await rig.finish());
}

/**
 * CPU: the `spin` branch runs under the lowered job budget while a slow reader holds the echo
 * reply of an earlier nonempty edit on the same worker, unread. The work group CPU, read from
 * outside, must reach the budget, and the executor watchdog kills. The unread reply:
 * - arrived complete before the spin, as a held replay that keeps no worker, exchange or page
 *   credit (`replay-body.ts`), so it cannot delay the kill;
 * - stayed unread until the worker group was gone, positive and within the edit reply limit,
 *   with the supervisor's own reply byte count equal to it (`bufferedReplyBytes`);
 * - is then read to its end, byte for byte equal to the sent body: released after termination.
 * Then the second open must recover the session, and one edit on it must complete with exactly
 * one reply equal to its body: two measured operations, the held and the recovered edit.
 * Controls: the reader `drain` reads the reply at once and `absent` takes no reply, so
 * `readerBlocked` must fail for each.
 */
export async function produceCpu(rig: CaseRig, reader: CpuReader = 'hold'): Promise<ProducedCase> {
  const run = new Run(rig);
  const external: Record<string, unknown> = {};
  const supervisor: Record<string, unknown> = {};
  const opened = await run.open(A);
  run.step('open new', opened.ok && opened.mode === 'new');
  const gate = await run.limitsChecked(opened.group);
  run.step('limits checked', gate.ok);
  if (!gate.ok) return finishCase(run, 'cpu', true, external, supervisor, await rig.finish());
  const edit = run.heldEdit(A, reader);
  run.step('held edit completed', (await run.ended(edit)) === 'completed');
  const replyLimit = rig.supervisor.limits.transport.channels.edit.maxBodyBytes;
  const editOp = rig.events
    .slice(edit.mark)
    .find((e) => e.kind === 'operation-ended' && e.worker === opened.worker && e.job > 0);
  // The worker group counts every worker: its delta is this worker's only when it is alone.
  const alone = (await rig.outside.workerGroups())?.length === 1;
  run.step('one worker group', alone);
  const before = (await rig.outside.workGroup()).cpuUsageMicros;
  const failMark = run.mark;
  const job = run.compute(A, 'spin', false);
  await run.ended(job, SPIN_CAP_MS + STEP_LIMIT_MS);
  const goneA = await run.until(
    async () => (await run.groupListed(opened.group)) === false,
    GONE_LIMIT_MS
  );
  const after = (await rig.outside.workGroup()).cpuUsageMicros;
  if (alone && before !== null && after !== null) external.cpuUsageMicros = after - before;
  supervisor.cpuBudgetMicros = rig.supervisor.limits.admission.jobCpuMicros;
  await run.until(() => run.retired(opened.worker, failMark) !== null, STEP_LIMIT_MS);
  const retired = run.retired(opened.worker, failMark);
  supervisor.kill = retired?.attribution ?? null;
  if (job.ended !== null) supervisor.endCause = job.ended.cause;
  // Blocked: one nonempty reply arrived, and no byte of it was read before the group was gone.
  const terminatedAt = rig.now();
  supervisor.readerBlocked =
    edit.replies === 1 &&
    edit.declaredBytes > 0 &&
    edit.firstReadAt === null &&
    goneA &&
    retired !== null;
  if (editOp?.kind === 'operation-ended') supervisor.bufferedReplyBytes = editOp.replyBytes;
  run.step(
    'unread reply bounded',
    edit.declaredBytes === HELD_REPLY_BYTES &&
      edit.declaredBytes <= replyLimit &&
      supervisor.bufferedReplyBytes === edit.declaredBytes &&
      rig.supervisor.counters().transport.peakReservedBytes <= P.transport.inFlightBytes
  );
  if (reader === 'hold') await run.drain(edit);
  run.step(
    'unread reply released after termination',
    edit.intact &&
      edit.readBytes === HELD_REPLY_BYTES &&
      edit.firstReadAt !== null &&
      edit.firstReadAt >= terminatedAt
  );
  const recovered = await run.open(A);
  const checked = run.edit(A);
  const next = await run.ended(checked);
  if (next !== null) supervisor.nextJobCause = next;
  const recover = recovered.ok && recovered.mode === 'recover' && next === 'completed';
  run.step('recover', recover && run.echoExact(checked));
  return finishCase(run, 'cpu', false, external, supervisor, await rig.finish());
}

/** Cancel with an acknowledgement: the job ends cancelled and the worker group stays. */
export async function produceCancelAck(rig: CaseRig): Promise<ProducedCase> {
  const run = new Run(rig);
  const external: Record<string, unknown> = {};
  const supervisor: Record<string, unknown> = {};
  const opened = await run.open(A);
  run.step('open new', opened.ok && opened.mode === 'new');
  const gate = await run.limitsChecked(opened.group);
  run.step('limits checked', gate.ok);
  if (!gate.ok)
    return finishCase(run, 'cancel-ack', true, external, supervisor, await rig.finish());
  const mark = run.mark;
  const job = run.compute(A, 'awaitCancel');
  run.step(
    'operation began',
    await run.until(() => run.began(job, opened.worker) !== null, STEP_LIMIT_MS)
  );
  const t0 = rig.supervisorNow();
  run.step('cancel sent', rig.supervisor.cancel(A.session, job.request));
  await run.ended(job, P.time.cancelAckMs + STEP_LIMIT_MS);
  const end = rig.events
    .slice(mark)
    .find((e) => e.kind === 'job-ended' && e.cause === job.ended?.cause && e.atMs >= t0);
  // The supervisor clock from the cancel call to the job end: an upper bound of the acknowledgement.
  if (end !== undefined) supervisor.cancelAckMs = ceilMs(end.atMs - t0);
  supervisor.kill = run.retired(opened.worker, mark)?.attribution ?? null;
  if (job.ended !== null) supervisor.endCause = job.ended.cause;
  const alive = await run.groupListed(opened.group);
  if (alive !== null) external.groupAlive = alive;
  const next = await run.ended(run.edit(A));
  if (next !== null) supervisor.nextJobCause = next;
  return finishCase(run, 'cancel-ack', false, external, supervisor, await rig.finish());
}

/** Cancel without an acknowledgement: the group is gone within the window plus the slack. */
export async function produceCancelTimeout(rig: CaseRig): Promise<ProducedCase> {
  const run = new Run(rig);
  const external: Record<string, unknown> = {};
  const supervisor: Record<string, unknown> = {};
  const opened = await run.open(A);
  run.step('open new', opened.ok && opened.mode === 'new');
  const gate = await run.limitsChecked(opened.group);
  run.step('limits checked', gate.ok);
  if (!gate.ok) {
    return finishCase(run, 'cancel-timeout', true, external, supervisor, await rig.finish());
  }
  const mark = run.mark;
  const job = run.compute(A, 'ignoreCancel');
  run.step(
    'operation began',
    await run.until(() => run.began(job, opened.worker) !== null, STEP_LIMIT_MS)
  );
  // Let the payload enter its blocking loop: it cannot acknowledge from there.
  await rig.pause(100);
  const t0 = rig.now();
  run.step('cancel sent', rig.supervisor.cancel(A.session, job.request));
  let goneAt: number | null = null;
  await run.until(
    async () => {
      if ((await run.groupListed(opened.group)) !== false) return false;
      goneAt = rig.now();
      return true;
    },
    P.time.cancelAckMs + CANCEL_KILL_SLACK_MS + GONE_LIMIT_MS
  );
  if (goneAt !== null) external.terminateAfterMs = ceilMs((goneAt as number) - t0);
  external.groupGone = goneAt !== null;
  run.step('blocking branch bounded', IGNORE_CAP_MS > P.time.cancelAckMs + CANCEL_KILL_SLACK_MS);
  await run.ended(job, STEP_LIMIT_MS);
  await run.until(() => run.retired(opened.worker, mark) !== null, STEP_LIMIT_MS);
  supervisor.kill = run.retired(opened.worker, mark)?.attribution ?? null;
  if (job.ended !== null) supervisor.endCause = job.ended.cause;
  supervisor.reservationsReleased = await run.until(() => run.released(), STEP_LIMIT_MS);
  return finishCase(run, 'cancel-timeout', false, external, supervisor, await rig.finish());
}

/** The holdings of the supervisor that a retired worker must give back. */
function held(rig: CaseRig) {
  const c = rig.supervisor.counters();
  return {
    jobs: c.supervisor.jobs,
    activeOperations: c.supervisor.activeOperations,
    transportBytes: c.transport.reservedBytes,
    admissionBytes: c.admission.gauges.reservedBytes,
    residentWorkers: c.residency.residentWorkers,
  };
}

/**
 * The second session completes a small warm edit while the first session's worker crosses its
 * memory limit. The harness clock measures the edit from its submit to its end, and the edit must
 * end before the failed job ends. The failure of A is proven on its own, as in the memory case:
 * - outside: the hierarchical `oom_kill` count of the work group rises, and A's worker group
 *   leaves the outside listing while B's group stays;
 * - supervisor: the sink end of A's job (`failure`), the `job-ended` event of that job
 *   (`endCause`) and the retirement attribution of A's worker (`attribution`), each read from its
 *   own source, and A's job, operation, transport, admission and residency holdings released
 *   back to B's idle baseline after A retired.
 */
export async function produceSecondSession(rig: CaseRig): Promise<ProducedCase> {
  const run = new Run(rig);
  const external: Record<string, unknown> = {};
  const supervisor: Record<string, unknown> = {};
  // B opens first: its idle holdings are the baseline that A's release must return to.
  const b = await run.open(B);
  const onlyB = held(rig);
  const a = await run.open(A);
  run.step('open both', a.ok && b.ok && a.worker !== b.worker);
  const gateA = await run.limitsChecked(a.group);
  const gateB = await run.limitsChecked(b.group);
  run.step('limits checked', gateA.ok && gateB.ok);
  if (!gateA.ok || !gateB.ok) {
    return finishCase(run, 'second-session', true, external, supervisor, await rig.finish());
  }
  run.step('warm edit', (await run.ended(run.edit(B))) === 'completed');
  const oomBefore = (await rig.outside.workGroup()).oomKills;
  const failMark = run.mark;
  const alloc = run.compute(A, 'allocate');
  run.step(
    'failure began',
    await run.until(() => run.began(alloc, a.worker) !== null, STEP_LIMIT_MS)
  );
  const allocOp = run.began(alloc, a.worker);
  const t0 = rig.now();
  const other = run.edit(B);
  const otherCause = await run.ended(other, P.targets.secondSessionEditMs + STEP_LIMIT_MS);
  if (otherCause !== null) supervisor.otherEditCause = otherCause;
  if (other.ended !== null) external.otherEditElapsedMs = ceilMs(other.ended.at - t0);
  await run.ended(alloc, ALLOCATE_LIMIT_MS);
  // The edit ran during the failure: sent after A's operation began, ended before A's job ended.
  run.step(
    'edit during failure',
    alloc.ended !== null && other.ended !== null && other.ended.at <= alloc.ended.at
  );
  if (alloc.ended !== null) supervisor.failure = alloc.ended.cause;

  const goneA = await run.until(
    async () => (await run.groupListed(a.group)) === false,
    GONE_LIMIT_MS
  );
  external.groupGone = goneA;
  run.step('other group kept', (await run.groupListed(b.group)) === true);
  await run.until(() => run.retired(a.worker, failMark) !== null, STEP_LIMIT_MS);
  const oomAfter = (await rig.outside.workGroup()).oomKills;
  if (oomBefore !== null && oomAfter !== null) external.oomKillDelta = oomAfter - oomBefore;
  run.step(
    'outside oom_kill rose',
    typeof external.oomKillDelta === 'number' && external.oomKillDelta >= 1
  );

  const retired = run.retired(a.worker, failMark);
  if (retired !== null) supervisor.attribution = retired.attribution;
  const ended =
    allocOp === null
      ? undefined
      : rig.events.slice(failMark).find((e) => e.kind === 'job-ended' && e.job === allocOp.job);
  if (ended?.kind === 'job-ended') supervisor.endCause = ended.cause;
  // A released: no job or operation, and the transport, admission and residency holdings are
  // back to B's idle baseline, read before A opened.
  supervisor.reservationsReleased =
    retired !== null &&
    (await run.until(() => {
      const now = held(rig);
      return (
        now.jobs === 0 &&
        now.activeOperations === 0 &&
        now.transportBytes === onlyB.transportBytes &&
        now.admissionBytes === onlyB.admissionBytes &&
        now.residentWorkers === onlyB.residentWorkers
      );
    }, STEP_LIMIT_MS));
  run.step(
    'failure causes agree',
    supervisor.failure === 'memory-limit' &&
      supervisor.endCause === 'memory-limit' &&
      supervisor.attribution === 'memory-limit'
  );
  run.step('A released', supervisor.reservationsReleased === true);
  run.step(
    'failure is a listed failure',
    (SECOND_SESSION_FAILURES as readonly string[]).includes(String(supervisor.failure))
  );
  return finishCase(run, 'second-session', false, external, supervisor, await rig.finish());
}

export const PRODUCERS: Readonly<Record<ProducedCaseId, (rig: CaseRig) => Promise<ProducedCase>>> =
  Object.freeze({
    memory: produceMemory,
    cpu: produceCpu,
    'cancel-ack': produceCancelAck,
    'cancel-timeout': produceCancelTimeout,
    'second-session': produceSecondSession,
  });
