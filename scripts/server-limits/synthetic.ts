// Deterministic synthetic scenarios of the failure harness (server-workbook-calculation task
// 1.4; design.md section 6; validation.md, "Size and failure matrix", rows "Process loss" and
// "Retention", and correctness case 9; work check `worker.loss`).
//
// Each scenario runs the real supervisor, admission, residency and transport code over the
// trusted in-process doubles of task 1.3 (`packages/server/src/supervisor/__tests__/fakes.ts`):
// a manual clock, an in-memory byte link and a fake executor. Nothing starts a process, reads
// host state, opens a socket or allocates more than the 64 KiB test store. Payloads are generated.
//
// These results are synthetic. They show that the supervisor takes the right decision for each
// simulated signal. They never show containment: only a controlled live run with outside
// readings can (`evidence.ts`). The orchestrator always reports live acceptance separately.
//
// Each scenario takes a `fault` flag: a trusted negative control that breaks exactly the property
// under test. A check that still passes under its fault is a defect of the harness.
import {
  TINY,
  bytes,
  harness,
  recordingSink,
} from '../../packages/server/src/supervisor/__tests__/fakes';
import type { SupervisorEvent } from '../../packages/server/src/supervisor/telemetry';
import type { CaseId } from './cases';
import { CANCEL_KILL_SLACK_MS, CLEANUP_MIN_CYCLES } from './cases';
import { LIMITS_PROFILE } from './profile';

type Host = ReturnType<typeof harness>;
type Key = { readonly tenant: number; readonly workbook: number; readonly session: number };

export interface Check {
  readonly name: string;
  readonly pass: boolean;
}

export interface SyntheticResult {
  readonly id: CaseId;
  readonly pass: boolean;
  readonly checks: readonly Check[];
}

const keyOf = (n: number): Key => ({ tenant: n, workbook: 10 * n + n, session: 100 * n + n });
const A = keyOf(1);
const B = keyOf(2);
const C = keyOf(3);
const handoff = async () => ({ kind: 'handed-off' }) as const;

/** A compute handler that stalls until its signal aborts, then acknowledges by rejecting. */
function untilAbort({ signal }: { signal: AbortSignal }): Promise<void> {
  return new Promise((_, reject) => {
    if (signal.aborted) reject(new Error('aborted'));
    signal.addEventListener('abort', () => reject(new Error('aborted')), { once: true });
  });
}

/** A switchable compute handler: stalls while `stall` is set, else completes at once. */
function switchable(mode: { stall: 'ack' | 'ignore' | 'none' }) {
  return ({ signal }: { signal: AbortSignal }): Promise<void> => {
    if (mode.stall === 'ack') return untilAbort({ signal });
    if (mode.stall === 'ignore') return new Promise<void>(() => undefined);
    return Promise.resolve();
  };
}

async function openLive(h: Host, key: Key) {
  const opened = h.supervisor.open(key);
  await h.exec.flush();
  const result = await opened;
  await h.exec.flush();
  return result;
}

function calc(h: Host, key: Key, request: number, revision = request) {
  const out = recordingSink();
  const sent = h.supervisor.submit({ kind: 'compute', ...key, request, revision, sink: out.sink });
  return { out, sent };
}

function edit(h: Host, key: Key, request: number, revision = request) {
  const out = recordingSink();
  const sent = h.supervisor.submit({
    kind: 'echo',
    ...key,
    request,
    revision,
    body: bytes(4, request),
    sink: out.sink,
  });
  return { out, sent };
}

function retired(h: Host): Extract<SupervisorEvent, { kind: 'worker-retired' }>[] {
  return h.events.filter(
    (e): e is Extract<SupervisorEvent, { kind: 'worker-retired' }> => e.kind === 'worker-retired'
  );
}

function settled(h: Host): boolean {
  const c = h.supervisor.counters();
  return c.supervisor.jobs === 0 && c.supervisor.activeOperations === 0;
}

function result(id: CaseId, checks: Check[]): SyntheticResult {
  return { id, pass: checks.length > 0 && checks.every((c) => c.pass), checks };
}

const check = (name: string, pass: boolean): Check => ({ name, pass });

/**
 * Memory: the executor reports an outside limit event for A while B keeps working. Control:
 * the worker disappears without the limit event, so no memory cause may appear.
 */
export async function memoryScenario(fault = false): Promise<SyntheticResult> {
  const mode = { stall: 'ack' as 'ack' | 'ignore' | 'none' };
  const h = harness({ compute: switchable(mode) }, { handoff });
  const checks: Check[] = [];
  checks.push(check('open A', (await openLive(h, A)).ok));
  checks.push(check('open B', (await openLive(h, B)).ok));
  const job = calc(h, A, 1, 2);
  await h.advance(100);
  const worker = h.exec.workers[0];
  worker.crash(fault ? 'worker-lost' : 'memory-limit');
  await h.advance(100);
  const ret = retired(h).at(-1);
  checks.push(check('end cause memory-limit', job.out.ended[0]?.cause === 'memory-limit'));
  checks.push(check('outside attribution', ret?.attribution === 'memory-limit'));
  checks.push(check('admission charged memory', ret?.limit === 'memory'));
  checks.push(check('reservations released', settled(h)));
  mode.stall = 'none';
  const other = edit(h, B, 1);
  await h.advance(100);
  checks.push(check('second session served', other.out.ended[0]?.cause === 'completed'));
  const again = await openLive(h, A);
  checks.push(check('recover A', again.ok && again.value.mode === 'recover'));
  const next = calc(h, A, 2, 3);
  await h.advance(100);
  checks.push(check('next job completed', next.out.ended[0]?.cause === 'completed'));
  checks.push(check('peak residents', h.supervisor.counters().supervisor.peakResidents <= 2));
  return result('memory', checks);
}

/**
 * CPU: the outside CPU reading reaches the job budget while the client reads nothing. Control:
 * the reading stops one microsecond short, so no kill may happen.
 */
export async function cpuScenario(fault = false): Promise<SyntheticResult> {
  const mode = { stall: 'ack' as 'ack' | 'ignore' | 'none' };
  const h = harness({ compute: switchable(mode) }, { handoff });
  const checks: Check[] = [];
  checks.push(check('open A', (await openLive(h, A)).ok));
  // The sink never reads: compute replies have no body, and `ended` needs no read.
  const job = calc(h, A, 1, 2);
  await h.advance(100);
  const worker = h.exec.workers[0];
  const budget = worker.begins[0]?.cpuRemainingMicros ?? 0;
  checks.push(check('budget from profile', budget === LIMITS_PROFILE.time.jobCpuMicros));
  worker.burn(fault ? budget - 1 : budget);
  await h.advance(100);
  checks.push(check('end cause cpu-limit', job.out.ended[0]?.cause === 'cpu-limit'));
  checks.push(check('killed once', h.supervisor.counters().supervisor.operationEnds.killed === 1));
  checks.push(check('outside attribution', retired(h).at(-1)?.limit === 'cpu'));
  checks.push(check('reservations released', settled(h)));
  checks.push(
    check(
      'buffered output bounded',
      h.supervisor.counters().transport.peakReservedBytes <= LIMITS_PROFILE.transport.inFlightBytes
    )
  );
  mode.stall = 'none';
  const again = await openLive(h, A);
  checks.push(check('recover A', again.ok));
  const next = calc(h, A, 2, 3);
  await h.advance(100);
  checks.push(check('next job completed', next.out.ended[0]?.cause === 'completed'));
  return result('cpu', checks);
}

/** Cancel with an acknowledgement: the worker stays. Control: the handler ignores its signal. */
export async function cancelAckScenario(fault = false): Promise<SyntheticResult> {
  const mode = { stall: (fault ? 'ignore' : 'ack') as 'ack' | 'ignore' | 'none' };
  const h = harness({ compute: switchable(mode) }, { handoff });
  const checks: Check[] = [];
  checks.push(check('open A', (await openLive(h, A)).ok));
  const job = calc(h, A, 1, 2);
  await h.advance(100);
  checks.push(check('cancel sent', h.supervisor.cancel(A.session, 1)));
  await h.advance(LIMITS_PROFILE.time.cancelAckMs + 150);
  const end = job.out.ended[0];
  checks.push(check('end cause cancelled', end?.cause === 'cancelled'));
  checks.push(check('invalidations retained', end?.invalidationsRetained === true));
  checks.push(check('worker alive', h.exec.workers[0]?.state !== 'ended'));
  checks.push(check('no kill', h.supervisor.counters().supervisor.operationEnds.killed === 0));
  mode.stall = 'none';
  const next = calc(h, A, 2, 3);
  await h.advance(100);
  checks.push(check('next job completed', next.out.ended[0]?.cause === 'completed'));
  return result('cancel-ack', checks);
}

/**
 * Cancel without an acknowledgement: the group dies within the window plus the named slack.
 * The supervisor also terminates on its own transport window, so a slower executor alone cannot
 * break this property. Control: the handler acknowledges, so no group may die.
 */
export async function cancelTimeoutScenario(fault = false): Promise<SyntheticResult> {
  const mode = { stall: (fault ? 'ack' : 'ignore') as 'ack' | 'ignore' | 'none' };
  const h = harness({ compute: switchable(mode) }, { handoff });
  const checks: Check[] = [];
  checks.push(check('open A', (await openLive(h, A)).ok));
  const job = calc(h, A, 1, 2);
  await h.advance(100);
  const cancelAt = h.clock.now();
  checks.push(check('cancel sent', h.supervisor.cancel(A.session, 1)));
  await h.advance(LIMITS_PROFILE.time.cancelAckMs + CANCEL_KILL_SLACK_MS);
  const ret = retired(h).at(-1);
  const after = ret === undefined ? Number.POSITIVE_INFINITY : ret.atMs - cancelAt;
  checks.push(check('group ended', h.exec.workers[0]?.state === 'ended'));
  checks.push(
    check(
      'kill inside window',
      after >= LIMITS_PROFILE.time.cancelAckMs &&
        after <= LIMITS_PROFILE.time.cancelAckMs + CANCEL_KILL_SLACK_MS
    )
  );
  checks.push(check('end cause', ['terminated', 'lost'].includes(job.out.ended[0]?.cause ?? '')));
  checks.push(check('reservations released', settled(h)));
  return result('cancel-timeout', checks);
}

/**
 * Queue: excess edits are refused before their bodies reach the worker, and an expired
 * calculation keeps its invalidations. Control: the link is released early, so nothing expires.
 */
export async function queueScenario(fault = false): Promise<SyntheticResult> {
  const h = harness(
    { compute: untilAbort },
    {
      handoff,
      limits: {
        ...TINY,
        admission: { jobElapsedMs: 500, jobCpuMicros: 5_000, queueExpiryMs: 150 },
        supervisor: { ...TINY.supervisor, maintenanceElapsedMs: 400, maintenanceCpuMicros: 4_000 },
      },
    }
  );
  const checks: Check[] = [];
  checks.push(check('open A', (await openLive(h, A)).ok));
  const worker = h.exec.workers[0];
  // Hold delivery toward the worker so that the first edit cannot finish.
  worker.pair.hold('b', true);
  const edits = [edit(h, A, 1, 1)];
  const later = calc(h, A, 100, 1);
  if (fault) worker.pair.hold('b', false);
  await h.advance(200);
  const expired = later.out.ended[0];
  checks.push(check('expiry cause', expired?.cause === 'expired'));
  checks.push(check('invalidations retained', expired?.invalidationsRetained === true));
  for (let i = 2; i <= LIMITS_PROFILE.queue.editBatchesPerSession + 1; i++)
    edits.push(edit(h, A, i));
  const excess = edits[LIMITS_PROFILE.queue.editBatchesPerSession];
  const refused = excess.sent;
  checks.push(check('excess refused by admission', !refused.ok && refused.reason === 'admission'));
  checks.push(check('edit-batches limit', !refused.ok && refused.admission === 'edit-batches'));
  worker.pair.hold('b', false);
  await h.advance(200);
  const accepted = edits.slice(0, LIMITS_PROFILE.queue.editBatchesPerSession);
  checks.push(
    check(
      'accepted edits drain',
      accepted.every((e) => e.out.ended[0]?.cause === 'completed')
    )
  );
  // Every executor begin belongs to an accepted edit: the refused body never reached the worker.
  const echoBegins = h.events.filter(
    (e) => e.kind === 'operation-began' && e.command === 'echo'
  ).length;
  checks.push(check('refused body not sent', echoBegins === accepted.length));
  checks.push(check('refused sink untouched', excess.out.ended.length === 0));
  return result('queue', checks);
}

/**
 * The second session completes a small warm edit during a failure of the first, within the
 * profile target on the supervisor clock. Control: the second worker stops delivering.
 */
export async function secondSessionScenario(fault = false): Promise<SyntheticResult> {
  const h = harness({ compute: untilAbort }, { handoff });
  const checks: Check[] = [];
  checks.push(check('open A', (await openLive(h, A)).ok));
  checks.push(check('open B', (await openLive(h, B)).ok));
  const warm = edit(h, B, 1);
  await h.advance(50);
  checks.push(check('B warm', warm.out.ended[0]?.cause === 'completed'));
  calc(h, A, 1, 2);
  await h.advance(50);
  if (fault) h.exec.workers[1].pair.hold('b', true);
  h.exec.workers[0].crash('memory-limit');
  const start = h.clock.now();
  const other = edit(h, B, 2);
  let elapsed = Number.POSITIVE_INFINITY;
  for (let t = 0; t <= LIMITS_PROFILE.targets.secondSessionEditMs; t += 50) {
    if (other.out.ended.length > 0) {
      elapsed = h.clock.now() - start;
      break;
    }
    await h.advance(50);
  }
  checks.push(check('B completed', other.out.ended[0]?.cause === 'completed'));
  checks.push(check('B within target', elapsed <= LIMITS_PROFILE.targets.secondSessionEditMs));
  return result('second-session', checks);
}

/**
 * Cleanup: repeated open, edit, cancel and close cycles leave no worker, job, slot, reclaim or
 * reservation. Control: one worker exit leaves its group behind.
 */
export async function cleanupScenario(fault = false): Promise<SyntheticResult> {
  const h = harness({ compute: untilAbort }, { handoff });
  if (fault) h.exec.scripts.push({ cleanup: 'group-remains' });
  h.exec.reapCode = fault ? 'leftovers' : 'clean';
  const checks: Check[] = [];
  let opened = 0;
  let closed = 0;
  let edits = 0;
  let cancels = 0;
  for (let i = 1; i <= CLEANUP_MIN_CYCLES; i++) {
    if ((await openLive(h, A)).ok) opened++;
    const e = edit(h, A, 2 * i - 1, 2 * i - 1);
    const c = calc(h, A, 2 * i, 2 * i);
    await h.exec.flush();
    if (h.supervisor.cancel(A.session, 2 * i)) cancels++;
    await h.exec.flush();
    if (e.out.ended[0]?.cause === 'completed' && c.out.ended[0]?.cause === 'cancelled') edits++;
    const r = await h.supervisor.closeSession(A.session);
    await h.exec.flush();
    if (r.ok) closed++;
  }
  checks.push(check('all cycles opened', opened === CLEANUP_MIN_CYCLES));
  checks.push(check('all cycles served', edits === CLEANUP_MIN_CYCLES));
  checks.push(check('all cycles cancelled', cancels === CLEANUP_MIN_CYCLES));
  checks.push(check('all cycles closed', closed === CLEANUP_MIN_CYCLES));
  const report = await h.supervisor.close();
  const c = h.supervisor.counters();
  checks.push(check('no unverified cleanup', report.unverifiedCleanups === 0));
  checks.push(check('no held slot', report.heldSlots === 0));
  checks.push(check('no resident worker', c.residency.residentWorkers === 0));
  checks.push(check('no unconfirmed reclaim', c.supervisor.unconfirmedReclaims === 0));
  checks.push(check('no job or operation', settled(h)));
  checks.push(check('no transport reservation', c.transport.reservedBytes === 0));
  checks.push(check('reservations paired', c.transport.reservations === c.transport.releases));
  checks.push(
    check(
      'every worker ended',
      h.exec.workers.every((w) => w.state === 'ended')
    )
  );
  return result('cleanup', checks);
}

/**
 * Refusal: a copied proof and a weaker proven profile each refuse activation, and no byte
 * reaches a worker. Control: the weaker profile is replaced by the design profile.
 */
export async function refusalScenario(fault = false): Promise<SyntheticResult> {
  const h = harness({}, { handoff });
  h.exec.scripts.push({ proof: 'copy' });
  h.exec.scripts.push({ proof: fault ? {} : { swapMaxBytes: 1 } });
  const checks: Check[] = [];
  const copied = await openLive(h, A);
  checks.push(
    check('copied proof refused', !copied.ok && copied.residency === 'isolation-unverified')
  );
  const weak = await openLive(h, A);
  checks.push(check('weak proof refused', !weak.ok && weak.residency === 'isolation-unverified'));
  const sent = edit(h, A, 1);
  await h.exec.flush();
  checks.push(check('submit refused', !sent.sent.ok));
  const begins = h.exec.workers.reduce((n, w) => n + w.begins.length, 0);
  checks.push(check('no bytes accepted', begins === 0));
  checks.push(
    check(
      'workers ended',
      h.exec.workers.every((w) => w.state === 'ended')
    )
  );
  return result('refusal', checks);
}

/**
 * Capacity: eviction runs checkpoint, exit, release and replacement in order with at most two
 * residents. Both workers ineligible: a capacity refusal without a third launch. Six sessions
 * fill two active and four idle regions, and a seventh is refused. Control: the checkpoint is
 * larger than an idle region, so no eviction and no ordering can be shown.
 */
export async function capacityScenario(fault = false): Promise<SyntheticResult> {
  const checks: Check[] = [];
  const state = bytes(40, 3);
  const h = harness(
    {
      checkpoint: () => ({ revision: 9, replayBoundary: 9, body: fault ? bytes(2048) : state }),
      restore: async ({ body }) => {
        for (;;) {
          const read = await body.next();
          if (read.kind !== 'page') break;
          read.page.release();
        }
      },
    },
    { handoff }
  );
  checks.push(check('open A', (await openLive(h, A)).ok));
  h.clock.advance(10);
  checks.push(check('open B', (await openLive(h, B)).ok));
  h.clock.advance(10);
  const from = h.events.length;
  const third = await openLive(h, C);
  checks.push(check('third activation by eviction', third.ok));
  const kinds = h.events.slice(from).map((e) => e.kind);
  const exit = kinds.indexOf('worker-retired');
  const ready = kinds.lastIndexOf('worker-ready');
  const counters = h.supervisor.counters();
  checks.push(check('checkpoint durable', counters.supervisor.events.checkpointsDurable >= 1));
  checks.push(check('exit before replacement', exit >= 0 && ready > exit));
  checks.push(check('peak residents', counters.supervisor.peakResidents <= 2));
  checks.push(check('peak worker slots', counters.residency.peakResidentWorkers <= 2));
  // Sessions 4 to 6 fill the idle regions by eviction; the seventh finds no storage.
  for (const n of [4, 5, 6]) {
    h.clock.advance(10);
    checks.push(check(`open session ${n}`, (await openLive(h, keyOf(n))).ok));
  }
  h.clock.advance(10);
  const launches = h.exec.workers.length;
  const seventh = await openLive(h, keyOf(7));
  checks.push(check('seventh refused', !seventh.ok && seventh.reason === 'residency'));
  checks.push(check('no launch for the seventh', h.exec.workers.length === launches));
  const storage = h.supervisor.counters().residency.storage.peakChargedBytes;
  checks.push(check('storage within total', storage <= (TINY.residency?.totalStorageBytes ?? 0)));
  // Both residents become ineligible: no durable checkpoint is possible.
  const blocked = harness(
    { checkpoint: () => ({ revision: 9, replayBoundary: 9, body: bytes(2048) }) },
    { handoff }
  );
  await openLive(blocked, A);
  await openLive(blocked, B);
  const before = blocked.exec.workers.length;
  const refused = await openLive(blocked, C);
  checks.push(check('capacity refusal', !refused.ok && refused.residency === 'capacity'));
  checks.push(check('no third launch', blocked.exec.workers.length === before));
  checks.push(
    check('two residents kept', blocked.supervisor.counters().residency.residentWorkers === 2)
  );
  return result('capacity', checks);
}

export const SCENARIOS: Readonly<Record<CaseId, (fault?: boolean) => Promise<SyntheticResult>>> = {
  memory: memoryScenario,
  cpu: cpuScenario,
  'cancel-ack': cancelAckScenario,
  'cancel-timeout': cancelTimeoutScenario,
  queue: queueScenario,
  'second-session': secondSessionScenario,
  cleanup: cleanupScenario,
  refusal: refusalScenario,
  capacity: capacityScenario,
};

/** Run every scenario once, in catalog order. A scenario that throws fails with no checks. */
export async function runSynthetic(): Promise<SyntheticResult[]> {
  const out: SyntheticResult[] = [];
  for (const [id, run] of Object.entries(SCENARIOS) as [CaseId, () => Promise<SyntheticResult>][]) {
    try {
      out.push(await run());
    } catch {
      out.push({ id, pass: false, checks: [check('scenario ran', false)] });
    }
  }
  return out;
}
