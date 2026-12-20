// The live producer of the failure harness (server-workbook-calculation task 1.4; design.md
// section 6; validation.md, "Checks to add before release", correctness case 9 and the
// "Retention" row; diagnostics.md, "Local cases and expected diagnoses", case 4). Test-side only.
//
// It produces the queue, capacity, refusal and cleanup cases of one evidence part. Each case runs
// the production composition (`createProductionSupervisor`) over its own opened executor, so the
// executor counters, the supervisor counters and the diagnostic summary of a case describe that
// case only. The capsule payload is the trusted synthetic payload of task 1.3: revision 2 waits
// until cancelled, the other revisions used here return at once, and it can checkpoint.
//
// Every value comes from a reading: supervisor sinks, events and counters; executor counters;
// cgroup files read from the supervisor scope, outside every worker group; the byte source of each
// request body; and the pinned files, hashed here. A missing reading stays absent, so the
// evidence check reports a gap. The producer never writes a pass for a value it did not read.
//
// `node-deps.ts` supplies the real host to the study entry of the envelope runner. The tests
// supply the in-memory host of the isolation owner. Nothing here starts a process by itself.
//
// Payload contract: the capsule payload must keep the synthetic behavior of `REVISION`:
// revision 1 and 5 return at once, revision 2 waits until cancelled, and checkpoint and restore
// work. A payload that changes these revisions makes the cases fail; they never pass by default.
import { createHash } from 'node:crypto';
import { type CgroupReader, parseCounter } from '../../packages/server/src/isolation/cgroup';
import type { LinuxExecutorConfig } from '../../packages/server/src/isolation/config';
import type { LinuxExecutor } from '../../packages/server/src/isolation/executor';
import { runNames, sliceRelativePath } from '../../packages/server/src/isolation/naming';
import type { RegionStore } from '../../packages/server/src/residency/region-store';
import {
  type ProductionSupervisorOptions,
  createProductionSupervisor,
} from '../../packages/server/src/supervisor/linux-port';
import type { WorkbookSupervisor } from '../../packages/server/src/supervisor/supervisor';
import type { CommandSink } from '../../packages/server/src/supervisor/supervisor-types';
import type { SupervisorEvent } from '../../packages/server/src/supervisor/telemetry';
import { type BridgeSummary, createDiagnosticBridge } from '../server-diagnostics/bridge';
import { CLEANUP_MIN_CYCLES } from './cases';
import { LIMITS_PROFILE } from './profile';

const KiB = 1024;
const MiB = 1024 * KiB;

/**
 * Scoped, tiny storage: the store file preallocates 4 MiB. Two active, four idle and one save
 * region fit exactly. A lowered queue expiry lets a queued calculation expire within the case.
 * Each value is a trusted lowering of the design profile.
 */
export const PRODUCER_LIMITS = Object.freeze({
  residency: Object.freeze({
    activeStorageBytes: 1 * MiB,
    idleStorageBytes: 256 * KiB,
    saveSlotBytes: 1 * MiB,
    totalStorageBytes: 4 * MiB,
    ioChunkBytes: 64 * KiB,
  }),
  supervisor: Object.freeze({ residentReserveBytes: 16 * MiB, computeBytes: 8 * MiB }),
  admission: Object.freeze({ queueExpiryMs: 200 }),
});

/** Each wait ends within this time, so a hung case fails instead of blocking. */
export const WAIT_MS = 10_000;

/** The payload revisions that the cases use (`scripts/server-isolation/payload-synthetic.ts`). */
export const REVISION = Object.freeze({ edit: 1, stall: 2, quick: 5, pending: 6 });

export type ExecutorLike = ProductionSupervisorOptions['executor'] &
  Pick<LinuxExecutor, 'snapshot' | 'close'>;

export interface OpenedCase {
  readonly executor: ExecutorLike;
  /** The `open` report of the executor: controllers and reap code. */
  readonly controllers: readonly string[];
  readonly reaped: string;
  readonly store: RegionStore;
  /** Close the store and remove its file. True when the file is gone. */
  readonly disposeStore: () => Promise<boolean>;
  /** The worker meter sink of this executor, for the diagnostic bridge. */
  readonly attachMeter: (bridge: ReturnType<typeof createDiagnosticBridge>) => void;
}

export interface ProducerDeps {
  /** The validated configuration of the live namespace. */
  readonly config: LinuxExecutorConfig;
  /** Open one executor and one new store for a case, or a refusal code. */
  readonly openCase: () => Promise<{ ok: true; value: OpenedCase } | { ok: false; reason: string }>;
  /**
   * Open an executor for a namespace without an envelope: the missing isolation control. It must
   * refuse before staging or reaping anything. The producer gives the namespace.
   */
  readonly openUnproven: (
    namespace: string
  ) => Promise<{ refusal: string | null; ready: boolean; launchRequests: number }>;
  /** Reads cgroup files from outside every worker group. */
  readonly cgroup: CgroupReader;
  /** Reads a pinned file without following a link, or null. */
  readonly readPinned: (path: string, maxBytes: number) => Promise<Uint8Array | null>;
  /** Open file descriptors of this process, or null when unavailable. */
  readonly openHandles: () => Promise<number | null>;
  /** The cgroup directory of this process (the supervisor scope), or null. */
  readonly supervisorGroup: () => Promise<string | null>;
  readonly commit: string;
  readonly nodeVersion: string;
  /** Close cycles of the cleanup case. Lower only in unit tests: the check requires 100. */
  readonly cycles?: number;
  /** Smaller storage regions whose layout matches the test store. Unit tests only. */
  readonly residency?: (typeof PRODUCER_LIMITS)['residency'];
}

type Json = Record<string, unknown>;

export interface ProducedCase {
  readonly id: 'queue' | 'capacity' | 'refusal' | 'cleanup';
  readonly outcome: 'pass' | 'fail';
  readonly external: Json;
  readonly supervisor: Json;
  readonly diagnostics: BridgeSummary | null;
}

export interface ProducerResult {
  readonly preflight: Json | null;
  /** Pins read by this process (`readPins`), not copied from the configuration. */
  readonly pins: Json;
  readonly cases: readonly ProducedCase[];
  /** The reap code of each executor close, in case order. */
  readonly reaps: readonly string[];
}

const MAX_PIN_BYTES = 8 * MiB;
const sleep = (ms: number): Promise<void> => new Promise((r) => setTimeout(r, ms));

async function waitFor(pred: () => boolean, ms = WAIT_MS): Promise<boolean> {
  const end = Date.now() + ms;
  while (!pred()) {
    if (Date.now() > end) return false;
    await sleep(5);
  }
  return true;
}

interface Recorded {
  readonly sink: CommandSink;
  ended: { cause: string; invalidationsRetained: boolean } | null;
  readonly intact: boolean;
  readonly calls: number;
}

function sink(sent: Uint8Array | null = null, unexpected?: () => void): Recorded {
  // The transport owns its input. Compare against a copy it never sees.
  const expected = sent === null ? null : Uint8Array.from(sent);
  let replies = 0;
  let ends = 0;
  let matched = false;
  const r: Recorded = {
    ended: null,
    get calls() {
      return replies + ends;
    },
    get intact() {
      return replies === 1 && ends === 1 && matched;
    },
    sink: {
      async reply(reply) {
        if (++replies !== 1 || expected === null || r.ended !== null) {
          unexpected?.();
          reply.body.discard();
          return;
        }
        let i = 0;
        // A nonempty page consumes at least one byte. Allow one further read for the end.
        for (let pages = 0; pages <= expected.length; pages++) {
          const read = await reply.body.next();
          if (read.kind !== 'page') {
            matched = read.kind === 'end' && i === expected.length;
            return;
          }
          const bytes = read.page.bytes;
          const same =
            bytes.length > 0 &&
            bytes.length <= expected.length - i &&
            bytes.every((b, j) => b === expected[i + j]);
          i += bytes.length;
          read.page.release();
          if (!same) break;
        }
        reply.body.discard();
      },
      ended(end) {
        if (++ends > 1) unexpected?.();
        r.ended ??= { cause: end.cause, invalidationsRetained: end.invalidationsRetained };
      },
    },
  };
  return r;
}

/** Synthetic bytes, generated here. */
function pattern(length: number, seed: number): Uint8Array {
  const out = new Uint8Array(length);
  for (let i = 0; i < length; i++) out[i] = (i * 31 + seed) & 0xff;
  return out;
}

/** A body source that counts the bytes the transport pulled from it. */
function meteredBody(bytes: Uint8Array): {
  body: { maxBytes: number; chunks: Iterable<Uint8Array> };
  pulled: () => number;
} {
  let pulled = 0;
  return {
    body: {
      maxBytes: bytes.length,
      chunks: {
        *[Symbol.iterator]() {
          pulled += bytes.length;
          yield bytes;
        },
      },
    },
    pulled: () => pulled,
  };
}

/** Trimmed text of one cgroup file, or null. Raw text: the check compares it with the profile. */
async function raw(cgroup: CgroupReader, file: string): Promise<string | null> {
  const t = await cgroup.text(file);
  return t === null ? null : t.trim();
}

async function groupLimits(cgroup: CgroupReader, dir: string): Promise<Json | null> {
  if (!(await cgroup.exists(dir))) return null;
  const [memoryMax, swapMax, cpuMax, pidsMax] = await Promise.all(
    ['memory.max', 'memory.swap.max', 'cpu.max', 'pids.max'].map((f) => raw(cgroup, `${dir}/${f}`))
  );
  return { memoryMax, swapMax, cpuMax, pidsMax };
}

/** Directories of the run, from the trusted namespace and executor ordinals only. */
export function runDirs(config: Pick<LinuxExecutorConfig, 'namespace' | 'cgroupRoot'>) {
  const names = runNames(config.namespace);
  if (names === null) throw new RangeError('namespace');
  return {
    parent: `${config.cgroupRoot}/${sliceRelativePath(names.parentSlice)}`,
    work: `${config.cgroupRoot}/${sliceRelativePath(names.workSlice)}`,
    worker: (n: number) => `${config.cgroupRoot}/${sliceRelativePath(names.workerSlice(n))}`,
  };
}

/** Worker group directories that exist now, over every ordinal the executor allocated. */
async function liveWorkerGroups(
  cgroup: CgroupReader,
  worker: (n: number) => string,
  launches: number
): Promise<number> {
  let live = 0;
  for (let n = 1; n <= launches; n++) if (await cgroup.exists(worker(n))) live++;
  return live;
}

/**
 * The pins as this process reads them: the SHA-256 of each pinned file, hashed here from its
 * bytes, the image of the configuration, the Node.js version and the commit. A file that cannot
 * be read has no hash. `part.ts` compares these readings with the operator pins.
 */
export async function readPins(deps: ProducerDeps): Promise<Json> {
  const out: Json = { imageId: deps.config.imageId, node: deps.nodeVersion };
  if (/^[0-9a-f]{40}$/.test(deps.commit)) out.commit = deps.commit;
  for (const [name, pin] of [
    ['seccompSha256', deps.config.seccompProfile],
    ['gateBundleSha256', deps.config.gateBundle],
    ['payloadBundleSha256', deps.config.payloadBundle],
  ] as const) {
    const bytes = await deps.readPinned(pin.path, MAX_PIN_BYTES);
    if (bytes !== null) out[name] = createHash('sha256').update(bytes).digest('hex');
  }
  return out;
}

interface CaseRun {
  readonly s: WorkbookSupervisor;
  readonly events: SupervisorEvent[];
  readonly opened: OpenedCase;
  readonly bridge: ReturnType<typeof createDiagnosticBridge>;
}

/** Open an executor and a store, compose the supervisor and attach a fresh diagnostic bridge. */
async function begin(deps: ProducerDeps): Promise<CaseRun | null> {
  const opened = await deps.openCase();
  if (!opened.ok) return null;
  const bridge = createDiagnosticBridge({ maxWorkers: LIMITS_PROFILE.host.maxWorkers });
  opened.value.attachMeter(bridge);
  const events: SupervisorEvent[] = [];
  const created = createProductionSupervisor({
    executor: opened.value.executor,
    store: opened.value.store,
    limits: { ...PRODUCER_LIMITS, residency: deps.residency ?? PRODUCER_LIMITS.residency },
    // No durable state outside the worker: a handoff loses nothing.
    handoff: async () => ({ kind: 'handed-off' }),
    onEvent: (event) => {
      if (events.length < 8192) events.push(event);
      bridge.onEvent(event);
    },
    onResidencyEvent: bridge.onResidencyEvent,
  });
  if (!created.ok) {
    await opened.value.executor.close();
    await opened.value.disposeStore();
    return null;
  }
  return { s: created.value, events, opened: opened.value, bridge };
}

interface Ended {
  readonly close: Awaited<ReturnType<WorkbookSupervisor['close']>>;
  readonly reaped: string;
  readonly storeRemoved: boolean;
  readonly diagnostics: BridgeSummary | null;
  readonly slotsInUse: number;
}

/** Close in order: supervisor, executor, store. Then finish the diagnostics of the case. */
async function end(deps: ProducerDeps, run: CaseRun, reaps: string[]): Promise<Ended> {
  const close = await run.s.close();
  const reaped = await run.opened.executor.close();
  reaps.push(reaped);
  const storeRemoved = await run.opened.disposeStore();
  let diagnostics: BridgeSummary | null = null;
  try {
    diagnostics = run.bridge.finish({
      counters: run.s.counters(),
      records: run.s.records(),
      isolation: run.opened.executor.snapshot(),
      memoryLimitBytes: deps.config.profile.worker.memoryBytes,
    }).summary;
  } catch {
    diagnostics = null;
  }
  return {
    close,
    reaped,
    storeRemoved,
    diagnostics,
    slotsInUse: run.opened.executor.snapshot().slotsInUse,
  };
}

const KEY = (n: number) => ({ tenant: n, workbook: n, session: n });

async function open(s: WorkbookSupervisor, n: number) {
  const r = await s.open(KEY(n));
  return r.ok
    ? { ok: true as const, mode: r.value.mode }
    : { ok: false as const, why: r.residency };
}

function began(events: readonly SupervisorEvent[], from: number, command: string): number {
  return events.slice(from).filter((e) => e.kind === 'operation-began' && e.command === command)
    .length;
}

/** Submit a compute that waits in the worker, and wait for its executor begin. */
async function stall(
  run: CaseRun,
  n: number,
  request: number,
  unexpected?: () => void
): Promise<Recorded | null> {
  const r = sink(null, unexpected);
  const from = run.events.length;
  const sent = run.s.submit({
    kind: 'compute',
    ...KEY(n),
    request,
    revision: REVISION.stall,
    sink: r.sink,
  });
  if (!sent.ok) return null;
  const ok = await waitFor(() => began(run.events, from, 'compute') > 0);
  return ok ? r : null;
}

/**
 * Queue: excess edits are refused before their body is read; a queued calculation behind a busy
 * worker expires and keeps its invalidations; a second calculation of the workbook joins the one
 * pending run or is refused; the worker serves the next edit.
 */
async function queueCase(
  deps: ProducerDeps,
  preflight: { value: Json | null },
  reaps: string[]
): Promise<ProducedCase> {
  const external: Json = {};
  const supervisor: Json = {};
  const run = await begin(deps);
  if (run === null) return failed('queue', 'open');
  let recordDelivery: (() => void) | undefined;
  try {
    const a = await open(run.s, 1);
    supervisor.activation = a.ok ? a.mode : a.why;
    // Preflight from outside while the first worker is resident.
    const dirs = runDirs(deps.config);
    const launches = run.opened.executor.snapshot().launchRequests;
    let worker: Json | null = null;
    for (let n = 1; n <= launches && worker === null; n++) {
      worker = await groupLimits(deps.cgroup, dirs.worker(n));
    }
    preflight.value = {
      parent: await groupLimits(deps.cgroup, dirs.parent),
      work: await groupLimits(deps.cgroup, dirs.work),
      worker,
      controllers: [...run.opened.controllers],
      reaped: run.opened.reaped,
    };
    // One synchronous turn: the batch limit refuses the last one before any byte is read.
    const batches = LIMITS_PROFILE.queue.editBatchesPerSession;
    const from = run.events.length;
    const edits = Array.from({ length: batches + 1 }, (_, i) => {
      const bytes = pattern(32, i + 1);
      const m = meteredBody(bytes);
      const r = sink(bytes);
      const sent = run.s.submit({
        kind: 'echo',
        ...KEY(1),
        request: i + 1,
        revision: REVISION.edit,
        body: m.body,
        sink: r.sink,
      });
      return { r, m, sent };
    });
    const excess = edits[batches];
    supervisor.refusal = excess.sent.ok ? 'none' : excess.sent.reason;
    supervisor.admission = excess.sent.ok ? 'none' : excess.sent.admission;
    const accepted = edits.slice(0, batches);
    await waitFor(() => accepted.every((e) => e.r.ended !== null));
    supervisor.refusedBegins = began(run.events, from, 'echo') - accepted.length;
    // An edit whose upload the client holds keeps the worker busy. Edits outrank calculations,
    // so a calculation queues behind it until its queue expiry. A second calculation of the same
    // workbook joins the pending one or is refused: one pending run per workbook.
    let release: () => void = () => undefined;
    const gate = new Promise<void>((r) => {
      release = r;
    });
    const slowBytes = pattern(32, 50);
    const slow = sink(slowBytes);
    const slowFrom = run.events.length;
    const slowSent = run.s.submit({
      kind: 'echo',
      ...KEY(1),
      request: 100,
      revision: REVISION.edit,
      body: {
        maxBytes: slowBytes.length,
        chunks: {
          async *[Symbol.asyncIterator]() {
            await gate;
            yield slowBytes;
          },
        },
      },
      sink: slow.sink,
    });
    const busy = slowSent.ok && (await waitFor(() => began(run.events, slowFrom, 'echo') > 0));
    const queued = sink();
    const q = run.s.submit({
      kind: 'compute',
      ...KEY(1),
      request: 101,
      revision: REVISION.quick,
      sink: queued.sink,
    });
    const joined = sink();
    const extra = run.s.submit({
      kind: 'compute',
      ...KEY(1),
      request: 102,
      revision: REVISION.quick,
      sink: joined.sink,
    });
    supervisor.pendingOutcome = extra.ok ? extra.outcome : extra.admission;
    if (busy && q.ok) await waitFor(() => queued.ended !== null);
    if (extra.ok) await waitFor(() => joined.ended !== null);
    release();
    if (slowSent.ok) await waitFor(() => slow.ended !== null);
    const next = sink(pattern(8, 9));
    const n = run.s.submit({
      kind: 'echo',
      ...KEY(1),
      request: 103,
      revision: REVISION.edit,
      body: pattern(8, 9),
      sink: next.sink,
    });
    if (n.ok) await waitFor(() => next.ended !== null);
    // Both a reply and an end count as delivery. Freeze the readings only
    // after shutdown, so a later request cannot hide a second callback.
    recordDelivery = () => {
      external.bodyBytesPulled = excess.m.pulled();
      external.echoesIntact = accepted.filter(
        (e) => e.sent.ok && e.r.intact && e.r.ended?.cause === 'completed'
      ).length;
      supervisor.refusedSinkCalls = excess.r.calls;
      supervisor.expiryCause = queued.ended?.cause ?? 'none';
      supervisor.invalidationsRetained = queued.ended?.invalidationsRetained ?? false;
      supervisor.joinedCause = joined.ended?.cause ?? (extra.ok ? 'none' : 'refused');
      supervisor.heldEditCause = slow.ended?.cause ?? 'none';
      external.heldEditIntact = slowSent.ok && slow.intact;
      supervisor.queuedBegins = began(run.events, slowFrom, 'compute');
      supervisor.nextEditCause = next.ended?.cause ?? 'none';
      external.nextEditIntact = n.ok && next.intact;
      supervisor.pendingDelivery =
        q.ok && queued.calls === 1 && joined.calls === (extra.ok ? 1 : 0);
    };
    const peaks = run.s.counters().admission.peaks;
    supervisor.queuedEditsPeak = peaks.queuedEdits;
    supervisor.calculationRequestsPeak = peaks.calculationRequests;
  } catch {
    supervisor.harness = 'threw';
  }
  const ended = await end(deps, run, reaps);
  recordDelivery?.();
  return finish('queue', external, supervisor, ended);
}

/**
 * Capacity: two worker slots; a third activation evicts through a durable checkpoint in order;
 * idle regions fill and a seventh session is refused without a launch; two busy workers refuse
 * a restore for capacity without a launch.
 */
async function capacityCase(deps: ProducerDeps, reaps: string[]): Promise<ProducedCase> {
  const external: Json = {};
  const supervisor: Json = {};
  const run = await begin(deps);
  if (run === null) return failed('capacity', 'open');
  const dirs = runDirs(deps.config);
  let groupsPeak = 0;
  const sample = async () => {
    const launches = run.opened.executor.snapshot().launchRequests;
    groupsPeak = Math.max(groupsPeak, await liveWorkerGroups(deps.cgroup, dirs.worker, launches));
  };
  try {
    const modes: string[] = [];
    for (const n of [1, 2]) {
      const r = await open(run.s, n);
      modes.push(r.ok ? r.mode : r.why);
      await sample();
    }
    // Both slots hold idle workers: the third activation checkpoints and evicts one, then
    // launches. The retirement precedes the new worker's release.
    const from = run.events.length;
    const third = await open(run.s, 3);
    await sample();
    supervisor.thirdMode = third.ok ? third.mode : third.why;
    const kinds = run.events.slice(from).map((e) => e.kind);
    const retired = kinds.indexOf('worker-retired');
    supervisor.evictionOrdered = retired >= 0 && kinds.lastIndexOf('worker-ready') > retired;
    // Both residents become ineligible: each runs a waiting calculation. Idle storage still has
    // room, so the refusal can only come from the worker slots.
    const residents = [2, 3];
    const held = await Promise.all(residents.map((n) => stall(run, n, 200 + n)));
    const beforeBusy = run.opened.executor.snapshot().launchRequests;
    const busy = await open(run.s, 4);
    supervisor.busyRefusal = busy.ok ? 'none' : busy.why;
    supervisor.launchesDuringRefusal = run.opened.executor.snapshot().launchRequests - beforeBusy;
    for (const [i, n] of residents.entries()) {
      run.s.cancel(n, 200 + n);
      const h = held[i];
      if (h !== null) await waitFor(() => h.ended !== null);
    }
    // Sessions 4 to 6 fill the four idle regions by eviction. A seventh finds no storage.
    for (const n of [4, 5, 6]) {
      const r = await open(run.s, n);
      modes.push(r.ok ? r.mode : r.why);
      await sample();
    }
    supervisor.fillModes = modes.every((m) => m === 'new') ? 'new' : 'other';
    const beforeSeventh = run.opened.executor.snapshot().launchRequests;
    const seventh = await open(run.s, 7);
    supervisor.seventhRefusal = seventh.ok ? 'none' : seventh.why;
    supervisor.launchesForSeventh = run.opened.executor.snapshot().launchRequests - beforeSeventh;
    // Closing an idle session releases its region; the first session then restores.
    const closed = await run.s.closeSession(2);
    supervisor.idleClose = closed.ok ? 'closed' : closed.residency;
    const back = await open(run.s, 1);
    supervisor.restoreMode = back.ok ? back.mode : back.why;
    await sample();
    const c = run.s.counters();
    supervisor.peakResidents = c.supervisor.peakResidents;
    supervisor.peakResidentWorkers = c.residency.peakResidentWorkers;
    supervisor.checkpointsDurable = c.supervisor.events.checkpointsDurable;
    external.storageChargedPeakBytes = c.residency.storage.peakChargedBytes;
    external.storageTotalBytes = (deps.residency ?? PRODUCER_LIMITS.residency).totalStorageBytes;
    external.slotsPeak = run.opened.executor.snapshot().slotsPeak;
    external.workerGroupsPeak = groupsPeak;
  } catch {
    supervisor.harness = 'threw';
  }
  const ended = await end(deps, run, reaps);
  return finish('capacity', external, supervisor, ended);
}

/** Missing isolation: a namespace without an envelope refuses before any worker exists. */
async function refusalCase(deps: ProducerDeps): Promise<ProducedCase> {
  const namespace = `${deps.config.namespace}u`;
  const external: Json = {};
  const supervisor: Json = {};
  try {
    const r = await deps.openUnproven(namespace);
    external.executorRefusal = r.refusal ?? 'none';
    supervisor.launchRequests = r.launchRequests;
    supervisor.executorReady = r.ready;
    // Composition refuses an executor that did not open: no supervisor exists to take bytes.
    const composed = createProductionSupervisor({
      executor: { ready: r.ready } as unknown as ExecutorLike,
      store: null as unknown as RegionStore,
    });
    supervisor.compose = composed.ok ? 'composed' : composed.reason;
    const dirs = runDirs({ namespace, cgroupRoot: deps.config.cgroupRoot });
    let groups = 0;
    for (const dir of [dirs.parent, dirs.work, dirs.worker(1)]) {
      if (await deps.cgroup.exists(dir)) groups++;
    }
    external.unprovenGroups = groups;
  } catch {
    supervisor.harness = 'threw';
  }
  return { id: 'refusal', outcome: 'fail', external, supervisor, diagnostics: null };
}

/**
 * Cleanup: open, edit, cancel and close, `cycles` times, then close everything. No worker, slot,
 * reservation, group, handle, store file or supervisor memory growth may remain.
 */
async function cleanupCase(deps: ProducerDeps, reaps: string[]): Promise<ProducedCase> {
  const external: Json = {};
  const supervisor: Json = {};
  const cycles = deps.cycles ?? CLEANUP_MIN_CYCLES;
  const group = await deps.supervisorGroup();
  const memory = async () =>
    group === null ? null : parseCounter((await raw(deps.cgroup, `${group}/memory.current`)) ?? '');
  const handlesBefore = await deps.openHandles();
  const run = await begin(deps);
  if (run === null) return failed('cleanup', 'open');
  let served = 0;
  // Keep the cycle count accurate through shutdown without retaining old bodies or sinks.
  let baseline: number | null = null;
  try {
    for (let i = 1; i <= cycles; i++) {
      const o = await open(run.s, 1);
      let valid = true;
      let counted = false;
      const unexpected = () => {
        if (valid && counted) served--;
        valid = false;
      };
      const e = sink(pattern(16, i), unexpected);
      const sent = run.s.submit({
        kind: 'echo',
        ...KEY(1),
        request: 3 * i,
        revision: REVISION.edit,
        body: pattern(16, i),
        sink: e.sink,
      });
      await waitFor(() => e.ended !== null);
      const held = await stall(run, 1, 3 * i + 1, unexpected);
      const cancelled = held !== null && run.s.cancel(1, 3 * i + 1);
      if (held !== null) await waitFor(() => held.ended !== null);
      const closed = await run.s.closeSession(1);
      if (
        o.ok &&
        sent.ok &&
        valid &&
        e.intact &&
        e.ended?.cause === 'completed' &&
        cancelled &&
        held?.ended?.cause === 'cancelled' &&
        closed.ok
      ) {
        counted = true;
        served++;
      }
      // The warmed baseline: after the first complete cycle.
      if (i === 1) baseline = await memory();
    }
  } catch {
    supervisor.harness = 'threw';
  }
  const ended = await end(deps, run, reaps);
  const c = run.s.counters();
  const launches = run.opened.executor.snapshot().launchRequests;
  const after = await memory();
  const handlesAfter = await deps.openHandles();
  external.cycles = served;
  external.leftoverGroups = await liveWorkerGroups(
    deps.cgroup,
    runDirs(deps.config).worker,
    launches
  );
  external.leftoverFiles = ended.storeRemoved ? 0 : 1;
  if (handlesBefore !== null && handlesAfter !== null) {
    external.leftoverHandles = Math.max(0, handlesAfter - handlesBefore);
  }
  if (baseline !== null && after !== null) {
    external.supervisorMemoryDeltaBytes = Math.max(0, after - baseline);
  }
  external.executorReap = ended.reaped;
  external.slotsInUse = ended.slotsInUse;
  supervisor.residentWorkers = c.residency.residentWorkers;
  supervisor.heldSlots = ended.close.heldSlots;
  supervisor.unverifiedCleanups = ended.close.unverifiedCleanups;
  supervisor.unconfirmedReclaims = c.supervisor.unconfirmedReclaims;
  supervisor.sessionsRetained = ended.close.sessionsRetained;
  supervisor.storageChargedBytes = c.residency.storage.chargedBytes;
  supervisor.activeOperations = c.supervisor.activeOperations;
  supervisor.jobs = c.supervisor.jobs;
  supervisor.inFlightBytes = c.transport.reservedBytes;
  return { id: 'cleanup', outcome: 'fail', external, supervisor, diagnostics: ended.diagnostics };
}

function failed(id: ProducedCase['id'], why: string): ProducedCase {
  return { id, outcome: 'fail', external: {}, supervisor: { harness: why }, diagnostics: null };
}

function finish(
  id: ProducedCase['id'],
  external: Json,
  supervisor: Json,
  ended: Ended
): ProducedCase {
  external.executorReap = ended.reaped;
  external.storeRemoved = ended.storeRemoved;
  return { id, outcome: 'fail', external, supervisor, diagnostics: ended.diagnostics };
}

/**
 * Run the four cases in order. The outcome of each case is set by the evidence check, never by
 * the producer: `buildPart` in `part.ts` applies it.
 */
export async function runLimitsProducer(deps: ProducerDeps): Promise<ProducerResult> {
  const preflight = { value: null as Json | null };
  const pins = await readPins(deps);
  const reaps: string[] = [];
  const cases: ProducedCase[] = [];
  cases.push(await queueCase(deps, preflight, reaps));
  cases.push(await capacityCase(deps, reaps));
  cases.push(await refusalCase(deps));
  cases.push(await cleanupCase(deps, reaps));
  return { preflight: preflight.value, pins, cases, reaps };
}
