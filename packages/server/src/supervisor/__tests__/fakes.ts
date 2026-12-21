/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Trusted synthetic doubles for the supervisor tests. The fake executor runs the real worker
// capsule in process over an in-memory byte link pair, with a manual clock. It starts no process
// and reads no host state. Its watchdog, proofs and attributions copy the agreed resident API, so
// the supervisor runs over real admission, residency and transport code. Payloads are generated.
import type {
  CleanupCode,
  ExitAttribution,
  KillReason,
  OperationStatus,
  RefusalCode,
  Result,
} from '../../isolation/codes';
import { emptyJobRecord } from '../../isolation/counters';
import { type ProvenIsolation, issueProof, revokeProof } from '../../isolation/proof';
import type { ResidentState } from '../../isolation/resident';
import { DESIGN_RESIDENCY_PROFILE } from '../../residency/limits';
import {
  checkRange,
  layoutFor,
  type RegionLayout,
  type RegionStore,
} from '../../residency/region-store';
import { createManualClock, type ManualClock } from '../../transport/clock';
import { createMemoryLinkPair, type MemoryLinkPair } from '../../transport/memory-link';
import { type Capsule, type CapsuleHandlers, startCapsule } from '../capsule';
import type {
  BeginRequest,
  CancelVerdict,
  OperationRecord,
  OperationRefusal,
  OperationScope,
  ReapCode,
  ResidentExecutorPort,
  ResidentOutcome,
  ResidentRecord,
  ResidentWorkerPort,
} from '../executor-port';
import {
  type SupervisorLimits,
  type SupervisorLimitsInput,
  resolveSupervisorLimits,
} from '../limits';
import { type SupervisorOptions, WorkbookSupervisor } from '../supervisor';
import type { SupervisorEvent } from '../telemetry';

const MIB = 1024 * 1024;

/** Tiny limits: 16-byte pages, 4 KiB active regions, 1 KiB idle regions. */
export const TINY: SupervisorLimitsInput = {
  residency: {
    activeStorageBytes: 4096,
    idleStorageBytes: 1024,
    saveSlotBytes: 4096,
    totalStorageBytes: 16384,
    ioChunkBytes: 256,
    idleWorkerTimeoutMs: 60_000,
    idleRetentionMs: 120_000,
  },
  transport: {
    maxPageBytes: 16,
    maxMetadataBytes: 32,
    maxOpenExchanges: 2,
    blockedReceiverMs: 1_000,
    cancelAckMs: 250,
    channels: {
      job: { pageBytes: 16, windowPages: 2, maxBodyBytes: 4_096 },
      edit: { pageBytes: 16, windowPages: 1, maxBodyBytes: 512 },
      diagnostic: { pageBytes: 8, windowPages: 1, maxBodyBytes: 256 },
    },
  },
  supervisor: {
    residentReserveBytes: 4 * MIB,
    echoOverheadBytes: 64 * 1024,
    computeBytes: 2 * MIB,
  },
};

export type ResidencyInput = NonNullable<SupervisorLimitsInput['residency']>;

/**
 * TINY with some residency limits changed and every other limit kept: for example a larger idle
 * region, so a small real workbook input fits its own revision 1 checkpoint. Unless the caller
 * names it, the total storage grows to hold every fixed region (active, idle and the save slot).
 */
export function tinyWith(residency: Partial<ResidencyInput> = {}): SupervisorLimitsInput {
  const merged = { ...TINY.residency, ...residency } as Record<string, number | undefined>;
  if (residency.totalStorageBytes === undefined) {
    const d = DESIGN_RESIDENCY_PROFILE;
    const regions =
      (merged.activeSessions ?? d.activeSessions) * (merged.activeStorageBytes ?? 0) +
      (merged.idleSessions ?? d.idleSessions) * (merged.idleStorageBytes ?? 0) +
      (merged.saveSlotBytes ?? 0);
    merged.totalStorageBytes = Math.max(merged.totalStorageBytes ?? 0, regions);
  }
  return { ...TINY, residency: merged as ResidencyInput };
}

/** The design hard profile, as isolation proves it. */
export const GOOD_PROFILE: Omit<ProvenIsolation, 'kind'> = {
  memoryMaxBytes: 1024 * MIB,
  swapMaxBytes: 0,
  cpuQuotaMicros: 100_000,
  cpuPeriodMicros: 100_000,
  pidsMax: 64,
  separateGroups: true,
  networkDenied: true,
  childCreationDenied: true,
};

/** At most 64 KiB, so a test cannot allocate a large buffer through this double. */
export class MemoryStore implements RegionStore {
  readonly layout: RegionLayout;
  readonly bytes: Uint8Array;
  constructor(layout: RegionLayout) {
    if (layout.totalBytes > 64 * 1024) throw new RangeError('test store too large');
    this.layout = layout;
    this.bytes = new Uint8Array(layout.totalBytes);
  }
  async write(region: number, offset: number, data: Uint8Array): Promise<void> {
    const r = checkRange(this.layout, region, offset, data.byteLength);
    this.bytes.set(data, r.start + offset);
  }
  async read(region: number, offset: number, into: Uint8Array): Promise<void> {
    const r = checkRange(this.layout, region, offset, into.byteLength);
    into.set(this.bytes.subarray(r.start + offset, r.start + offset + into.byteLength));
  }
  async zero(region: number, length: number): Promise<void> {
    const r = checkRange(this.layout, region, 0, length);
    this.bytes.fill(0, r.start, r.start + length);
  }
  async sync(): Promise<void> {}
}

export interface WorkerScript {
  /** A proof to return instead of a live one: a structural copy or a weaker profile. */
  proof?: 'copy' | Partial<Omit<ProvenIsolation, 'kind'>>;
  /** Fail the release barrier. */
  refuseReady?: boolean;
  /** The cleanup code of every exit. */
  cleanup?: CleanupCode;
  /** The outside memory reading. `null`: no reading yet. */
  sampledMemoryBytes?: number | null;
  /** Readings fail: the executor keeps the last value and its reading count stays. */
  samplesFail?: boolean;
  /**
   * The final readings of each completed operation, as a late watchdog tick would leave them:
   * `cpuMicros` (`null`: unavailable) and `elapsedMs`. Absent: the readings of the fake clock.
   */
  finalReading?: { readonly cpuMicros?: number | null; readonly elapsedMs?: number };
}

interface ActiveOp {
  readonly job: number;
  readonly attempt: number;
  readonly abort: AbortController;
  readonly startedAtMs: number;
  readonly cpuBudget: number;
  readonly elapsedBudget: number;
  cpuMicros: number;
  cancelAt: number | null;
  settle(status: OperationStatus, kill: KillReason | null, result: number | null): void;
}

/**
 * A resident worker double with the real record shapes. Its proof comes from the isolation
 * owner's own issuer and is revoked at the end, so the supervisor checks it with the real
 * `isExecutorProof`.
 */
export class FakeWorker implements ResidentWorkerPort {
  readonly pair: MemoryLinkPair;
  readonly ready: Promise<Result<ProvenIsolation, RefusalCode>>;
  readonly outcome: Promise<ResidentOutcome>;
  readonly capsule: Capsule;
  state: ResidentState = 'launching';
  pressure: ResidentRecord['pressure'] = 'none';
  heapBytes: number | null = null;
  pidsEvents: number | null = 0;
  groupCpuMicros = 0;
  attribution: ExitAttribution | null = null;
  begins: BeginRequest[] = [];
  #active: ActiveOp | null = null;
  #proof: ProvenIsolation | null = null;
  #linkTaken = false;
  #resolveOutcome!: (outcome: ResidentOutcome) => void;
  #cleanup: CleanupCode = 'pending';
  readonly #exec: FakeExecutor;
  readonly #script: WorkerScript;

  /** The release time. The record age counts from it, as in the real record. */
  readonly #releasedAtMs: number;
  /** Successful readings, at most one per clock time, as the executor samples on its tick. */
  #samples = 0;
  #sampledAtMs = Number.NEGATIVE_INFINITY;
  /** The value of the last reading: a record reports it until the next reading, as an executor. */
  #latched: number | null = null;
  constructor(exec: FakeExecutor, script: WorkerScript, handlers: CapsuleHandlers) {
    this.#exec = exec;
    this.#releasedAtMs = exec.clock.now();
    this.#script = script;
    this.pair = createMemoryLinkPair();
    this.outcome = new Promise((r) => {
      this.#resolveOutcome = r;
    });
    const capsule = startCapsule({
      link: this.pair.b,
      limits: exec.limits.transport,
      clock: exec.clock,
      handlers,
    });
    if (!capsule.ok) throw new Error('capsule');
    this.capsule = capsule.value;
    this.ready = Promise.resolve().then(() => {
      if (script.refuseReady === true) {
        this.end('closed', 'verified');
        return { ok: false, reason: 'effective-limits-mismatch' } as const;
      }
      this.state = 'idle';
      if (script.proof === 'copy') {
        return { ok: true, value: { kind: 'proven', ...GOOD_PROFILE } as ProvenIsolation } as const;
      }
      const readings = { ...GOOD_PROFILE, ...(script.proof ?? {}) };
      // A weaker profile is a live proof of weaker readings: only the admission check refuses it.
      this.#proof = issueProof(readings);
      return { ok: true, value: this.#proof } as const;
    });
  }

  transportLink() {
    if (this.#linkTaken || this.state === 'launching') return null;
    this.#linkTaken = true;
    return this.pair.a;
  }

  async begin(req: BeginRequest): Promise<Result<OperationScope, OperationRefusal>> {
    if (this.state === 'ended' || this.state === 'stopping') return { ok: false, reason: 'ended' };
    if (this.state !== 'idle') return { ok: false, reason: 'not-idle' };
    if (!Number.isSafeInteger(req.job) || req.job <= 0) return { ok: false, reason: 'job-invalid' };
    this.begins.push(req);
    this.state = 'busy';
    const abort = new AbortController();
    const clock = this.#exec.clock;
    let resolveSettled!: (record: OperationRecord) => void;
    const settled = new Promise<OperationRecord>((r) => {
      resolveSettled = r;
    });
    const active: ActiveOp = {
      job: req.job,
      attempt: req.attempt,
      abort,
      startedAtMs: clock.now(),
      cpuBudget: Math.min(req.cpuRemainingMicros ?? Infinity, this.#exec.jobCpuMicros),
      elapsedBudget: req.elapsedRemainingMs ?? 60_000,
      cpuMicros: 0,
      cancelAt: null,
      settle: (status, kill, result) => {
        if (this.#active !== active) return;
        this.#active = null;
        if (this.state === 'busy') this.state = 'idle';
        resolveSettled({
          job: req.job,
          attempt: req.attempt,
          status,
          kill,
          phase: 'working',
          cpuMicros:
            this.#script.finalReading?.cpuMicros === undefined
              ? active.cpuMicros
              : this.#script.finalReading.cpuMicros,
          jobCpuMicros: active.cpuMicros,
          cpuBudgetMicros: active.cpuBudget,
          elapsedBudgetMs: active.elapsedBudget,
          elapsedMs: this.#script.finalReading?.elapsedMs ?? clock.now() - active.startedAtMs,
          cancelAckMs: active.cancelAt === null ? null : clock.now() - active.cancelAt,
          result,
          memoryPeakSampledBytes: this.#sampled(),
          heapReportedBytes: this.heapBytes,
        });
      },
    };
    this.#active = active;
    this.capsule.operation({ job: req.job, attempt: req.attempt, signal: abort.signal }).then(
      (code: number) => active.settle('completed', null, code),
      () => active.settle(abort.signal.aborted ? 'cancelled' : 'failed', null, null)
    );
    const scope: OperationScope = {
      job: req.job,
      attempt: req.attempt,
      settled,
      cancel: () => {
        if (this.#active !== active || active.cancelAt !== null) return false;
        active.cancelAt = clock.now();
        abort.abort();
        // The acknowledgement is due within the cancel time, or the whole group dies. A late
        // timer (`watchdogLateMs`) fires after that deadline, as a loaded host can.
        clock.schedule(this.#exec.cancelAckMs + this.#exec.watchdogLateMs, () => {
          if (this.#active === active) this.kill('cancel-timeout');
        });
        return true;
      },
    };
    return { ok: true, value: scope };
  }

  /** Charges CPU to the running operation, as the outside reading would. A breach kills. */
  burn(micros: number): void {
    this.groupCpuMicros += micros;
    const active = this.#active;
    if (active === null) return;
    active.cpuMicros += micros;
    if (active.cpuMicros >= active.cpuBudget) this.kill('cpu-budget');
  }

  /** The executor kills the group for its own decision. */
  kill(reason: 'cpu-budget' | 'cancel-timeout' | 'elapsed-budget'): void {
    this.#active?.settle('budget-exceeded', reason, null);
    this.end(reason, this.#script.cleanup ?? 'verified');
  }

  /** The worker disappears without a last record. Attribution only from outside evidence. */
  crash(attribution: 'worker-lost' | 'memory-limit' = 'worker-lost'): void {
    this.#active?.settle(attribution, null, null);
    this.end(attribution, this.#script.cleanup ?? 'verified');
  }

  end(attribution: ExitAttribution, cleanup: CleanupCode): void {
    if (this.state === 'ended') return;
    this.state = 'ended';
    this.attribution = attribution;
    this.#cleanup = cleanup;
    revokeProof(this.#proof);
    this.pair.sever();
    this.#resolveOutcome(
      Object.freeze({
        kind: this.#script.refuseReady === true ? ('refused' as const) : ('exited' as const),
        cleanup,
        record: this.record,
        worker: emptyJobRecord(0, 0),
      })
    );
  }

  /** The agreed resident rule: only a pending cancellation past its own deadline kills. */
  enforceCancel(): CancelVerdict {
    this.#exec.enforced++;
    if (this.state === 'ended' || this.state === 'stopping') return 'stopping';
    const active = this.#active;
    if (active === null || active.cancelAt === null) return 'none';
    if (this.#exec.clock.now() < active.cancelAt + this.#exec.cancelAckMs) return 'pending';
    this.kill('cancel-timeout');
    return 'stopping';
  }

  async close(): Promise<ResidentOutcome> {
    this.#exec.closes++;
    if (this.#active !== null) this.#active.settle('interrupted', 'closed', null);
    this.end('closed', this.#script.cleanup ?? 'verified');
    return this.outcome;
  }

  #sampled(): number | null {
    return 'sampledMemoryBytes' in this.#script
      ? (this.#script.sampledMemoryBytes ?? null)
      : 8 * MIB;
  }

  get record(): ResidentRecord {
    const sampled = this.#sampled();
    const now = this.#exec.clock.now();
    if (sampled !== null && !this.#script.samplesFail && now > this.#sampledAtMs) {
      this.#samples++;
      this.#sampledAtMs = now;
      this.#latched = sampled;
    }
    const op = this.#active;
    return Object.freeze({
      worker: 1,
      state: this.state,
      operation: op === null ? null : { job: op.job, attempt: op.attempt },
      operationPhase: op === null ? ('none' as const) : ('working' as const),
      operationCpuMicros: op === null ? null : op.cpuMicros,
      residentCpuMicros: this.groupCpuMicros,
      lifetimeMs: Math.max(0, this.#exec.clock.now() - this.#releasedAtMs),
      idleMs: null,
      sampledMemoryBytes: this.#samples === 0 ? sampled : this.#latched,
      memorySampleOrdinal: this.#samples,
      workerMemoryPeakBytes: sampled,
      heapReportedBytes: this.heapBytes,
      pidsMaxEvents: this.pidsEvents,
      pressure: this.pressure,
      recycle: this.pressure === 'none' ? null : ('resident-cpu' as const),
      operations: this.begins.length,
      statuses: Object.freeze({
        completed: 0,
        failed: 0,
        cancelled: 0,
        'budget-exceeded': 0,
        interrupted: 0,
        'memory-limit': 0,
        'worker-lost': 0,
      }),
      last: null,
      attribution: this.attribution,
      refusal: null,
      cleanup: this.#cleanup,
    });
  }
}

export class FakeExecutor implements ResidentExecutorPort {
  readonly clock: ManualClock;
  readonly limits: SupervisorLimits;
  readonly workers: FakeWorker[] = [];
  readonly forgotten: number[] = [];
  readonly scripts: WorkerScript[] = [];
  /** One set for every worker, or a factory: a fresh closure per worker, as in a process. */
  handlers: CapsuleHandlers | (() => CapsuleHandlers);
  reapCode: ReapCode = 'clean';
  reaps = 0;
  closes = 0;
  enforced = 0;
  cancelAckMs = 250;
  watchdogLateMs = 0;
  jobCpuMicros = 30_000_000;

  constructor(
    clock: ManualClock,
    handlers: CapsuleHandlers | (() => CapsuleHandlers),
    input: SupervisorLimitsInput = TINY
  ) {
    this.clock = clock;
    this.handlers = handlers;
    const r = resolveSupervisorLimits(input);
    if (!r.ok) throw new Error(r.reason);
    this.limits = r.value;
  }

  startResident(spec: { readonly mode: number }): Result<ResidentWorkerPort, RefusalCode> {
    if (spec.mode !== 0) return { ok: false, reason: 'job-invalid' };
    const live = this.workers.filter((w) => w.state !== 'ended').length;
    if (live >= 2) return { ok: false, reason: 'worker-slots-full' };
    const handlers = typeof this.handlers === 'function' ? this.handlers() : this.handlers;
    const worker = new FakeWorker(this, this.scripts.shift() ?? {}, handlers);
    this.workers.push(worker);
    return { ok: true, value: worker };
  }

  forgetJob(job: number): boolean {
    this.forgotten.push(job);
    return true;
  }

  async reap(): Promise<ReapCode> {
    this.reaps++;
    return this.reapCode;
  }

  /** Delivers queued link bytes in every pair until nothing moves. */
  async flush(rounds = 400): Promise<void> {
    let quiet = 0;
    for (let i = 0; i < rounds && quiet < 4; i++) {
      let moved = 0;
      for (const worker of this.workers) moved += worker.pair.deliver();
      await new Promise<void>((r) => setImmediate(r));
      quiet = moved === 0 ? quiet + 1 : 0;
    }
  }
}

export interface Harness {
  readonly clock: ManualClock;
  readonly exec: FakeExecutor;
  readonly store: MemoryStore;
  readonly supervisor: WorkbookSupervisor;
  readonly events: SupervisorEvent[];
  /** Advances the clock in tick steps and delivers bytes after each step. */
  advance(ms: number): Promise<void>;
}

/**
 * The in-process supervisor. `residency` changes TINY residency limits for the executor, the
 * store layout and the supervisor together, so all three agree.
 */
export function harness(
  handlers: CapsuleHandlers | (() => CapsuleHandlers) = {},
  extra: Partial<SupervisorOptions> = {},
  residency: Partial<ResidencyInput> = {}
): Harness {
  const limits = tinyWith(residency);
  const clock = createManualClock(1_000);
  const exec = new FakeExecutor(clock, handlers, limits);
  const store = new MemoryStore(layoutFor(exec.limits.residency));
  const events: SupervisorEvent[] = [];
  const created = WorkbookSupervisor.create({
    executor: exec,
    store,
    clock,
    limits,
    onEvent: (event) => events.push(event),
    ...extra,
  });
  if (!created.ok) throw new Error(created.reason);
  return {
    clock,
    exec,
    store,
    supervisor: created.value,
    events,
    async advance(ms) {
      for (let left = ms; left > 0; left -= 50) {
        clock.advance(Math.min(50, left));
        await exec.flush();
      }
    },
  };
}

/** A sink that records the end and copies reply pages. */
export function recordingSink(): {
  sink: import('../supervisor').CommandSink;
  ended: {
    cause: string;
    cancelReason?: string;
    invalidationsRetained: boolean;
    shutdown: boolean;
  }[];
  reply: { status: string; reason: string; bytes: number[] } | null;
} {
  const out: {
    sink: import('../supervisor').CommandSink;
    ended: {
      cause: string;
      cancelReason?: string;
      invalidationsRetained: boolean;
      shutdown: boolean;
    }[];
    reply: { status: string; reason: string; bytes: number[] } | null;
  } = {
    ended: [],
    reply: null,
    sink: {
      async reply(reply) {
        const bytes: number[] = [];
        out.reply = { status: reply.status, reason: reply.reason, bytes };
        for (;;) {
          const read = await reply.body.next();
          if (read.kind !== 'page') return;
          bytes.push(...read.page.bytes);
          read.page.release();
        }
      },
      ended(end) {
        out.ended.push({ ...end });
      },
    },
  };
  return out;
}

/** Deterministic synthetic bytes. */
export function bytes(length: number, seed = 1): Uint8Array {
  const out = new Uint8Array(length);
  for (let i = 0; i < length; i++) out[i] = (i * 31 + seed) & 0xff;
  return out;
}
