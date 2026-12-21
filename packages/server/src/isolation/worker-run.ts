/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The lifecycle of one disposable worker (server-workbook-calculation, design section 6, task 1.3).
 *
 * 1. Launch: a worker slice with exact limits, one created container, a check of the created
 *    container, then start with attached input and output.
 * 2. Release barrier: the worker announces `R1`. The supervisor then reads the worker group, its
 *    slice, the work slice and the run parent from outside and compares each limit exactly. It
 *    checks that the worker process is in the worker group, that the supervisor is not, and sets
 *    `memory.oom.group`. Only then does it send the release. The worker accepts no other input.
 * 3. Run: bounded control messages, counted and discarded error output, and an independent
 *    watchdog for CPU, elapsed time, cancellation acknowledgement and lost readings.
 * 4. Exit: readings of the worker slice after exit, attribution from supervisor evidence only,
 *    and verified cleanup. The slot is released only after cleanup is verified.
 */
import {
  type ExitAttribution,
  type KillReason,
  type RefusalCode,
  type RunState,
  type ShutdownReason,
  type WorkerPhase,
} from './codes';
import {
  type CgroupReader,
  type GroupUsage,
  type MemoryFaults,
  isWithin,
  limitsMatch,
} from './cgroup';
import type { LinuxExecutorConfig } from './config';
import type { ByteLink } from './byte-link';
import { type ContainerPlan, type InspectCheck, checkCreatedContainer } from './container-plan';
import {
  MAX_CONTROL_OUTPUT,
  DONE_CANCELLED,
  DONE_OK,
  LineDecoder,
  PHASE_LOADED,
  type WorkerMessage,
  formatSupervisorMessage,
  parseWorkerLine,
} from './control';
import { type JobRecord, type IsolationCounters, emptyJobRecord } from './counters';
import {
  type AttachedWorker,
  type HostRunner,
  parseCreatedId,
  parseIdList,
  parseInspect,
} from './host';
import { MuxDecoder, muxControl } from './mux';
import { NAMESPACE_LABEL, type RunNames, WORKER_LABEL, containerScopeName } from './naming';
import { type Clock, type Scheduler, SAMPLE_INTERVAL_MS, WatchdogPolicy } from './watchdog';
import { SupervisorLink } from './worker-link';
import { type ProvenIsolation, issueProof, revokeProof } from './proof';
import { MAX_METER_BYTES } from './gate-meter';
import { MeterReceiver, type WorkerMeterSink } from './meter-receiver';

/** The test-only meter switch: see `gate.ts`. A normal build folds each guard to `false`. */
declare const __XLSX_TEST_METER__: boolean | undefined;
/** The first byte of a meter line, `W`. */
const METER_LEAD = 0x57;

const CGROUP_MOUNT = '/sys/fs/cgroup';
const POLL_MS = 25;
/** Most containers of one namespace that a cleanup inspects. More means another owner: refuse. */
const MAX_LISTED = 16;

export interface RunContext {
  readonly config: LinuxExecutorConfig;
  readonly names: RunNames;
  readonly host: HostRunner;
  readonly cgroup: CgroupReader;
  readonly clock: Clock;
  readonly scheduler: Scheduler;
  readonly counters: IsolationCounters;
  /** Parsed pinned system call profile, compared with the created container. */
  readonly seccompProfile: unknown;
  readonly bundleDir: string;
  readonly seccompPath: string;
  /** Group directories of the envelope. */
  readonly parentDir: string;
  readonly workDir: string;
  /** Group of the supervisor, relative to the cgroup mount. */
  readonly supervisorGroup: string;
  /** Test builds only: the worker meter sink. `null` refuses meter lines as violations. */
  readonly workerMeter: WorkerMeterSink | null;
}

export interface WorkerJob {
  readonly job: number;
  readonly attempt: number;
  /** Payload mode, 0 to 15. It selects a branch of the trusted payload. */
  readonly mode: number;
}

export type WorkerOutcome =
  | { readonly kind: 'refused'; readonly reason: RefusalCode; readonly record: JobRecord }
  | {
      readonly kind: 'exited';
      readonly attribution: ExitAttribution;
      readonly result: number | null;
      readonly record: JobRecord;
    };

/**
 * The enforcement readings of one watchdog tick: the CPU counter and the time. Diagnostic
 * readings (memory and `pids.events`) never delay a tick: they arrive through their own hooks.
 */
export interface TickReadings {
  readonly cpuMicros: number | null;
  readonly now: number;
}

/**
 * Longest wait for the CPU reading of one tick, in milliseconds. A slower reading is a missed
 * reading for that tick, and the tick still decides time, cancellation and ceilings.
 */
export const CPU_READ_TIMEOUT_MS = 20;

/**
 * Outside readings at an operation boundary: just before an operation begins and just after it
 * ends. Each value is `null` on its own when its file is unreadable.
 */
export interface BoundaryReading {
  readonly cpuMicros: number | null;
  /** `memory.peak` of the worker group: its exact high-water since creation, at this read. */
  readonly memoryPeakBytes: number | null;
  /** The cumulative `memory.stat` fault counters of the worker group. */
  readonly faults: MemoryFaults | null;
}

/** What a resident hook asks the run to do after a tick. */
export type TickAction =
  { readonly kill: KillReason } | { readonly shutdown: ShutdownReason } | null;

/**
 * The resident extension of a run. The run keeps launch, release, readings, kills, attribution
 * and cleanup; the hooks keep operations. A hook never touches the host.
 */
export interface ResidentHooks {
  /** A resident control message. Returns false for a protocol violation. */
  message(m: WorkerMessage): boolean;
  tick(r: TickReadings): TickAction;
  /**
   * A `memory.current` reading starts now. The hook returns a token that ties the reading to the
   * operation that is current at this moment, or to none.
   */
  memoryStart(): number;
  /**
   * The reading of `memoryStart` arrived, apart from the other readings of the tick, so a slow
   * reading of another file never moves it into a later operation. Called once for each start.
   */
  memoryEnd(token: number, current: number | null, peak: number | null): void;
  /**
   * A tick took no memory reading, because the previous one has not arrived: a missed reading
   * for the operation that is current now.
   */
  memoryMissed(): void;
  /** A `pids.events` `max` count arrived, or `null` when unreadable. An observation only. */
  pidsEnd(count: number | null): void;
  /** The worker ended or was refused. `usage` holds the group readings after exit, or `null`. */
  ended(
    attribution: ExitAttribution | null,
    refusal: RefusalCode | null,
    usage: GroupUsage | null
  ): void;
}

class Refusal {
  constructor(readonly reason: RefusalCode) {}
}

/** One worker. The executor creates it, calls `launch`, and keeps it until `outcome` settles. */
export class WorkerRun {
  readonly #ctx: RunContext;
  readonly #job: WorkerJob;
  readonly #worker: number;
  readonly #onSettled: (run: WorkerRun) => void;
  #record: JobRecord;
  #containerId: string | null = null;
  #scopeDir: string | null = null;
  #attached: AttachedWorker | null = null;
  #decoder = new LineDecoder<WorkerMessage>(parseWorkerLine);
  /** The record decoder of the worker output after release. */
  #mux: MuxDecoder | null = null;
  #link: SupervisorLink | null = null;
  #policy: WatchdogPolicy | null = null;
  #sampler: { cancel(): void } | null = null;
  #cancelTimer: { cancel(): void } | null = null;
  #launchTimer: { cancel(): void } | null = null;
  #startedAt: number;
  #releasedAt: number | null = null;
  #cancelAt: number | null = null;
  #done: { status: number; value: number } | null = null;
  #clientExited = false;
  #readyWaiter: ((ok: boolean) => void) | null = null;
  #ready = false;
  #exitWaiters: (() => void)[] = [];
  #ending = false;
  #stopTimer: { cancel(): void } | null = null;
  /** A launch stop requested from outside the launch path: a timer, a violation or a close. */
  #abort: { reason: RefusalCode; kill: KillReason } | null = null;
  #checkFailures: readonly InspectCheck[] = [];
  readonly #hooks: ResidentHooks | null;
  #readings: {
    memoryMaxBytes: number;
    cpuQuotaMicros: number;
    cpuPeriodMicros: number;
    pidsMax: number;
  } | null = null;
  #proof: ProvenIsolation | null = null;
  #shutdownReason: ShutdownReason | null = null;
  /** Test builds with a meter sink only. */
  readonly #meter: MeterReceiver | null;
  #sampling = false;
  /** The CPU reading that a tick started and that has not arrived. Never started twice. */
  #cpuRead: Promise<number | null> | null = null;
  /** A diagnostic reading is in flight. A stuck one is skipped, never repeated or awaited. */
  #memoryReading = false;
  #pidsReading = false;
  #resolve!: (o: WorkerOutcome) => void;
  readonly outcome: Promise<WorkerOutcome>;

  constructor(
    ctx: RunContext,
    job: WorkerJob,
    worker: number,
    onSettled: (run: WorkerRun) => void,
    hooks: ResidentHooks | null = null
  ) {
    this.#hooks = hooks;
    this.#ctx = ctx;
    this.#meter =
      typeof __XLSX_TEST_METER__ !== 'undefined' &&
      __XLSX_TEST_METER__ === true &&
      ctx.workerMeter !== null
        ? new MeterReceiver(worker, ctx.workerMeter)
        : null;
    this.#job = job;
    this.#worker = worker;
    this.#onSettled = onSettled;
    this.#startedAt = ctx.clock.now();
    this.#record = { ...emptyJobRecord(job.job, job.attempt), worker };
    this.outcome = new Promise((resolve) => {
      this.#resolve = resolve;
    });
  }

  get record(): JobRecord {
    return { ...this.#record };
  }
  get state(): RunState {
    return this.#record.state;
  }
  /** Fixed codes of the failed container checks of a `launch-config-mismatch` refusal. */
  get checkFailures(): readonly InspectCheck[] {
    return this.#checkFailures;
  }

  #set(patch: Partial<JobRecord>): void {
    this.#record = { ...this.#record, ...patch };
  }

  #phase(phase: WorkerPhase): void {
    this.#set({ phase });
  }

  get #sliceUnit(): string {
    return this.#ctx.names.workerSlice(this.#worker);
  }
  get #sliceDir(): string {
    return `${this.#ctx.workDir}/${this.#sliceUnit}`;
  }

  /** Run the launch and the release barrier. Resolves when the worker is released or refused. */
  async launch(): Promise<void> {
    const ctx = this.#ctx;
    const limits = ctx.config.profile.worker;
    this.#launchTimer = ctx.scheduler.after(ctx.config.profile.budgets.launchMs, () =>
      this.#abortLaunch('launch-timeout', 'launch-timeout')
    );
    try {
      // A close can come while the launch waits for a reap: then nothing is created.
      this.#guard();
      const slice = await ctx.host.run({
        kind: 'start-slice',
        unit: this.#sliceUnit,
        limits: {
          memoryBytes: limits.memoryBytes,
          cpuQuotaMicros: limits.cpuQuotaMicros,
          tasks: limits.pids,
        },
      });
      this.#guard();
      if (!slice.ok) throw new Refusal('slice-failed');
      if (!(await this.#poll(() => ctx.cgroup.exists(this.#sliceDir))))
        throw new Refusal('slice-failed');
      const exact = {
        memoryBytes: limits.memoryBytes,
        swapBytes: 0,
        cpuQuotaMicros: limits.cpuQuotaMicros,
        pids: limits.pids,
      };
      // The service manager creates the group before its start job applies every limit. Wait,
      // within the bound, until each limit reads back exactly. Never proceed on a partial match.
      const applied = await this.#poll(async () =>
        limitsMatch(await ctx.cgroup.limits(this.#sliceDir), exact)
      );
      if (!applied) throw new Refusal('effective-limits-mismatch');
      this.#guard();

      const plan: ContainerPlan = {
        name: ctx.names.container(this.#worker),
        namespace: ctx.names.namespace,
        worker: this.#worker,
        imageId: ctx.config.imageId,
        workerSlice: this.#sliceUnit,
        bundleDir: ctx.bundleDir,
        seccompPath: ctx.seccompPath,
        limits,
      };
      const created = await ctx.host.run({ kind: 'create', plan });
      const id = created.ok ? parseCreatedId(created.stdout) : null;
      // A create can fail after the runtime registered the name. Cleanup removes it by name.
      if (id === null) throw new Refusal('create-failed');
      this.#containerId = id;
      this.#guard();
      const inspected = await ctx.host.run({ kind: 'inspect', containerId: id });
      const description = inspected.ok ? parseInspect(inspected.stdout) : null;
      this.#checkFailures =
        description === null
          ? ['shape']
          : checkCreatedContainer(description, plan, ctx.seccompProfile);
      if (this.#checkFailures.length > 0) throw new Refusal('launch-config-mismatch');
      this.#guard();

      const attached = ctx.host.attach(id);
      if (attached === null) throw new Refusal('attach-failed');
      this.#attached = attached;
      attached.onStdout((chunk) => this.#onStdout(chunk));
      attached.onStderr((chunk) => {
        this.#set({
          stderrBytes: Math.min(Number.MAX_SAFE_INTEGER, this.#record.stderrBytes + chunk.length),
        });
        ctx.counters.addBytes('stderr', chunk.length);
      });
      attached.onExit(() => this.#onClientExit());
      this.#set({ state: 'verifying' });

      if (!(await this.#waitReady())) throw new Refusal('gate-not-ready');
      this.#phase('ready');
      await this.#verifyGroups(id);
      this.#guard();
      if (this.#clientExited) throw new Refusal('attach-failed');

      // From the release on, the worker output carries multiplex records only.
      this.#mux = new MuxDecoder(
        {
          control: (text) => {
            if (
              typeof __XLSX_TEST_METER__ !== 'undefined' &&
              __XLSX_TEST_METER__ === true &&
              this.#meter !== null &&
              text.charCodeAt(0) === METER_LEAD
            ) {
              // Evidence only: an invalid meter line drops evidence, never the worker.
              this.#meter.line(text);
              return true;
            }
            const m = parseWorkerLine(text);
            return m !== null && m.kind !== 'ready' && this.#onMessage(m);
          },
          data: (fragment) => this.#link !== null && this.#link.deliver(fragment),
          end: () => this.#link !== null && this.#link.peerEnd(),
        },
        MAX_CONTROL_OUTPUT,
        typeof __XLSX_TEST_METER__ !== 'undefined' &&
          __XLSX_TEST_METER__ === true &&
          this.#meter !== null
          ? { lead: METER_LEAD, maxTotal: MAX_METER_BYTES }
          : null
      );
      attached.onDrain(() => this.#link?.drained());
      const sent = attached.write(
        formatSupervisorMessage(
          this.#hooks !== null
            ? { kind: 'resident', mode: this.#job.mode }
            : {
                kind: 'release',
                job: this.#job.job,
                attempt: this.#job.attempt,
                mode: this.#job.mode,
              }
        )
      );
      if (!sent && this.#clientExited) throw new Refusal('attach-failed');
      this.#launchTimer.cancel();
      this.#releasedAt = ctx.clock.now();
      this.#policy = new WatchdogPolicy(
        ctx.config.profile.budgets,
        this.#releasedAt,
        this.#hooks === null
      );
      if (this.#readings !== null) this.#proof = issueProof({ ...this.#readings, swapMaxBytes: 0 });
      this.#set({ state: 'released', launchMs: this.#releasedAt - this.#startedAt });
      this.#phase('released');
      ctx.counters.releases++;
      this.#scheduleSample();
    } catch (e) {
      // Only this path refuses and cleans up, so cleanup never races an operation in flight.
      const reason = this.#abort?.reason ?? (e instanceof Refusal ? e.reason : 'launch-timeout');
      await this.#refuse(reason, this.#abort?.kill ?? 'launch-refused');
    }
  }

  /** Stop the launch at its next step. Kills the group at once when it exists. */
  #abortLaunch(reason: RefusalCode, kill: KillReason): void {
    if (this.#releasedAt !== null || this.#ending || this.#abort !== null) return;
    this.#abort = { reason, kill };
    this.#readyWaiter?.(false);
    this.#readyWaiter = null;
    if (this.#attached !== null) void this.#kill(kill);
  }

  /** Stop the launch when a stop was requested meanwhile. */
  #guard(): void {
    if (this.#abort !== null) throw new Refusal(this.#abort.reason);
  }

  async #poll(pred: () => Promise<boolean>): Promise<boolean> {
    const deadline = this.#ctx.clock.now() + this.#ctx.config.profile.budgets.cleanupMs;
    for (;;) {
      if (await pred()) return true;
      if (this.#ctx.clock.now() >= deadline) return false;
      await new Promise<void>((resolve) => this.#ctx.scheduler.after(POLL_MS, resolve));
    }
  }

  #waitReady(): Promise<boolean> {
    if (this.#ready) return Promise.resolve(true);
    if (this.#clientExited || this.#ending) return Promise.resolve(false);
    return new Promise((resolve) => {
      this.#readyWaiter = resolve;
    });
  }

  async #verifyGroups(id: string): Promise<void> {
    const ctx = this.#ctx;
    const inspected = await ctx.host.run({ kind: 'inspect', containerId: id });
    const state = inspected.ok
      ? (parseInspect(inspected.stdout)?.State as Record<string, unknown> | undefined)
      : undefined;
    const pid = state?.Pid;
    if (
      state?.Running !== true ||
      typeof pid !== 'number' ||
      !Number.isSafeInteger(pid) ||
      pid <= 0
    ) {
      throw new Refusal('gate-not-ready');
    }
    this.#scopeDir = `${this.#sliceDir}/${containerScopeName(id)}`;
    const p = ctx.config.profile;
    const [scope, slice, work, parent] = await Promise.all([
      ctx.cgroup.limits(this.#scopeDir),
      ctx.cgroup.limits(this.#sliceDir),
      ctx.cgroup.limits(ctx.workDir),
      ctx.cgroup.limits(ctx.parentDir),
    ]);
    const w = {
      memoryBytes: p.worker.memoryBytes,
      swapBytes: 0,
      cpuQuotaMicros: p.worker.cpuQuotaMicros,
      pids: p.worker.pids,
    };
    const e = p.envelope;
    if (
      !limitsMatch(scope, w) ||
      !limitsMatch(slice, w) ||
      !limitsMatch(work, {
        memoryBytes: e.workMemoryBytes,
        swapBytes: 0,
        cpuQuotaMicros: e.workCpuQuotaMicros,
        pids: e.workTasks,
      }) ||
      !limitsMatch(parent, {
        memoryBytes: e.parentMemoryBytes,
        swapBytes: 0,
        cpuQuotaMicros: e.parentCpuQuotaMicros,
        pids: e.parentTasks,
      })
    ) {
      throw new Refusal('effective-limits-mismatch');
    }
    const scopeGroup = this.#scopeDir.slice(CGROUP_MOUNT.length);
    const workGroup = ctx.workDir.slice(CGROUP_MOUNT.length);
    if (isWithin(ctx.supervisorGroup, workGroup) || isWithin(workGroup, ctx.supervisorGroup)) {
      throw new Refusal('supervisor-not-separate');
    }
    if ((await ctx.cgroup.processGroup(pid)) !== scopeGroup) throw new Refusal('group-mismatch');
    if (!(await ctx.cgroup.setOomGroup(this.#scopeDir))) throw new Refusal('oom-group-unset');
    // The proof carries the readings that matched exactly, not the configured values.
    const cpu = scope.cpuMax;
    if (
      typeof scope.memoryMax !== 'number' ||
      typeof scope.pidsMax !== 'number' ||
      cpu === null ||
      cpu.quota === 'max'
    ) {
      throw new Refusal('effective-limits-mismatch');
    }
    this.#readings = {
      memoryMaxBytes: scope.memoryMax,
      cpuQuotaMicros: cpu.quota,
      cpuPeriodMicros: cpu.period,
      pidsMax: scope.pidsMax,
    };
  }

  #onStdout(chunk: Uint8Array): void {
    this.#set({
      stdoutBytes: Math.min(Number.MAX_SAFE_INTEGER, this.#record.stdoutBytes + chunk.length),
    });
    this.#ctx.counters.addBytes('stdout', chunk.length);
    if (this.#mux !== null) {
      this.#mux.push(chunk);
      if (this.#mux.violation) this.#violation();
      return;
    }
    const messages = this.#decoder.push(chunk);
    for (const m of messages) if (!this.#onMessage(m)) return;
    if (this.#decoder.violation) this.#violation();
  }

  /** Handle one message. Returns false after a violation. */
  #onMessage(m: WorkerMessage): boolean {
    if (m.kind === 'ready') {
      if (this.#ready) return this.#violation();
      this.#ready = true;
      this.#readyWaiter?.(true);
      this.#readyWaiter = null;
      return true;
    }
    if (this.#releasedAt === null || this.#done !== null) return this.#violation();
    if (
      this.#hooks !== null &&
      (m.kind === 'operations-ready' ||
        m.kind === 'operation-end' ||
        m.kind === 'cancel-ack' ||
        m.kind === 'heap' ||
        (m.kind === 'phase' && m.phase !== PHASE_LOADED))
    ) {
      // Operation messages belong to the resident hooks. `P3` stays a worker phase.
      return this.#hooks.message(m) ? true : this.#violation();
    }
    if (m.kind === 'operations-ready' || m.kind === 'operation-end' || m.kind === 'heap')
      return this.#violation();
    if (m.kind === 'phase')
      this.#phase(m.phase === 3 ? 'loaded' : m.phase === 4 ? 'working' : 'finishing');
    else if (m.kind === 'cancel-ack') {
      if (this.#cancelAt === null) return this.#violation();
      if (this.#record.cancelAckMs === null) {
        this.#set({ cancelAckMs: this.#ctx.clock.now() - this.#cancelAt });
        this.#ctx.counters.cancelAcks++;
      }
      this.#policy?.cancelAcknowledged();
      this.#cancelTimer?.cancel();
    } else {
      this.#done = { status: m.status, value: m.value };
    }
    return true;
  }

  #violation(): false {
    if (this.#releasedAt === null) {
      this.#abortLaunch('gate-not-ready', 'protocol-violation');
    } else {
      void this.#kill('protocol-violation');
    }
    return false;
  }

  #scheduleSample(): void {
    this.#sampler = this.#ctx.scheduler.after(SAMPLE_INTERVAL_MS, () => {
      void this.#sample().then(() => {
        if (!this.#clientExited && !this.#ending) this.#scheduleSample();
      });
    });
  }

  async #sample(): Promise<void> {
    // One sample at a time, so a lost reading is counted once. The next scheduled sample follows
    // within one interval.
    if (this.#policy === null || this.#clientExited || this.#sampling) return;
    this.#sampling = true;
    try {
      await this.#sampleOnce(this.#policy);
    } finally {
      this.#sampling = false;
    }
  }

  async #sampleOnce(policy: WatchdogPolicy): Promise<void> {
    // Enforcement first: the CPU reading is bounded, and the time, CPU, cancellation and ceiling
    // decisions use it and the clock alone. No diagnostic reading is awaited before them.
    const cpu = await this.#readCpuBounded();
    const now = this.#ctx.clock.now();
    const reason = policy.sample(cpu, now);
    if (reason !== null) return this.#kill(reason);
    if (this.#hooks === null || this.#ending || this.#record.kill !== null) return;
    const action = this.#hooks.tick({ cpuMicros: cpu, now });
    if (action !== null) {
      if ('kill' in action) await this.#kill(action.kill);
      else this.shutdown(action.shutdown);
      return;
    }
    this.#readDiagnostics(this.#hooks);
  }

  /**
   * The CPU counter of one tick, or `null` for a missed reading: unreadable, slower than
   * `CPU_READ_TIMEOUT_MS`, or not started because the reading of an earlier tick has not
   * arrived. A late value is never used, so a stale counter cannot delay a CPU kill.
   */
  async #readCpuBounded(): Promise<number | null> {
    if (this.#cpuRead !== null) return null;
    const read = this.#ctx.cgroup.cpuMicros(this.#sliceDir).catch(() => null);
    this.#cpuRead = read;
    void read.then(() => {
      if (this.#cpuRead === read) this.#cpuRead = null;
    });
    const first = await new Promise<{ readonly v: number | null } | null>((resolve) => {
      const timer = this.#ctx.scheduler.after(CPU_READ_TIMEOUT_MS, () => resolve(null));
      void read.then((v) => {
        timer.cancel();
        resolve({ v });
      });
    });
    return first === null ? null : first.v;
  }

  /**
   * Start the diagnostic readings of a tick, detached: the sampler never awaits them. Each kind
   * has at most one reading in flight. The memory reading takes its operation token when it
   * starts and reaches the hook as soon as it arrives.
   */
  #readDiagnostics(hooks: ResidentHooks): void {
    if (this.#memoryReading) hooks.memoryMissed();
    else {
      this.#memoryReading = true;
      const token = hooks.memoryStart();
      void this.#ctx.cgroup
        .memory(this.#sliceDir)
        .catch(() => ({ current: null, peak: null }))
        .then((m) => {
          this.#memoryReading = false;
          hooks.memoryEnd(token, m.current, m.peak);
        });
    }
    if (!this.#pidsReading) {
      this.#pidsReading = true;
      void this.#ctx.cgroup
        .pidsMaxEvents(this.#sliceDir)
        .catch(() => null)
        .then((count) => {
          this.#pidsReading = false;
          hooks.pidsEnd(count);
        });
    }
  }

  /** Monotonic time of the release, or `null` before it. */
  get releasedAt(): number | null {
    return this.#releasedAt;
  }

  /** Take one watchdog sample now, for example at a cancellation deadline. */
  sampleNow(): void {
    void this.#sample();
  }

  /** Release proof of this worker while it is released and running, else `null`. */
  get proof(): ProvenIsolation | null {
    return this.#proof;
  }

  /** Send one control line after release (resident operations). Returns false when closed. */
  sendControl(line: string): boolean {
    if (
      this.#releasedAt === null ||
      this.#ending ||
      this.#clientExited ||
      this.#attached === null ||
      this.#shutdownReason !== null ||
      this.#record.kill !== null
    )
      return false;
    if (this.#attached.closed) return false;
    this.#attached.write(muxControl(line));
    return true;
  }

  /** Test builds only: meter lines that follow belong to this operation. */
  meterBegin(job: number, attempt: number): void {
    if (
      typeof __XLSX_TEST_METER__ !== 'undefined' &&
      __XLSX_TEST_METER__ === true &&
      this.#meter !== null
    )
      this.#meter.begin(job, attempt);
  }

  /** Test builds only: the current operation ended; later meter lines are dropped. */
  meterEnd(): void {
    if (
      typeof __XLSX_TEST_METER__ !== 'undefined' &&
      __XLSX_TEST_METER__ === true &&
      this.#meter !== null
    )
      this.#meter.end();
  }

  /** Group CPU from outside, in microseconds, or `null`. */
  readCpu(): Promise<number | null> {
    return this.#ctx.cgroup.cpuMicros(this.#sliceDir);
  }

  /**
   * The readings of an operation boundary, from outside, in one round: `cpu.stat`, `memory.peak`
   * and `memory.stat` of the worker group, each read once and bounded. Only resident operations
   * call it, at begin and at end; the watchdog tick never reads `memory.stat`.
   */
  async readBoundary(): Promise<BoundaryReading> {
    const cgroup = this.#ctx.cgroup;
    const [cpuMicros, memoryPeakBytes, faults] = await Promise.all([
      cgroup.cpuMicros(this.#sliceDir),
      cgroup.memoryPeak(this.#sliceDir),
      cgroup.memoryFaults(this.#sliceDir),
    ]);
    return { cpuMicros, memoryPeakBytes, faults };
  }

  /** Kill the worker group for a supervisor reason. */
  stopFor(reason: KillReason): Promise<void> {
    return this.#kill(reason);
  }

  /**
   * Graceful stop: close the worker input, so the gate aborts its payload and exits. The group is
   * killed for the same reason if the worker has not exited within the cleanup bound.
   */
  shutdown(reason: ShutdownReason): void {
    if (this.#releasedAt === null || this.#shutdownReason !== null || this.#record.kill !== null)
      return;
    this.#shutdownReason = reason;
    revokeProof(this.#proof);
    this.#set({ state: 'stopping' });
    this.#attached?.endInput();
    this.#ctx.scheduler.after(this.#ctx.config.profile.budgets.cleanupMs, () => {
      if (!this.#clientExited) void this.#kill(reason);
    });
  }

  /** Ask the payload to stop. The group is killed if no acknowledgement comes in time. */
  cancel(): boolean {
    if (this.#hooks !== null) return false;
    if (this.#releasedAt === null || this.#cancelAt !== null || this.#clientExited || this.#ending)
      return false;
    if (this.#attached === null || this.#attached.closed) return false;
    this.#attached.write(muxControl('C'));
    this.#cancelAt = this.#ctx.clock.now();
    this.#ctx.counters.cancelRequests++;
    this.#policy?.cancelRequested(this.#cancelAt);
    this.#cancelTimer = this.#ctx.scheduler.after(
      this.#ctx.config.profile.budgets.cancelAckMs,
      () => {
        void this.#sample();
      }
    );
    return true;
  }

  /**
   * The byte link for the payload transport. Available once, after release and before exit. The
   * worker can send data only after the caller starts the link. Watchdog, cancellation and exit
   * attribution stay here: the transport can neither extend a budget nor hide an exit.
   */
  openTransportLink(): ByteLink | null {
    const attached = this.#attached;
    if (
      this.#releasedAt === null ||
      this.#link !== null ||
      this.#ending ||
      this.#clientExited ||
      attached === null
    ) {
      return null;
    }
    this.#link = new SupervisorLink({
      write: (bytes, done) => attached.write(bytes, done),
      get closed() {
        return attached.closed;
      },
    });
    return this.#link;
  }

  /** User close: stop the worker and clean up. Resolves with the final outcome. */
  async close(): Promise<WorkerOutcome> {
    if (this.#releasedAt === null) {
      this.#abortLaunch('executor-closed', 'closed');
    } else if (!this.#ending) {
      await this.#kill('closed');
    }
    return this.outcome;
  }

  async #kill(reason: KillReason): Promise<void> {
    revokeProof(this.#proof);
    if (this.#record.kill === null) {
      this.#set({ kill: reason, state: 'stopping' });
      this.#ctx.counters.bump(this.#ctx.counters.kills, reason);
    }
    this.#sampler?.cancel();
    const scopeKilled =
      this.#scopeDir !== null ? await this.#ctx.cgroup.kill(this.#scopeDir) : false;
    const sliceKilled = await this.#ctx.cgroup.kill(this.#sliceDir);
    const killed = scopeKilled || sliceKilled;
    if (!killed) this.#ctx.counters.killWriteFailures++;
    // The attach client exits when the worker group is gone. Stop it too, in case it is stuck,
    // and at once when no kill write succeeded: exit handling then confirms the stop from outside
    // and cleanup removes the container by force.
    if (!killed || reason === 'observation-lost' || reason === 'closed')
      this.#attached?.stopClient();
    // Bound the wait for the client: exit handling then confirms from outside that the
    // container stopped, and kills the group again when it did not.
    if (this.#stopTimer === null && !this.#clientExited) {
      this.#stopTimer = this.#ctx.scheduler.after(this.#ctx.config.profile.budgets.cleanupMs, () =>
        this.#attached?.stopClient()
      );
    }
  }

  #onClientExit(): void {
    if (this.#clientExited) return;
    this.#clientExited = true;
    revokeProof(this.#proof);
    this.#link?.lost();
    this.#readyWaiter?.(false);
    this.#readyWaiter = null;
    for (const w of this.#exitWaiters.splice(0)) w();
    this.#sampler?.cancel();
    this.#cancelTimer?.cancel();
    if (this.#releasedAt !== null && !this.#ending) void this.#finishReleased();
  }

  #waitClientExit(): Promise<void> {
    if (this.#clientExited || this.#attached === null) return Promise.resolve();
    return new Promise((resolve) => this.#exitWaiters.push(resolve));
  }

  async #refuse(reason: RefusalCode, kill: KillReason): Promise<void> {
    if (this.#ending) return;
    this.#ending = true;
    this.#launchTimer?.cancel();
    this.#set({ refusal: reason, state: 'refused' });
    this.#ctx.counters.bump(this.#ctx.counters.refusals, reason);
    if (this.#attached !== null) {
      await this.#kill(kill);
      this.#attached.endInput();
      this.#attached.stopClient();
      await this.#waitClientExit();
    }
    this.#hooks?.ended(null, reason, null);
    await this.#cleanup();
    this.#settle({ kind: 'refused', reason, record: this.record });
  }

  async #finishReleased(): Promise<void> {
    this.#ending = true;
    const ctx = this.#ctx;
    this.#set({ runMs: ctx.clock.now() - (this.#releasedAt ?? ctx.clock.now()) });
    // The attach client is gone. Make sure the worker group is gone too.
    const stopped = await this.#poll(async () => !(await this.#running()));
    if (!stopped) {
      await this.#kill('observation-lost');
      await this.#poll(async () => !(await this.#running()));
    }
    const usage = await ctx.cgroup.usage(this.#sliceDir);
    this.#set({
      state: 'exited',
      cpuMicros: usage.cpuUsageMicros,
      memoryPeakBytes: usage.memoryPeakBytes,
      oomKills: usage.oomKill,
      pidsPeak: usage.pidsPeak,
      pidsMaxEvents: usage.pidsMaxEvents,
      cpuThrottled: usage.cpuThrottled,
    });
    const attribution = this.#attribute(usage.oomKill);
    this.#set({
      attribution,
      result: attribution === 'completed' && this.#done !== null ? this.#done.value : null,
    });
    ctx.counters.bump(ctx.counters.exits, attribution);
    this.#hooks?.ended(attribution, null, usage);
    await this.#cleanup();
    this.#settle({ kind: 'exited', attribution, result: this.#record.result, record: this.record });
  }

  async #running(): Promise<boolean> {
    if (this.#containerId === null) return false;
    const r = await this.#ctx.host.run({ kind: 'inspect', containerId: this.#containerId });
    if (!r.ok) return false;
    const state = parseInspect(r.stdout)?.State as Record<string, unknown> | undefined;
    return state?.Running !== false;
  }

  /** Attribute an exit from supervisor evidence only. A lost worker proves no cause. */
  #attribute(oomKills: number | null): ExitAttribution {
    if (oomKills !== null && oomKills > 0) return 'memory-limit';
    const kill = this.#record.kill;
    if (kill === 'launch-refused' || kill === 'launch-timeout') return 'worker-lost';
    if (kill !== null) return kill;
    if (this.#shutdownReason !== null) return this.#shutdownReason;
    if (this.#done !== null) {
      if (this.#done.status === DONE_OK) return 'completed';
      if (this.#done.status === DONE_CANCELLED)
        return this.#cancelAt !== null ? 'cancelled' : 'worker-lost';
      return 'failed';
    }
    return 'worker-lost';
  }

  /** Remove the container and the worker slice, then verify that both are gone. */
  async #cleanup(): Promise<void> {
    const ctx = this.#ctx;
    let code: JobRecord['cleanup'] = 'verified';
    const ids =
      this.#containerId !== null ? [this.#containerId] : await this.#ownContainersByName();
    if (ids === null) code = 'host-error';
    for (const id of ids ?? []) {
      const removed = await ctx.host.run({ kind: 'remove', containerId: id });
      const gone = await ctx.host.run({ kind: 'inspect', containerId: id });
      if (!removed.ok || gone.ok) code = 'container-remains';
    }
    await ctx.host.run({ kind: 'stop-unit', unit: this.#sliceUnit });
    const sliceGone = await this.#poll(async () => !(await ctx.cgroup.exists(this.#sliceDir)));
    if (!sliceGone && code === 'verified') code = 'group-remains';
    this.#set({ cleanup: code, state: code === 'verified' ? 'cleaned' : 'quarantined' });
    ctx.counters.bump(ctx.counters.cleanups, code);
  }

  /**
   * Containers of this namespace whose name and worker label are this worker's: a create that
   * failed after the runtime registered the name. `null` when the host cannot list them.
   */
  async #ownContainersByName(): Promise<readonly string[] | null> {
    const ctx = this.#ctx;
    const listed = await ctx.host.run({ kind: 'list-containers', namespace: ctx.names.namespace });
    const ids = listed.ok ? parseIdList(listed.stdout) : null;
    if (ids === null || ids.length > MAX_LISTED) return null;
    const own: string[] = [];
    for (const id of ids) {
      const r = await ctx.host.run({ kind: 'inspect', containerId: id });
      const d = r.ok ? parseInspect(r.stdout) : null;
      const labels = (d?.Config as Record<string, unknown> | undefined)?.Labels as
        Record<string, unknown> | undefined;
      if (
        d?.Name === `/${ctx.names.container(this.#worker)}` &&
        labels?.[NAMESPACE_LABEL] === ctx.names.namespace &&
        labels?.[WORKER_LABEL] === String(this.#worker)
      ) {
        own.push(id);
      }
    }
    return own;
  }

  #settle(outcome: WorkerOutcome): void {
    this.#launchTimer?.cancel();
    this.#stopTimer?.cancel();
    this.#sampler?.cancel();
    this.#cancelTimer?.cancel();
    this.#ctx.counters.finish(this.#record);
    this.#onSettled(this);
    this.#resolve(outcome);
  }
}
