/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The Linux executor (server-workbook-calculation, design section 6, task 1.3): preflight of the
 * host, the run envelope and the pinned files, a startup reaper for its own namespace, at most
 * `maxWorkers` resident workers, and a finite close.
 *
 * It refuses by default. `launch` refuses until `open` has verified every prerequisite, and no
 * option disables a check. Admission, residency and transport are separate owners: this class
 * starts, observes and stops disposable workers only.
 */
import { type CgroupFs, CgroupReader, isWithin, limitsMatch } from './cgroup';
import { type ReapCode, type RefusalCode, type Result, err, ok } from './codes';
import { type LinuxExecutorConfig } from './config';
import { WORKER_USER } from './container-plan';
import { MAX_MODE } from './control';
import { type CounterSnapshot, IsolationCounters } from './counters';
import { type HostRunner, parseIdList, parseInspect, parseUnitList } from './host';
import {
  NAMESPACE_LABEL,
  OrdinalAllocator,
  type RunNames,
  isPositiveOrdinal,
  runNames,
} from './naming';
import { MAX_PROFILE_BYTES, checkSeccompProfile, hostArchitectures } from './seccomp';
import {
  type StagedLayout,
  type StagingFiles,
  sha256Hex,
  stage,
  stagedLayout,
  unstage,
} from './staging';
import type { Clock, Scheduler } from './watchdog';
import { type RunContext, type WorkerJob, WorkerRun } from './worker-run';
import { JobLedger } from './ledger';
import {
  type WorkerMeterCallback,
  type WorkerMeterCounts,
  WorkerMeterSink,
} from './meter-receiver';

/** The test-only meter switch: see `gate.ts`. A normal build folds each guard to `false`. */
declare const __XLSX_TEST_METER__: boolean | undefined;
import { ResidentWorker, residentConstructToken } from './resident';

const CGROUP_MOUNT = '/sys/fs/cgroup';
/** Largest bundle file that the executor stages. */
export const MAX_BUNDLE_BYTES = 8 * 1024 * 1024;
/** Most containers or units of one namespace that the reaper handles in one call. */
const MAX_REAP_ENTRIES = 16;

export interface ExecutorDeps {
  readonly host: HostRunner;
  readonly cgroupFs: CgroupFs;
  readonly files: StagingFiles;
  readonly clock: Clock;
  readonly scheduler: Scheduler;
  /** `process.arch` of the host. */
  readonly arch: string;
  /**
   * Test builds only: receives the worker meter records of resident operations. It is called
   * synchronously, and a throw is counted and ignored. Without it, or in a normal build, a meter
   * line from a worker is a protocol violation.
   */
  readonly onWorkerMeter?: WorkerMeterCallback;
}

/** What `open` verified. Numbers and codes only. */
export interface PreflightReport {
  readonly controllers: readonly string[];
  readonly reaped: ReapCode;
}

export class LinuxExecutor {
  readonly #config: LinuxExecutorConfig;
  readonly #deps: ExecutorDeps;
  readonly #names: RunNames;
  readonly #cgroup: CgroupReader;
  readonly #counters = new IsolationCounters();
  readonly #ordinals = new OrdinalAllocator();
  readonly #layout: StagedLayout;
  readonly #active = new Set<WorkerRun>();
  readonly #ledger: JobLedger;
  /** Test builds with `onWorkerMeter` only. */
  readonly #meterSink: WorkerMeterSink | null;
  /**
   * Workers whose cleanup was not verified, by ordinal. Each holds its slot until a clean reap
   * that started after its loss confirms it.
   */
  readonly #quarantined = new Set<number>();
  /** The end of the last queued reap. Reaps run one at a time, in call order. */
  #reapTail: Promise<void> = Promise.resolve();
  #reapsQueued = 0;
  #ctx: RunContext | null = null;
  #opening = false;
  #closed = false;

  constructor(config: LinuxExecutorConfig, deps: ExecutorDeps) {
    const names = runNames(config.namespace);
    if (names === null) throw new RangeError('namespace');
    this.#config = config;
    this.#deps = deps;
    this.#names = names;
    this.#cgroup = new CgroupReader(deps.cgroupFs);
    this.#layout = stagedLayout(config.stateDir, config.namespace);
    this.#ledger = new JobLedger(config.profile.jobLedger);
    this.#meterSink =
      typeof __XLSX_TEST_METER__ !== 'undefined' &&
      __XLSX_TEST_METER__ === true &&
      typeof deps.onWorkerMeter === 'function'
        ? new WorkerMeterSink(deps.onWorkerMeter)
        : null;
  }

  /** Test builds with `onWorkerMeter` only: meter totals over every worker, else `null`. */
  workerMeterCounts(): WorkerMeterCounts | null {
    return typeof __XLSX_TEST_METER__ !== 'undefined' &&
      __XLSX_TEST_METER__ === true &&
      this.#meterSink !== null
      ? this.#meterSink.counts()
      : null;
  }

  get parentDir(): string {
    return `${this.#config.cgroupRoot}/${this.#names.parentSlice}`;
  }
  get workDir(): string {
    return `${this.parentDir}/${this.#names.workSlice}`;
  }
  /** `true` after a successful `open` and before `close`. */
  get ready(): boolean {
    return this.#ctx !== null && !this.#closed;
  }

  /** Verify the host, reap leftovers of this namespace and stage the pinned files. */
  async open(): Promise<Result<PreflightReport, RefusalCode>> {
    if (this.#closed) return this.#refusal('executor-closed');
    if (this.#ctx !== null || this.#opening) return this.#refusal('namespace-in-use');
    this.#opening = true;
    try {
      return await this.#open();
    } finally {
      this.#opening = false;
    }
  }

  async #open(): Promise<Result<PreflightReport, RefusalCode>> {
    const cfg = this.#config;
    const cg = this.#cgroup;
    if (
      !(await cg.exists(`${CGROUP_MOUNT}/cgroup.controllers`)) ||
      !(await cg.exists(cfg.cgroupRoot))
    ) {
      return this.#refusal('cgroup-unavailable');
    }
    const controllers = await cg.controllers(cfg.cgroupRoot);
    if (controllers === null || !['cpu', 'memory', 'pids'].every((c) => controllers.includes(c))) {
      return this.#refusal('controllers-missing');
    }
    const envelope = await this.#checkEnvelope();
    if (envelope !== null) return this.#refusal(envelope);
    const supervisorGroup = await cg.processGroup('self');
    if (supervisorGroup === null) return this.#refusal('supervisor-not-separate');

    if (!(await this.#checkRuntime())) return this.#refusal('environment-unavailable');
    if (!(await this.#checkImage())) return this.#refusal('image-mismatch');

    const files = this.#deps.files;
    const seccompBytes = await files.readPinned(cfg.seccompProfile.path, MAX_PROFILE_BYTES);
    if (seccompBytes === null || sha256Hex(seccompBytes) !== cfg.seccompProfile.sha256) {
      return this.#refusal('seccomp-incompatible');
    }
    let seccompProfile: unknown;
    try {
      seccompProfile = JSON.parse(new TextDecoder('utf-8', { fatal: true }).decode(seccompBytes));
    } catch {
      return this.#refusal('seccomp-incompatible');
    }
    if (checkSeccompProfile(seccompProfile, this.#deps.arch) !== null)
      return this.#refusal('seccomp-incompatible');
    const gate = await files.readPinned(cfg.gateBundle.path, MAX_BUNDLE_BYTES);
    const payload = await files.readPinned(cfg.payloadBundle.path, MAX_BUNDLE_BYTES);
    if (
      gate === null ||
      payload === null ||
      sha256Hex(gate) !== cfg.gateBundle.sha256 ||
      sha256Hex(payload) !== cfg.payloadBundle.sha256
    ) {
      return this.#refusal('payload-mismatch');
    }

    const reaped = await this.#reapNamespace(new Set());
    if (reaped !== 'clean') return this.#refusal('namespace-in-use');
    if (
      !(await unstage(files, this.#layout)) ||
      !(await stage(files, this.#layout, { gate, payload, seccomp: seccompBytes }))
    ) {
      return this.#refusal('namespace-in-use');
    }
    this.#ctx = {
      config: cfg,
      names: this.#names,
      host: this.#deps.host,
      cgroup: cg,
      clock: this.#deps.clock,
      scheduler: this.#deps.scheduler,
      counters: this.#counters,
      seccompProfile,
      bundleDir: this.#layout.bundle,
      seccompPath: this.#layout.seccomp,
      parentDir: this.parentDir,
      workDir: this.workDir,
      supervisorGroup,
      workerMeter: this.#meterSink,
    };
    return ok({ controllers, reaped });
  }

  /** The run parent and work slices exist with exact limits, and the supervisor is a sibling. */
  async #checkEnvelope(): Promise<RefusalCode | null> {
    const cg = this.#cgroup;
    const e = this.#config.profile.envelope;
    if (!(await cg.exists(this.parentDir)) || !(await cg.exists(this.workDir)))
      return 'envelope-mismatch';
    const [parent, work] = await Promise.all([cg.limits(this.parentDir), cg.limits(this.workDir)]);
    if (
      !limitsMatch(parent, {
        memoryBytes: e.parentMemoryBytes,
        swapBytes: 0,
        cpuQuotaMicros: e.parentCpuQuotaMicros,
        pids: e.parentTasks,
      }) ||
      !limitsMatch(work, {
        memoryBytes: e.workMemoryBytes,
        swapBytes: 0,
        cpuQuotaMicros: e.workCpuQuotaMicros,
        pids: e.workTasks,
      })
    ) {
      return 'envelope-mismatch';
    }
    const sup = await cg.processGroup('self');
    const parentGroup = this.parentDir.slice(CGROUP_MOUNT.length);
    const workGroup = this.workDir.slice(CGROUP_MOUNT.length);
    if (sup === null || isWithin(sup, workGroup) || isWithin(workGroup, sup))
      return 'supervisor-not-separate';
    // The supervisor group is a direct child of the run parent, so the envelope holds it too.
    const slash = sup.lastIndexOf('/');
    if (sup.slice(0, slash) !== parentGroup) return 'supervisor-not-separate';
    const supLimits = await cg.limits(`${CGROUP_MOUNT}${sup}`);
    if (
      typeof supLimits.memoryMax !== 'number' ||
      supLimits.memoryMax > e.supervisorMemoryBytes ||
      supLimits.swapMax !== 0
    ) {
      return 'supervisor-not-separate';
    }
    return null;
  }

  /** Rootless runtime with system call filtering, group namespaces and the `systemd` group driver. */
  async #checkRuntime(): Promise<boolean> {
    const r = await this.#deps.host.run({ kind: 'runtime-info' });
    if (!r.ok) return false;
    let info: Record<string, unknown>;
    try {
      info = JSON.parse(r.stdout) as Record<string, unknown>;
    } catch {
      return false;
    }
    const opts = Array.isArray(info.SecurityOptions) ? info.SecurityOptions : [];
    return (
      opts.includes('name=rootless') &&
      opts.includes('name=cgroupns') &&
      opts.some((o) => typeof o === 'string' && o.startsWith('name=seccomp')) &&
      info.CgroupDriver === 'systemd' &&
      info.CgroupVersion === '2'
    );
  }

  /** The pinned image exists, is for this host and runs as the worker user. */
  async #checkImage(): Promise<boolean> {
    const r = await this.#deps.host.run({ kind: 'image-inspect', imageId: this.#config.imageId });
    const d = r.ok ? parseInspect(r.stdout) : null;
    const c = d?.Config as Record<string, unknown> | undefined;
    if (d === null || c === undefined) return false;
    const emptyish = (v: unknown): boolean =>
      v === undefined ||
      v === null ||
      (typeof v === 'object' && Object.keys(v as object).length === 0);
    return (
      d.Id === this.#config.imageId &&
      d.Os === 'linux' &&
      typeof d.Architecture === 'string' &&
      hostArchitectures(this.#deps.arch).includes(d.Architecture) &&
      c.User === WORKER_USER &&
      emptyish(c.Volumes) &&
      emptyish(c.ExposedPorts) &&
      emptyish(c.Healthcheck) &&
      emptyish(c.OnBuild) &&
      emptyish(c.Labels)
    );
  }

  /**
   * Start one worker for a trusted job. The returned run settles through `outcome`. A refusal
   * here means that nothing started.
   */
  launch(job: WorkerJob): Result<WorkerRun, RefusalCode> {
    if (this.#closed) return this.#refusal('executor-closed');
    if (this.#ctx === null) return this.#refusal('isolation-unverified');
    if (
      job === null ||
      typeof job !== 'object' ||
      !isPositiveOrdinal(job.job) ||
      !isPositiveOrdinal(job.attempt) ||
      !Number.isSafeInteger(job.mode) ||
      job.mode < 0 ||
      job.mode > MAX_MODE
    ) {
      return this.#refusal('job-invalid');
    }
    if (this.#active.size + this.#quarantined.size >= this.#config.profile.maxWorkers)
      return this.#refusal('worker-slots-full');
    const c = this.#counters;
    c.launchRequests++;
    const run = new WorkerRun(
      this.#ctx,
      { job: job.job, attempt: job.attempt, mode: job.mode },
      this.#ordinals.next(),
      (r) => this.#settled(r)
    );
    this.#startRun(run);
    return ok(run);
  }

  /**
   * Start one resident worker for operations. Refuses as `launch` does. The worker takes
   * operations after `ready` resolves with its proof. `mode` selects the trusted payload branch.
   */
  startResident(request: { readonly mode: number }): Result<ResidentWorker, RefusalCode> {
    if (this.#closed) return this.#refusal('executor-closed');
    if (this.#ctx === null) return this.#refusal('isolation-unverified');
    if (
      request === null ||
      typeof request !== 'object' ||
      !Number.isSafeInteger(request.mode) ||
      request.mode < 0 ||
      request.mode > MAX_MODE
    ) {
      return this.#refusal('job-invalid');
    }
    if (this.#active.size + this.#quarantined.size >= this.#config.profile.maxWorkers)
      return this.#refusal('worker-slots-full');
    const ctx = this.#ctx;
    const p = this.#config.profile;
    this.#counters.launchRequests++;
    const worker = this.#ordinals.next();
    let run: WorkerRun | null = null;
    const resident = new ResidentWorker(
      residentConstructToken,
      {
        ledger: this.#ledger,
        clock: this.#deps.clock,
        scheduler: this.#deps.scheduler,
        budgets: p.budgets,
        memoryBytes: p.worker.memoryBytes,
      },
      worker,
      (hooks) => {
        // A resident worker record carries job 0 and attempt 0: its operations carry the jobs.
        run = new WorkerRun(
          ctx,
          { job: 0, attempt: 0, mode: request.mode },
          worker,
          (r) => this.#settled(r),
          hooks
        );
        return run;
      }
    );
    const started = run as WorkerRun | null;
    if (started === null) throw new Error('resident run');
    this.#startRun(started);
    return ok(resident);
  }

  /**
   * Free the ledger entry of a terminal job. Call it after the job's last operation settled.
   * Returns false while an operation of the job is in flight; the entry then stays.
   */
  forgetJob(job: number): boolean {
    if (!isPositiveOrdinal(job)) return false;
    return this.#ledger.forget(job);
  }

  /**
   * Hold the slot now and launch. While a reap is queued or running, the launch waits for it: a
   * reap lists the namespace, so a worker must not create anything that the reap did not know.
   */
  #startRun(run: WorkerRun): void {
    this.#active.add(run);
    this.#syncSlots();
    if (this.#reapsQueued > 0) void this.#reapTail.then(() => run.launch());
    else void run.launch();
  }

  #settled(run: WorkerRun): void {
    this.#active.delete(run);
    // A worker that was not verified as gone keeps its slot until a later clean reap.
    if (run.record.cleanup !== 'verified') this.#quarantined.add(run.record.worker);
    this.#syncSlots();
  }

  #syncSlots(): void {
    const c = this.#counters;
    c.slotsInUse = this.#active.size + this.#quarantined.size;
    c.quarantinedSlots = this.#quarantined.size;
    c.slotsPeak = Math.max(c.slotsPeak, c.slotsInUse);
  }

  #refusal(reason: RefusalCode): { readonly ok: false; readonly reason: RefusalCode } {
    this.#counters.bump(this.#counters.refusals, reason);
    return err(reason);
  }

  /**
   * Remove leftovers of this namespace, except the workers that are still active. A clean reap
   * releases only the quarantined slots that existed when this reap started: a loss during the
   * reap was not part of its listing, so it waits for the next reap. Reaps run one at a time, and
   * launches wait while one is queued or running.
   */
  reap(): Promise<ReapCode> {
    return this.#serialReap(async () => {
      const candidates = [...this.#quarantined];
      const keep = new Set([...this.#active].map((r) => r.record.worker));
      const code = await this.#reapNamespace(keep);
      if (code === 'clean') for (const worker of candidates) this.#quarantined.delete(worker);
      this.#syncSlots();
      return code;
    });
  }

  #serialReap<T>(fn: () => Promise<T>): Promise<T> {
    this.#reapsQueued++;
    const result = this.#reapTail.then(fn);
    this.#reapTail = result.then(
      () => {
        this.#reapsQueued--;
      },
      () => {
        this.#reapsQueued--;
      }
    );
    return result;
  }

  async #reapNamespace(keep: ReadonlySet<number>): Promise<ReapCode> {
    const act = await this.#sweep(keep, true);
    if (act === null) return this.#reaped('host-error');
    // Verify with a fresh listing: nothing of this namespace may remain except kept workers.
    const check = await this.#sweep(keep, false);
    if (check === null) return this.#reaped('host-error');
    return this.#reaped(check === 0 ? 'clean' : 'leftovers');
  }

  /**
   * List the containers and worker slices of this namespace. With `remove`, remove those that are
   * not kept. Returns how many entries remain that are not kept, or `null` on a host failure.
   * Only a container with this namespace label and a worker name of this namespace is removed.
   */
  async #sweep(keep: ReadonlySet<number>, remove: boolean): Promise<number | null> {
    const host = this.#deps.host;
    const ns = this.#names.namespace;
    const containerName = new RegExp(`^/${ns}-w([1-9]\\d{0,15})$`);
    const sliceName = new RegExp(`^${ns}-work-w([1-9]\\d{0,15})\\.slice$`);
    let remaining = 0;
    const listed = await host.run({ kind: 'list-containers', namespace: ns });
    const ids = listed.ok ? parseIdList(listed.stdout) : null;
    if (ids === null || ids.length > MAX_REAP_ENTRIES) return null;
    for (const id of ids) {
      const r = await host.run({ kind: 'inspect', containerId: id });
      const d = r.ok ? parseInspect(r.stdout) : null;
      const labels = (d?.Config as Record<string, unknown> | undefined)?.Labels as
        Record<string, unknown> | undefined;
      const m = typeof d?.Name === 'string' ? containerName.exec(d.Name) : null;
      if (m === null || labels?.[NAMESPACE_LABEL] !== ns) {
        remaining++;
        continue;
      }
      if (keep.has(Number(m[1]))) continue;
      if (!remove || !(await host.run({ kind: 'remove', containerId: id })).ok) remaining++;
    }
    const units = await host.run({ kind: 'list-units', patterns: this.#names.unitPatterns });
    const names = units.ok ? parseUnitList(units.stdout) : null;
    if (names === null || names.length > MAX_REAP_ENTRIES) return null;
    for (const unit of names) {
      const m = sliceName.exec(unit);
      if (m === null || keep.has(Number(m[1]))) continue;
      if (!remove) remaining++;
      else await host.run({ kind: 'stop-unit', unit });
    }
    return remaining;
  }

  #reaped(code: ReapCode): ReapCode {
    this.#counters.bump(this.#counters.reaps, code);
    return code;
  }

  /** Counters and job records. A copy: holding it holds no executor state. */
  snapshot(): CounterSnapshot {
    return this.#counters.snapshot([...this.#active].map((r) => r.record));
  }

  /**
   * Stop every worker, wait for verified cleanup, reap the namespace and remove the staged files.
   * Finite: each step has its own bound.
   */
  async close(): Promise<ReapCode> {
    if (this.#closed && this.#active.size === 0 && this.#ctx === null) return 'clean';
    this.#closed = true;
    await Promise.all([...this.#active].map((r) => r.close()));
    // No launch can start after `closed`, and every worker settled: every quarantined slot that
    // exists when the final reap starts is a candidate.
    const code = await this.#serialReap(async () => {
      const candidates = [...this.#quarantined];
      const reaped = await this.#reapNamespace(new Set());
      if (reaped === 'clean') for (const worker of candidates) this.#quarantined.delete(worker);
      return reaped;
    });
    this.#syncSlots();
    const unstaged = await unstage(this.#deps.files, this.#layout);
    this.#ctx = null;
    return unstaged ? code : 'leftovers';
  }
}
