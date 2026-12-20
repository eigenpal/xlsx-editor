// Supervisor entry of the formula benchmark study (workbook-formulas task 7.1, design D6,
// "Target"; server-workbook-calculation design section 6). The host launcher bundles it as
// study.mjs and starts it inside the verified run scope, only after the `formula` kind is
// enabled in `scripts/server-isolation/study-envelope.ts`. ECMA-376 is silent on server
// resources and timings.
//
// Each case is one pass with a new executor, an empty store and one resident worker:
// `normal` with the design worker quota, `slowdown-4x` with the worker quota lowered to a
// quarter (`BENCH_PROFILE.passes`). Nothing else changes between the passes. The pass itself is
// `runPass`; this file only composes the live executor, the production supervisor, the worker
// meter and the outside readings, and it always closes and reaps each pass, even after a
// failure. A pass whose supervisor close, reap or store removal is not clean ends the study.
import { existsSync, realpathSync } from 'node:fs';
import { writeFile } from 'node:fs/promises';
import { performance } from 'node:perf_hooks';
import { fileURLToPath } from 'node:url';
import { CgroupReader, parseCounter } from '../../../packages/server/src/isolation/cgroup';
import { validateExecutorConfig } from '../../../packages/server/src/isolation/config';
import { LinuxExecutor } from '../../../packages/server/src/isolation/executor';
import {
  createNodeCgroupFs,
  createNodeHostRunner,
  nodeClock,
  nodeScheduler,
} from '../../../packages/server/src/isolation/node-host';
import { createNodeStagingFiles } from '../../../packages/server/src/isolation/staging';
import { FileRegionStore, layoutFor } from '../../../packages/server/src/residency/region-store';
import { resolveSupervisorLimits } from '../../../packages/server/src/supervisor/limits';
import { createProductionSupervisor } from '../../../packages/server/src/supervisor/linux-port';
import type {
  CommandSink,
  SupervisorCloseReport,
} from '../../../packages/server/src/supervisor/supervisor-types';
import { createHash } from 'node:crypto';
import { readRegularFile } from '../../server-isolation/bounded-read';
import { type StudyRunConfig, readStudyConfig } from '../../server-isolation/study-envelope';
import { createCgroupOutsideProbe } from '../../server-limits/outside';
import { CASE_IDS, type CaseId } from './cases';
import {
  EVIDENCE_SCHEMA,
  type PassRecord,
  type WorkerLimitsText,
  type MeterTotals,
  evaluateBenchEvidence,
  parseCpuStat,
  parseMemoryEvents,
  supervisorClean,
} from './evidence';
import { type MeterRecord, type PassDeps, type PassMeasurement, runPass } from './pass';
import { BENCH_PROFILE, PROFILE_ID, profileSha256 } from './profile';
import { BENCH_WORKLOADS } from './workload-table';

/** Tiny residency: the store file preallocates its whole layout. The workloads keep no state. */
export const BENCH_SUPERVISOR_LIMITS = Object.freeze({
  residency: {
    activeStorageBytes: 1024 * 1024,
    idleStorageBytes: 256 * 1024,
    saveSlotBytes: 1024 * 1024,
    totalStorageBytes: 4 * 1024 * 1024,
    ioChunkBytes: 64 * 1024,
  },
  supervisor: { residentReserveBytes: 16 * 1024 * 1024, computeBytes: 8 * 1024 * 1024 },
});

/** One operation ends within the design job budget plus the cleanup time. */
export const OPERATION_TIMEOUT_MS = 70_000;
const KEY = { tenant: 1, workbook: 1, session: 1 } as const;
const MAX_PIN_BYTES = 64 * 1024 * 1024;

/** The pins of the configuration, computed again from the bytes of each pinned file. */
export function pinsMatch(config: StudyRunConfig): boolean {
  const hash = (path: string) => {
    const read = readRegularFile(path, MAX_PIN_BYTES);
    return read.ok ? createHash('sha256').update(read.bytes).digest('hex') : null;
  };
  const ex = config.executor;
  return (
    hash(ex.seccompProfile.path) === config.pins.seccompSha256 &&
    hash(ex.gateBundle.path) === config.pins.gateBundleSha256 &&
    hash(ex.payloadBundle.path) === config.pins.payloadBundleSha256 &&
    ex.imageId === config.pins.imageId &&
    config.pins.node === process.version
  );
}

/** The worker quota lowering of a pass. `normal` keeps the design profile. */
export function passLowering(id: CaseId) {
  const quota = BENCH_PROFILE.passes[id].cpuQuotaMicros;
  return quota === BENCH_PROFILE.passes.normal.cpuQuotaMicros
    ? undefined
    : { worker: { cpuQuotaMicros: quota } };
}

const sleep = (ms: number) => new Promise<void>((r) => setTimeout(r, ms));

/** The longest wait for the terminal meter record after the reply of an operation ended. */
const METER_SETTLE_MS = 1_000;
/** The most meter records that one operation may send (the executor drops the rest). */
const MAX_OP_RECORDS = 64;

/**
 * The meter records and began events of the operation in flight. The pass submits one operation
 * at a time, so every record between a submit and its end belongs to it; the collector still
 * requires one executor operation number for all of them, equal to the one `operation-began`.
 */
class OpCollector {
  records: MeterRecordOf[] = [];
  began: number[] = [];
  overflow = false;
  open = false;
  start(): void {
    this.records = [];
    this.began = [];
    this.overflow = false;
    this.open = true;
  }
  meter(r: MeterRecordOf): void {
    if (!this.open) return;
    if (this.records.length >= MAX_OP_RECORDS) this.overflow = true;
    else this.records.push(r);
  }
  event(op: number): void {
    if (this.open) this.began.push(op);
  }
  terminal(): boolean {
    return this.records.some((r) => r.kind >= 3);
  }
  /** The records of the single operation, or null when they do not bind to it. */
  finish(): MeterRecord[] | null {
    this.open = false;
    const ops = new Set(this.records.map((r) => r.op));
    if (this.overflow || this.began.length !== 1 || ops.size !== 1 || !ops.has(this.began[0]!))
      return null;
    return this.records.map(({ kind, tMicros, value }) => ({ kind, tMicros, value }));
  }
}

interface MeterRecordOf extends MeterRecord {
  readonly op: number;
}

/**
 * The meter totals of a pass: the executor counts and the records that the pass bound to its
 * operations. Null without either: the evidence check then refuses the pass.
 */
export function meterTotals(
  counts: {
    readonly accepted: number;
    readonly dropped: number;
    readonly callbackErrors: number;
  } | null,
  measurement: Pick<PassMeasurement, 'records'> | null
): MeterTotals | null {
  if (counts === null || measurement === null) return null;
  const { accepted, dropped, callbackErrors } = counts;
  return { accepted, dropped, callbackErrors, recorded: measurement.records };
}

/** The repeats of each workload window of a pass, for the next pass. */
export function windowsOf(pass: PassRecord): Map<string, number> {
  const out = new Map<string, number>();
  for (const s of pass.samples) if (s.window) out.set(s.workload, s.window.repeats);
  return out;
}

/** True when a pass left nothing behind, so the namespace may serve the next pass. */
export function passReusable(pass: PassRecord): boolean {
  return (
    pass.reap === 'clean' &&
    pass.storeRemoved &&
    pass.workerGroupsLeft === 0 &&
    supervisorClean(pass.supervisorClose)
  );
}

async function livePass(
  config: StudyRunConfig,
  id: CaseId,
  repeats: ReadonlyMap<string, number>
): Promise<PassRecord> {
  const lowering = passLowering(id);
  const resolved = validateExecutorConfig({
    ...config.executor,
    ...(lowering ? { profile: lowering } : {}),
  });
  // The resolved limits only size the store layout. The supervisor resolves the raw limits
  // itself: it owns the transport and own budgets of the result.
  const limits = resolveSupervisorLimits(BENCH_SUPERVISOR_LIMITS);
  if (!resolved.ok || !limits.ok) throw new Error('bench-config');
  const collector = new OpCollector();
  const executor = new LinuxExecutor(resolved.value, {
    host: createNodeHostRunner(resolved.value),
    cgroupFs: createNodeCgroupFs(),
    files: createNodeStagingFiles(),
    clock: nodeClock,
    scheduler: nodeScheduler,
    arch: process.arch,
    onWorkerMeter: ({ op, kind, tMicros, value }) => collector.meter({ op, kind, tMicros, value }),
  });
  const reader = new CgroupReader(createNodeCgroupFs());
  const path = config.outputs.store;
  let store: FileRegionStore | undefined;
  let supervisor: { close(): Promise<SupervisorCloseReport> } | undefined;
  let measurement: PassMeasurement | null = null;
  let preflight: PassRecord['preflight'] = null;
  let supervisorClose: PassRecord['supervisorClose'] = null;
  let reap = 'not-closed';
  let workerGroupsLeft: number | null = null;
  let meter: MeterTotals | null = null;
  const outside = createCgroupOutsideProbe({
    namespace: resolved.value.namespace,
    workDir: executor.workDir,
  });
  try {
    const opened = await executor.open();
    if (!opened.ok) throw new Error('bench-activation');
    preflight = { controllers: [...opened.value.controllers], reaped: opened.value.reaped };
    if (!outside) throw new Error('bench-outside');
    store = await FileRegionStore.create(
      path,
      layoutFor(limits.value.residency),
      limits.value.residency.ioChunkBytes
    );
    const created = createProductionSupervisor({
      executor,
      store,
      limits: BENCH_SUPERVISOR_LIMITS,
      handoff: async () => ({ kind: 'handed-off' }),
      onEvent: (e) => {
        if (e.kind === 'operation-began' && e.command === 'compute') collector.event(e.op);
      },
    });
    if (!created.ok) throw new Error('bench-compose');
    const s = created.value;
    supervisor = s;
    if (!(await s.open(KEY)).ok) throw new Error('bench-open');
    // The single live worker group, from outside. Every reading fails closed to null.
    const group = async (): Promise<string | null> => {
      const groups = await outside.workerGroups();
      return groups !== null && groups.length === 1 ? groups[0]! : null;
    };
    const text = async (file: string) => {
      const g = await group();
      return g === null ? null : reader.text(`${g}/${file}`);
    };
    let request = 0;
    const deps: PassDeps = {
      async submit(revision) {
        let ended: string | null = null;
        const sink: CommandSink = {
          async reply(reply) {
            for (;;) {
              const read = await reply.body.next();
              if (read.kind !== 'page') return;
              read.page.release();
            }
          },
          ended(end) {
            ended = end.cause;
          },
        };
        collector.start();
        const start = performance.now();
        const sent = s.submit({ kind: 'compute', ...KEY, request: ++request, revision, sink });
        if (!sent.ok) {
          collector.finish();
          return { completed: false, wallMicros: 0, records: [] };
        }
        const deadline = start + OPERATION_TIMEOUT_MS;
        while (ended === null && performance.now() < deadline) await sleep(1);
        // Raw microseconds: the verdicts compare integers, never a rounded millisecond.
        const wallMicros = Math.ceil((performance.now() - start) * 1000);
        const settle = performance.now() + METER_SETTLE_MS;
        while (!collector.terminal() && performance.now() < settle) await sleep(1);
        const records = collector.finish();
        return {
          completed: ended === 'completed' && records !== null,
          wallMicros,
          records: records ?? [],
        };
      },
      group,
      async limits(): Promise<WorkerLimitsText | null> {
        const [memoryMax, swapMax, cpuMax, pidsMax] = await Promise.all(
          ['memory.max', 'memory.swap.max', 'cpu.max', 'pids.max'].map((f) => text(f))
        );
        if (memoryMax === null || swapMax === null || cpuMax === null || pidsMax === null)
          return null;
        return {
          memoryMax: memoryMax.trim(),
          swapMax: swapMax.trim(),
          cpuMax: cpuMax.trim(),
          pidsMax: pidsMax.trim(),
        };
      },
      async cpu() {
        const t = await text('cpu.stat');
        return t === null ? null : parseCpuStat(t);
      },
      async memoryEvents() {
        const t = await text('memory.events');
        return t === null ? null : parseMemoryEvents(t);
      },
      async memoryPeak() {
        const t = await text('memory.peak');
        return t === null ? null : parseCounter(t);
      },
    };
    measurement = await runPass(id, BENCH_WORKLOADS, 'caps', deps, repeats);
  } finally {
    // Cleanup continues after any failure. The namespace is never reused after a failed close.
    try {
      const report = await supervisor?.close();
      if (report) supervisorClose = { ...report };
    } finally {
      try {
        reap = await executor.close();
        const left = outside ? await outside.workerGroups() : null;
        workerGroupsLeft = left === null ? null : left.length;
        // The executor totals after the close: every record the worker sent in the pass.
        meter = meterTotals(executor.workerMeterCounts(), measurement);
      } finally {
        await store?.dispose();
      }
    }
  }
  return {
    case: id,
    size: 'caps',
    preflight,
    limits: measurement?.limits ?? null,
    samples: measurement?.samples ?? [],
    stopped: measurement === null ? { workload: '', op: 'setup' } : measurement.stopped,
    memoryPeakBytes: measurement?.memoryPeakBytes ?? null,
    memoryEvents: measurement?.memoryEvents ?? { before: null, after: null },
    groupStable: measurement?.groupStable ?? false,
    meter,
    supervisorClose,
    reap,
    workerGroupsLeft,
    storeRemoved: !existsSync(path),
  };
}

async function writeOnce(path: string, value: unknown, limit: number): Promise<void> {
  const bytes = Buffer.from(JSON.stringify(value));
  if (bytes.length > limit) throw new Error('bench-output');
  await writeFile(path, bytes, { flag: 'wx', mode: 0o600 });
}

/**
 * The result row of each requested case: passed only with no gap of that case. A gap without a
 * case (schema, profile, pins, a cross-pass check) fails every row.
 */
export function benchRows(cases: readonly string[], gaps: readonly { readonly case?: string }[]) {
  const global = gaps.some((g) => g.case === undefined);
  return cases.map((c) => ({ case: c, pass: !global && !gaps.some((g) => g.case === c) }));
}

export type LivePass = (
  config: StudyRunConfig,
  id: CaseId,
  repeats: ReadonlyMap<string, number>
) => Promise<PassRecord>;

export async function runStudy(file: string, pass: LivePass = livePass): Promise<boolean> {
  const read = readStudyConfig(file);
  if (!read.ok) return false;
  const config = read.value;
  const { pins, profile, cases, outputs } = config;
  if (
    config.kind !== 'formula' ||
    profile.id !== PROFILE_ID ||
    profile.sha256 !== profileSha256() ||
    config.executor.profile !== undefined ||
    cases.length !== CASE_IDS.length ||
    CASE_IDS.some((id, i) => cases[i] !== id) ||
    existsSync(outputs.evidence) ||
    existsSync(outputs.results) ||
    !pinsMatch(config)
  )
    return false;
  const passes: PassRecord[] = [];
  let repeats: ReadonlyMap<string, number> = new Map();
  for (const id of CASE_IDS) {
    const last = await pass(config, id, repeats);
    passes.push(last);
    // A pass that did not close and clean up ends the study: the namespace is not reused.
    if (!passReusable(last)) break;
    if (id === 'normal') repeats = windowsOf(last);
  }
  const out = studyRecords({ profile, pins }, cases, passes);
  await writeOnce(outputs.evidence, out.evidence, config.limits.evidenceBytes);
  await writeOnce(outputs.results, out.rows, config.limits.resultsBytes);
  return out.accepted;
}

/**
 * The evidence file and the result rows of a study, from its passes. The saved verdicts are the
 * verdicts of the passes; `checkBenchEvidence` later requires them to be equal.
 */
export function studyRecords(
  header: Pick<StudyRunConfig, 'profile' | 'pins'>,
  cases: readonly string[],
  passes: readonly PassRecord[]
) {
  const evidence = { schema: EVIDENCE_SCHEMA, profile: header.profile, pins: header.pins, passes };
  const check = evaluateBenchEvidence(evidence, { ...header.pins });
  const rows = benchRows(cases, check.gaps);
  return {
    evidence: { ...evidence, verdicts: check },
    rows,
    accepted: check.accepted && rows.every((r) => r.pass),
  };
}

// The entry point is the fixed bundle from the host launcher. Importing the module runs no job.
if (process.argv[1] && realpathSync(process.argv[1]) === fileURLToPath(import.meta.url)) {
  try {
    process.exitCode = process.argv.length === 3 && (await runStudy(process.argv[2]!)) ? 0 : 1;
  } catch {
    process.exitCode = 1;
  }
}
