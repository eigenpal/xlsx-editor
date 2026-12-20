// The diagnostic bridge of one measured supervisor run
// (`openspec/changes/server-workbook-calculation/diagnostics.md`, "Account for each boundary",
// "Explain invalidation and memory" and "Local cases and expected diagnoses", case 5; task 8.1,
// before the failure harness of task 1.4). Test-side only: no package imports this folder.
//
// One bridge serves one run. It owns a bounded recorder on the supervisor clock and the two
// sinks to pass to the supervisor (`onEvent`, `onResidencyEvent`). After the run, `finish` reads
// the trace, reconciles it, projects the owner counters and declassifies one export. It returns:
// - `json`: the declassified export (`declassify.ts`), for a harness to keep. Null if refused.
// - `summary`: a small declassified object of fixed codes and counts, for a result row.
//
// Cross-check with the owner: the operation ends in the trace must equal the operation ends
// that the supervisor telemetry counted, and each traced end carries one elapsed record.
//
// No false proof:
// - Evidence that the run did not supply is named in `unsupported`, from a fixed list. It is never
//   read as a pass, a zero or a measurement. For example, a composer that does not forward the
//   residency events leaves the residency sink empty while residency acted:
//   `residency-events-absent`.
// - `pass` needs a declassified, complete export with no finding and no failed rule. A rule that
//   is unavailable is listed, and never counts as passed.
//
// Worker side: `onWorkerRecord` takes one worker meter record (`worker-meter.ts`), and
// `ingestWorkerImage` the records of one meter image. A record becomes a `worker-op` record of
// author `worker`, at the time that the worker's own clock gave it, checked monotonic on that
// worker's clock only. It stays a claim: it proves no cause and no CPU. An invalid record or image
// is refused whole and counted, and a dropped worker record makes the evidence incomplete. A
// record passes the same field rule as an image record (`validWorkerRecord`). The cumulative
// counts saturate, and an overflow makes the evidence incomplete, never a refused summary.
//
// Owner evidence: `finish` reads the owner counters and the admission job records without
// trusting their shape, maps the job records to the run's ordinals, and gives both to the
// reconciliation (`OwnerEvidence`). The trace must hold what the owners counted, and each job
// takes its last confirmed phase and attempt from its owner record.
//
// Control: `blockedReader` takes one page at creation and never acknowledges it until `finish`,
// like a diagnostic reader that stopped. The recorder then keeps at most its caps and drops the
// rest; the sinks never wait, so the supervisor and its watchdog run as before.

import type { ResidencyEvent } from '../../packages/server/src/residency/manager-types.ts';
import type { SupervisorEvent } from '../../packages/server/src/supervisor/telemetry.ts';
import { FINDING_CODES, WORKER_OP_CODES } from './catalog.ts';
import { declassify, disclosureCount, exportRun, exportSpecs, type Schema } from './declassify.ts';
import {
  CROSS_RULES,
  projectIsolation,
  projectSupervisor,
  type Projection,
  type SupervisorProjection,
} from './projection.ts';
import { createRunNamespace, isPositiveId } from './namespace.ts';
import { ownerEvidence } from './owner.ts';
import { collect, createRecorder, type Recorder } from './recorder.ts';
import { reconcile, type Reconciliation } from './reconcile.ts';
import { residencySink, supervisorSink } from './sinks.ts';
import { decodeWorkerImage, validWorkerRecord } from './worker-meter.ts';

/** Evidence that a run did not supply. Each one is named, never read as a pass or a zero. */
export const UNSUPPORTED = [
  /** Residency acted, but its sink saw no event: the composer did not forward the option. */
  'residency-events-absent',
  /** No executor counters were given, so the isolation projection is absent. */
  'isolation-snapshot-absent',
  /** The trace holds no worker record: worker-side evidence is unavailable, not empty. */
  'worker-records-absent',
  /** No verified memory limit was given, so containment was not checked. */
  'memory-limit-unchecked',
  /** A retired worker had no outside high-water mark. */
  'memory-peak-unavailable',
  /** An operation had no elapsed time: its record was missing. */
  'elapsed-unavailable',
] as const;
export type Unsupported = (typeof UNSUPPORTED)[number];

export interface BridgeOptions {
  /** The worker slots of the run, for the projection rules. */
  readonly maxWorkers: number;
  /**
   * The supervisor clock, in milliseconds. It must be the clock that the supervisor uses:
   * `performance.now` for the production composer (`systemClock`), the manual clock in tests.
   */
  readonly clock?: () => number;
  /** Lower recorder caps, within the design limits. */
  readonly maxEvents?: number;
  readonly maxBytes?: number;
  /** The blocked reader control. */
  readonly blockedReader?: boolean;
}

export interface BridgeInput {
  /** `WorkbookSupervisor.counters()`. */
  readonly counters: unknown;
  /** `WorkbookSupervisor.records()`. */
  readonly records: unknown;
  /** The executor counters (`LinuxExecutor.snapshot()`), or undefined when absent. */
  readonly isolation?: unknown;
  /**
   * The worker memory limit that the release barrier verified, in bytes. Give it only when the
   * activation accepted the live proof of that profile.
   */
  readonly memoryLimitBytes?: number;
}

export interface BridgeSummary {
  readonly pass: boolean;
  readonly declassified: boolean;
  readonly complete: boolean;
  readonly findings: readonly string[];
  readonly failedRules: readonly string[];
  readonly unavailableRules: readonly string[];
  readonly unsupported: readonly Unsupported[];
  /** The status of each projection: `absent` when its input was not given. */
  readonly projections: {
    readonly isolation: ProjectionStatus;
    readonly supervisor: ProjectionStatus;
  };
  /** Counters that a projection found missing or saturated: unavailable, never zero. */
  readonly unavailableCounters: number;
  readonly records: number;
  readonly lostEvents: number;
  readonly refusedRecords: number;
  readonly peakRetainedBytes: number;
  readonly supervisorEvents: number;
  readonly residencyEvents: number;
  readonly unreadableEvents: number;
  readonly overflow: number;
  /** Operation ends in the trace, and in the supervisor counters (null when unreadable). */
  readonly operationsTraced: number;
  readonly operationsCounted: number | null;
  readonly elapsedRecords: number;
  readonly memoryPeakMaxBytes: number | null;
  /** Worker records kept, refused, and dropped by the worker meter; images refused whole. */
  readonly workerRecords: number;
  readonly workerRefused: number;
  readonly workerDropped: number;
  readonly workerImagesRefused: number;
  readonly workerElapsedMeasured: number;
  readonly workerElapsedUnavailable: number;
  /** Worker operations that a killed or lost operation interrupted: never complete evidence. */
  readonly workerInterrupted: number;
  readonly workerWorkUnits: number;
  readonly exportBytes: number;
}

/** One worker meter record, as the worker meter or a test-only control hook gives it. */
export interface WorkerMeterRecord {
  /** The supervisor's worker ordinal, when the receiver knows it: one clock per worker. */
  readonly worker?: number;
  readonly operation: number;
  readonly attempt: number;
  /** 1 start, 2 work, 3 complete, 4 refused, 5 cancel, 6 fail, 7 dropped. */
  readonly kind: number;
  /** Microseconds on the worker's own clock. */
  readonly tMicros: number;
  readonly value: number;
}

export const PROJECTION_STATUSES = ['complete', 'partial', 'refused', 'absent'] as const;
export type ProjectionStatus = (typeof PROJECTION_STATUSES)[number];

export interface BridgeResult {
  readonly summary: BridgeSummary;
  /** The declassified export, or null when declassification refused it. */
  readonly json: string | null;
  readonly reconciliation: Reconciliation;
}

export interface DiagnosticBridge {
  /** For `SupervisorOptions.onEvent`. Never throws and never waits. */
  readonly onEvent: (event: SupervisorEvent) => void;
  /** For `SupervisorOptions.onResidencyEvent`. Never throws and never waits. */
  readonly onResidencyEvent: (event: ResidencyEvent) => void;
  /** For a worker meter record. Never throws. False when refused. */
  readonly onWorkerRecord: (record: WorkerMeterRecord) => boolean;
  /** For one worker meter image. Never throws. False when refused whole. */
  readonly ingestWorkerImage: (bytes: unknown, worker?: number) => boolean;
  readonly recorder: Recorder;
  /** Reads, checks and releases the run. Call once, after the supervisor closed. */
  finish(input: BridgeInput): BridgeResult;
}

const count: Schema = { t: 'count' };
const codeList = (codes: readonly string[], cap: number): Schema => ({
  t: 'list',
  cap,
  of: { t: 'code', codes },
});

/** The closed schema of a summary. Rule ids are the ids of the specs of this run. */
function summarySchema(ruleIds: readonly string[]): Schema {
  return {
    t: 'object',
    fields: {
      pass: { t: 'bool' },
      declassified: { t: 'bool' },
      complete: { t: 'bool' },
      findings: codeList(FINDING_CODES, FINDING_CODES.length),
      failedRules: codeList(ruleIds, ruleIds.length),
      unavailableRules: codeList(ruleIds, ruleIds.length),
      unsupported: codeList(UNSUPPORTED, UNSUPPORTED.length),
      projections: {
        t: 'object',
        fields: {
          isolation: { t: 'code', codes: PROJECTION_STATUSES },
          supervisor: { t: 'code', codes: PROJECTION_STATUSES },
        },
      },
      unavailableCounters: count,
      records: count,
      lostEvents: count,
      refusedRecords: count,
      peakRetainedBytes: count,
      supervisorEvents: count,
      residencyEvents: count,
      unreadableEvents: count,
      overflow: count,
      operationsTraced: count,
      operationsCounted: { t: 'nullable', of: count },
      elapsedRecords: count,
      memoryPeakMaxBytes: { t: 'nullable', of: count },
      workerRecords: count,
      workerRefused: count,
      workerDropped: count,
      workerImagesRefused: count,
      workerElapsedMeasured: count,
      workerElapsedUnavailable: count,
      workerInterrupted: count,
      workerWorkUnits: count,
      exportBytes: count,
    },
  };
}

/** The rule results of the projections, by outcome. */
function ruleOutcomes(
  isolation: Projection | null,
  supervisor: SupervisorProjection | null
): { failed: string[]; unavailable: string[] } {
  const results = [
    ...(isolation === null || isolation.status === 'refused' ? [] : isolation.rules),
    ...(supervisor === null || supervisor.status === 'refused'
      ? []
      : [
          ...Object.values(supervisor.parts).flatMap((p) =>
            p.status === 'refused' ? [] : p.rules
          ),
          ...supervisor.cross,
        ]),
  ];
  return {
    failed: [...new Set(results.filter((r) => r.outcome === 'fail').map((r) => r.id))],
    unavailable: [...new Set(results.filter((r) => r.outcome === 'unavailable').map((r) => r.id))],
  };
}

/** The ids of every rule that the projections of `maxWorkers` slots can report. */
function allRuleIds(maxWorkers: number): string[] {
  const specs = exportSpecs(maxWorkers);
  const ids = [
    ...specs.isolation.rules.map((r) => r.id),
    ...Object.values(specs.isolation.lists).flatMap((l) => l.rules.map((r) => r.id)),
    ...Object.values(specs.supervisor).flatMap((s) => [
      ...s.rules.map((r) => r.id),
      ...Object.values(s.lists).flatMap((l) => l.rules.map((r) => r.id)),
    ]),
    ...CROSS_RULES.map((r) => r.id),
  ];
  return [...new Set(ids)];
}

/** The missing or saturated counters of the projections. */
function unavailableCounters(
  isolation: Projection | null,
  supervisor: SupervisorProjection | null
): number {
  const parts: Projection[] = [
    ...(isolation === null ? [] : [isolation]),
    ...(supervisor === null || supervisor.status === 'refused'
      ? []
      : Object.values(supervisor.parts)),
  ];
  return parts.reduce((n, p) => n + (p.status === 'refused' ? 0 : p.problems.length), 0);
}

const isCount = (v: unknown): v is number =>
  typeof v === 'number' && Number.isSafeInteger(v) && v >= 0;

/** Reads a residency counter without trusting the shape. */
function residencyActions(counters: unknown): number | null {
  try {
    const actions = (counters as { residency?: { actions?: unknown } } | null)?.residency?.actions;
    return isCount(actions) ? actions : null;
  } catch {
    return null;
  }
}

/** The operation ends that the supervisor telemetry counted, or null when unreadable. */
function operationEnds(counters: unknown): number | null {
  try {
    const ends = (counters as { supervisor?: { operationEnds?: unknown } } | null)?.supervisor
      ?.operationEnds;
    if (ends === null || typeof ends !== 'object') return null;
    let total = 0;
    for (const v of Object.values(ends)) {
      if (!isCount(v)) return null;
      total += v;
    }
    return Number.isSafeInteger(total) ? total : null;
  } catch {
    return null;
  }
}

/** Read a saved summary through the same closed schema that the recorder used. */
export function readBridgeSummary(value: unknown, maxWorkers: number): BridgeSummary | null {
  const checked = declassify(summarySchema(allRuleIds(maxWorkers)), value);
  return checked.ok ? (JSON.parse(checked.json) as BridgeSummary) : null;
}

export function createDiagnosticBridge(options: BridgeOptions): DiagnosticBridge {
  const maxWorkers = options.maxWorkers;
  if (!Number.isSafeInteger(maxWorkers) || maxWorkers < 1)
    throw new TypeError('maxWorkers must be a positive safe integer');
  const clock = options.clock ?? (() => performance.now());
  // The client and harness clocks read their own source. The worker clock gives the time of the
  // worker record being written, from the worker's own clock, and nothing else: any other read
  // of it is unavailable. The reconciliation never subtracts times on two clocks.
  const own = (): number => performance.now();
  let workerTime: number | null = null;
  const workerClock = (): number => workerTime ?? Number.NaN;
  // The bridge keeps the namespace to map the owner job records to the trace's ordinals.
  const namespace = createRunNamespace();
  const recorder = createRecorder({
    namespace,
    clocks: { supervisor: clock, worker: workerClock, client: own, harness: own },
    ...(options.maxEvents === undefined ? {} : { maxEvents: options.maxEvents }),
    ...(options.maxBytes === undefined ? {} : { maxBytes: options.maxBytes }),
  });
  if (options.blockedReader === true) recorder.readPage();
  const sup = supervisorSink<SupervisorEvent>(recorder);
  const res = residencySink<ResidencyEvent>(recorder);
  let finished: BridgeResult | null = null;
  // `listed`: drops that a `dropped` record names. `unlisted`: drops that only an image header
  // counts. The reconciliation finds the listed ones itself.
  const worker = { records: 0, refused: 0, listed: 0, unlisted: 0, imagesRefused: 0 };
  // A cumulative count saturates at the largest safe integer. An overflow is a finding.
  let overflowed = false;
  const add = (a: number, b: number): number => {
    if (a > Number.MAX_SAFE_INTEGER - b) {
      overflowed = true;
      return Number.MAX_SAFE_INTEGER;
    }
    return a + b;
  };

  const onWorkerRecord = (r: WorkerMeterRecord): boolean => {
    try {
      // Each field is read once.
      const kind = r.kind;
      const operation = r.operation;
      const attempt = r.attempt;
      const tMicros = r.tMicros;
      const value = r.value;
      const from = r.worker;
      const code = isCount(kind) ? WORKER_OP_CODES[kind - 1] : undefined;
      if (
        code === undefined ||
        !validWorkerRecord(kind, operation, attempt, tMicros, value) ||
        (from !== undefined && !isPositiveId(from))
      ) {
        worker.refused += 1;
        recorder.record({ author: 'harness', kind: 'refuse', code: null });
        return false;
      }
      if (code === 'dropped') worker.listed = add(worker.listed, value);
      workerTime = tMicros / 1000;
      const result = recorder.record({
        author: 'worker',
        kind: 'worker-op',
        code,
        operation,
        attempt,
        ...(from === undefined ? {} : { worker: from }),
        value,
      });
      if (result.ok) worker.records += 1;
      else worker.refused += 1;
      return result.ok;
    } catch {
      worker.refused += 1;
      return false;
    } finally {
      workerTime = null;
    }
  };

  const ingestWorkerImage = (bytes: unknown, from?: number): boolean => {
    const decoded = decodeWorkerImage(bytes);
    if (!decoded.ok) {
      worker.imagesRefused += 1;
      return false;
    }
    // The image header counts every record that the meter dropped, also those without a
    // `dropped` record of their operation.
    let listed = 0;
    for (const r of decoded.records) if (r.kind === 7) listed = add(listed, r.value);
    worker.unlisted = add(worker.unlisted, Math.max(0, decoded.dropped - listed));
    let ok = true;
    for (const r of decoded.records)
      ok = onWorkerRecord(from === undefined ? r : { ...r, worker: from }) && ok;
    return ok;
  };

  const finish = (input: BridgeInput): BridgeResult => {
    if (finished !== null) return finished;
    const trace = collect(recorder);
    const peakRetainedBytes = recorder.stats().peakRetainedBytes;
    // Map the owner records before the recorder closes and forgets the namespace.
    const owner = ownerEvidence(input.counters, input.records, namespace);
    recorder.close();
    const workerDropped = add(worker.listed, worker.unlisted);
    const limit = input.memoryLimitBytes;
    const reconciliation = reconcile(trace, {
      ...(limit === undefined ? {} : { memoryLimitBytes: limit }),
      workerImagesRefused: worker.imagesRefused,
      workerDropped: worker.unlisted,
      countOverflow: overflowed,
      owner,
    });
    const isolation =
      input.isolation === undefined ? null : projectIsolation(input.isolation, { maxWorkers });
    const supervisor = projectSupervisor(input.counters, input.records, { maxWorkers });
    const s = sup.stats();
    const r = res.stats();
    const sinks = {
      events: s.events + r.events,
      unreadable: s.unreadable + r.unreadable,
      overflow: s.overflow + r.overflow,
    };
    const exported = exportRun(exportSpecs(maxWorkers), {
      reconciliation,
      loss: trace.loss,
      isolation,
      supervisor,
      sinks,
    });
    const complete = exported.ok && (JSON.parse(exported.json) as { complete: boolean }).complete;
    const totals = reconciliation.totals;
    const unsupported: Unsupported[] = [];
    const actions = residencyActions(input.counters);
    if (actions !== null && actions > 0 && r.events === 0)
      unsupported.push('residency-events-absent');
    if (isolation === null) unsupported.push('isolation-snapshot-absent');
    if (totals.workerRecords === 0) unsupported.push('worker-records-absent');
    if (limit === undefined) unsupported.push('memory-limit-unchecked');
    if (totals.peaksUnavailable > 0) unsupported.push('memory-peak-unavailable');
    if (totals.elapsedUnavailable > 0) unsupported.push('elapsed-unavailable');
    const rules = ruleOutcomes(isolation, supervisor);
    const findings = [...new Set(reconciliation.findings.map((f) => f.code))];
    const operationsTraced = trace.events.filter((e) => e.kind === 'operation-end').length;
    const operationsCounted = operationEnds(input.counters);
    const elapsedRecords = trace.events.filter((e) => e.kind === 'elapsed').length;
    const summary = {
      pass:
        exported.ok &&
        complete &&
        findings.length === 0 &&
        reconciliation.moreFindings === 0 &&
        rules.failed.length === 0 &&
        operationsCounted === operationsTraced &&
        elapsedRecords === operationsTraced,
      declassified: exported.ok,
      complete,
      findings,
      failedRules: rules.failed,
      unavailableRules: rules.unavailable,
      unsupported,
      projections: {
        isolation: isolation === null ? 'absent' : isolation.status,
        supervisor: supervisor.status,
      },
      unavailableCounters: unavailableCounters(isolation, supervisor),
      records: trace.events.length,
      lostEvents: trace.loss.events,
      refusedRecords: trace.loss.refused,
      peakRetainedBytes,
      supervisorEvents: s.events,
      residencyEvents: r.events,
      unreadableEvents: sinks.unreadable,
      overflow: sinks.overflow,
      operationsTraced,
      operationsCounted,
      elapsedRecords,
      memoryPeakMaxBytes: totals.memoryPeakMaxBytes,
      workerRecords: worker.records,
      workerRefused: worker.refused,
      workerDropped,
      workerImagesRefused: worker.imagesRefused,
      workerElapsedMeasured: totals.workerElapsedMeasured,
      workerElapsedUnavailable: totals.workerElapsedUnavailable,
      workerInterrupted: totals.workerInterrupted,
      workerWorkUnits: totals.workerWorkUnits,
      exportBytes: exported.ok ? exported.bytes : 0,
    };
    // The summary passes the same closed declassification as the export.
    const checked = declassify(summarySchema(allRuleIds(maxWorkers)), summary);
    if (!checked.ok) throw new Error(`summary refused: ${checked.reason}`);
    finished = Object.freeze({
      summary: Object.freeze(JSON.parse(checked.json) as BridgeSummary),
      json: exported.ok ? exported.json : null,
      reconciliation,
    });
    return finished;
  };

  return {
    onEvent: sup.sink,
    onResidencyEvent: res.sink,
    onWorkerRecord,
    ingestWorkerImage,
    recorder,
    finish,
  };
}

/** The planted-secret check of a bridge result: zero means no disclosure in either output. */
export function bridgeDisclosure(
  result: BridgeResult,
  secrets: Parameters<typeof disclosureCount>[1]
): number {
  return (
    disclosureCount(JSON.stringify(result.summary), secrets) +
    (result.json === null ? 0 : disclosureCount(result.json, secrets))
  );
}
