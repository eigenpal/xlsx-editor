// The evidence and verdicts of the formula benchmark study (workbook-formulas task 7.1, design
// D6, "Target"; server-workbook-calculation validation.md, "Checks to add before release":
// cgroup values read from outside the worker group). Development-only. ECMA-376 is silent on
// server resources and timings.
//
// A study pass records: the executor preflight; the worker group limits, read from outside
// while the worker lives; for each workload, the closed-form size, units and results of the
// table, the counts that the worker's work check bound, the raw wall time of the measured
// operation and the worker group `cpu.stat` before and after it; the memory peak; the supervisor
// close report; the worker meter totals of the executor; and the cleanup. Each workload also has
// a slowdown window: `repeats` timed operations between two `cpu.stat` readings. The repeats
// start with the CPU of the normal timed operation. A short normal window can grow once.
// Both passes use the final repeat count, and every repeat contributes to the ratio.
// The evidence lists the passes in `CASE_IDS` order, and its saved verdicts must equal the
// verdicts that this module computes again. This module checks those records and derives three
// verdicts:
// - `work`: every workload ran at the closed-form size, its work check bound exactly the
//   closed-form units and results, and the result digest of the timed operation is the same in
//   every pass.
// - `slowdown`: every operation and window stays within the kernel quota bound of its pass, the
//   counters only grow, and every window long enough to judge shows throttling and a wall-time
//   ratio of at least `minSlowdownRatio`. At least one workload is judged.
// - `calibration`: every timed unit of the normal pass stays within `calibrationMs`.
// Every comparison uses the raw integers; a rounded value is for display only. A missing value
// is a gap, never a zero. A gap without a case fails the whole study. The worker gate time and
// the supervisor wall time come from two clocks with different origins: only their durations are
// compared, and the gate time must be positive and fit in the wall time, with one microsecond of
// margin for the rounding of the two clocks (`CLOCK_MARGIN_MICROS`).
import { parseFlatKeyed } from '../../../packages/server/src/isolation/cgroup';
import { PIN_FORMATS, type StudyPins } from '../../server-isolation/study-envelope';
import { own, rec } from '../../server-limits/json';
import { CASE_IDS, type CaseId } from './cases';
import { BENCH_PROFILE, PROFILE_ID, canonicalJson, profileSha256 } from './profile';
import { BENCH_WORKLOADS } from './workload-table';
import type { Workload, WorkloadSize } from './workload-types';

export const EVIDENCE_SCHEMA = 'calc-graph-evidence/2';
export const MAX_PASS_SAMPLES = 16;

/**
 * The rounding margin between the two clocks of a duration. The gate meter floors each time to a
 * whole microsecond, so a gate duration can be at most 1 µs above the true duration; the
 * supervisor rounds its wall time up.
 */
export const CLOCK_MARGIN_MICROS = 1;

/**
 * Estimate the repeats from the CPU time of one operation, then from all repeats so far.
 * Keep the work already measured. The initial estimate and the extension share one cap.
 */
export function windowRepeats(usageMicros: number, measured = 1): number {
  if (!Number.isSafeInteger(usageMicros) || usageMicros <= 0) return measured;
  const n = Math.ceil((BENCH_PROFILE.windowUsageMicros * measured) / usageMicros);
  return Math.min(BENCH_PROFILE.maxRepeats, Math.max(measured, n));
}

/**
 * The worker meter totals of one pass: the executor counts (`workerMeterCounts`) and the records
 * that the pass bound to its operations. Every record must be bound, with no drop and no error.
 */
export interface MeterTotals {
  readonly accepted: number;
  readonly dropped: number;
  readonly callbackErrors: number;
  readonly recorded: number;
}

/** The worker group `cpu.stat` counters that a verdict reads. */
export interface CpuStat {
  readonly usageMicros: number;
  readonly periods: number;
  readonly throttled: number;
  readonly throttledMicros: number;
}

const CPU_KEYS = ['usage_usec', 'nr_periods', 'nr_throttled', 'throttled_usec'] as const;

/** Parse `cpu.stat` text. Null when a counter is missing or malformed. */
export function parseCpuStat(text: string): CpuStat | null {
  const st = parseFlatKeyed(text, CPU_KEYS);
  if (st === null) return null;
  return {
    usageMicros: st.usage_usec,
    periods: st.nr_periods,
    throttled: st.nr_throttled,
    throttledMicros: st.throttled_usec,
  };
}

/** The counts that a work check bound: in the evidence, the closed form and the worker report. */
export interface WorkCounts {
  readonly size: number;
  readonly units: number;
  readonly results: number;
}

/** The counts and the result digest that a worker's verify operation reported. */
export interface ReportedWork extends WorkCounts {
  readonly digest: number;
}

/** A slowdown window: `repeats` timed operations between two outside `cpu.stat` readings. */
export interface WindowSample {
  readonly repeats: number;
  /** Only an extended normal window has this reading, taken after its initial repeats. */
  readonly atEstimate?: CpuStat;
  /** The sum of the supervisor wall times of the repeats. */
  readonly wallMicros: number;
  readonly before: CpuStat | null;
  readonly after: CpuStat | null;
  /** The confirm operation found the bound summary on the last result. */
  readonly confirmed: boolean;
}

/** The worker group `memory.events` counters of a pass. */
export interface MemoryEventCounts {
  readonly oom: number;
  readonly oomKill: number;
  readonly max: number;
}

export interface OpSample {
  readonly workload: string;
  readonly cap: string;
  /** The closed-form counts of the table at the size of the pass. */
  readonly expected: WorkCounts;
  /** The counts that the worker's verify operation reported, or null. */
  readonly reported: ReportedWork | null;
  /** Supervisor monotonic time from submit to the end of the measured operation. */
  readonly wallMicros: number;
  /** The gate times of the measured operation, from its start to its end record, or null. */
  readonly workerMicros: number | null;
  readonly before: CpuStat | null;
  readonly after: CpuStat | null;
  /** The verify operation of the workload completed. */
  readonly verified: boolean;
  /** The slowdown window of the workload, or null when the pass stopped before it. */
  readonly window: WindowSample | null;
}

/** Raw kernel text of the worker group, read from outside while the worker is live. */
export interface WorkerLimitsText {
  readonly memoryMax: string;
  readonly swapMax: string;
  readonly cpuMax: string;
  readonly pidsMax: string;
}

/** `executor.open()` of the pass: the controllers it found and its reap of the namespace. */
export interface PassPreflight {
  readonly controllers: readonly string[];
  readonly reaped: string;
}

export interface PassRecord {
  readonly case: CaseId;
  readonly size: WorkloadSize;
  readonly preflight: PassPreflight | null;
  readonly limits: WorkerLimitsText | null;
  readonly samples: readonly OpSample[];
  /** The first operation that did not complete, or null. */
  readonly stopped: { readonly workload: string; readonly op: string } | null;
  readonly memoryPeakBytes: number | null;
  /** `memory.events` before the first and after the last operation, read from outside. */
  readonly memoryEvents: {
    readonly before: MemoryEventCounts | null;
    readonly after: MemoryEventCounts | null;
  };
  /** The pass saw one worker group throughout. */
  readonly groupStable: boolean;
  /** The worker meter totals of the pass, or null when the executor gave none. */
  readonly meter: MeterTotals | null;
  /** The supervisor close report. */
  readonly supervisorClose: Readonly<Record<string, number>> | null;
  /** `executor.close()` of the pass. */
  readonly reap: string;
  /** Worker groups left after the close, read from outside. */
  readonly workerGroupsLeft: number | null;
  readonly storeRemoved: boolean;
}

export type GapCode =
  | 'schema-mismatch'
  | 'profile-mismatch'
  | 'pins-mismatch'
  | 'pass-missing'
  | 'pass-repeated'
  | 'pass-unknown'
  | 'pass-stopped'
  | 'size-mismatch'
  | 'preflight-failed'
  | 'limits-unread'
  | 'limits-mismatch'
  | 'samples-mismatch'
  | 'double-workload'
  | 'sample-unread'
  | 'work-unverified'
  | 'work-unbound'
  | 'meter-incomplete'
  | 'repeats-mismatch'
  | 'pass-order'
  | 'verdict-mismatch'
  | 'answer-mismatch'
  | 'window-invalid'
  | 'group-changed'
  | 'memory-events'
  | 'wall-invalid'
  | 'cpu-zero'
  | 'counter-regression'
  | 'quota-exceeded'
  | 'memory-unread'
  | 'memory-exceeded'
  | 'supervisor-unclean'
  | 'cleanup-failed'
  | 'not-throttled'
  | 'slowdown-unjudged'
  | 'ratio-low'
  | 'calibration-over'
  | 'calibration-absent';

export interface Gap {
  readonly code: GapCode;
  readonly case?: CaseId;
  /** A workload id of the table, or a field name of this module. */
  readonly field?: string;
}

/** The fixed workload ids of the profile, in order, without their descriptors. */
export const profileWorkloads = (): string[] =>
  BENCH_PROFILE.workloads.map((w) => w.split(':')[0]!);

const isCount = (v: unknown): v is number =>
  typeof v === 'number' && Number.isSafeInteger(v) && v >= 0;

interface Delta {
  readonly usage: number;
  readonly periods: number;
  readonly throttled: number;
  readonly throttledMicros: number;
}

/** The counter deltas between two readings. Null when a reading is missing. */
function delta(s: {
  readonly before: CpuStat | null;
  readonly after: CpuStat | null;
}): Delta | null {
  if (!s.before || !s.after) return null;
  return {
    usage: s.after.usageMicros - s.before.usageMicros,
    periods: s.after.periods - s.before.periods,
    throttled: s.after.throttled - s.before.throttled,
    throttledMicros: s.after.throttledMicros - s.before.throttledMicros,
  };
}

/** True when no counter of `b` is below the counter of `a`. */
const grows = (a: CpuStat, b: CpuStat): boolean =>
  b.usageMicros >= a.usageMicros &&
  b.periods >= a.periods &&
  b.throttled >= a.throttled &&
  b.throttledMicros >= a.throttledMicros;

/** A delta that the kernel can show: no counter goes back, throttled periods within periods. */
const deltaValid = (d: Delta): boolean =>
  d.usage >= 0 &&
  d.periods >= 0 &&
  d.throttled >= 0 &&
  d.throttledMicros >= 0 &&
  d.throttled <= d.periods;

/** The readings of a pass in time order. Every one must not be below the one before it. */
function readingsGrow(samples: readonly OpSample[]): boolean {
  const seq: CpuStat[] = [];
  for (const s of samples)
    for (const r of [s.before, s.after, s.window?.before, s.window?.atEstimate, s.window?.after])
      if (r) seq.push(r);
  return seq.every((r, i) => i === 0 || grows(seq[i - 1]!, r));
}

/** The limits text that the worker group of a pass must show. */
export function expectedLimits(id: CaseId): WorkerLimitsText {
  const w = BENCH_PROFILE.worker;
  return {
    memoryMax: String(w.memoryMaxBytes),
    swapMax: String(w.swapMaxBytes),
    cpuMax: `${BENCH_PROFILE.passes[id].cpuQuotaMicros} ${BENCH_PROFILE.cpuPeriodMicros}`,
    pidsMax: String(w.pidsMax),
  };
}

/** The closed-form counts of a workload at a size of a pass. */
export function expectedCounts(w: Workload, size: WorkloadSize): WorkCounts {
  const n = w.sizeOf(size);
  return { size: n, units: w.unitsAt(n), results: w.resultsAt(n) };
}

const sameCounts = (a: WorkCounts | null, b: WorkCounts): boolean =>
  a !== null && a.size === b.size && a.units === b.units && a.results === b.results;

const MEMORY_KEYS = ['oom', 'oom_kill', 'max'] as const;

/** Parse `memory.events` text. Null when a counter is missing or malformed. */
export function parseMemoryEvents(text: string): MemoryEventCounts | null {
  const st = parseFlatKeyed(text, MEMORY_KEYS);
  return st === null ? null : { oom: st.oom, oomKill: st.oom_kill, max: st.max };
}

/** The supervisor close report fields that a clean close shows as zero. */
const CLOSE_ZERO = [
  'jobsCancelled',
  'unverifiedCleanups',
  'sessionsRetained',
  'retainedStorageBytes',
  'heldSlots',
] as const;

/** True when the supervisor close kept nothing: every count of `CLOSE_ZERO` is 0. */
export function supervisorClean(close: Readonly<Record<string, unknown>> | null): boolean {
  return (
    close !== null &&
    isCount(close.residents) &&
    close.residents <= 1 &&
    CLOSE_ZERO.every((k) => close[k] === 0)
  );
}

export interface PassOptions {
  /** A controlled study: size `caps`, no double, at the profile table. */
  readonly live: boolean;
  readonly table?: readonly Workload[];
}

// The worker timestamps use a different clock. Only durations can be compared.
export function validMeasurement(wall: number, worker: number | null): boolean {
  return (
    isCount(wall) &&
    wall > 0 &&
    isCount(worker) &&
    worker > 0 &&
    worker <= wall + CLOCK_MARGIN_MICROS
  );
}

/** Check one pass. Every comparison uses the raw integers. */
export function checkPass(pass: PassRecord, options: PassOptions): Gap[] {
  const table = options.table ?? BENCH_WORKLOADS;
  const gaps: Gap[] = [];
  const id = pass.case;
  const gap = (code: GapCode, field?: string) =>
    gaps.push(field === undefined ? { code, case: id } : { code, case: id, field });
  if (options.live && pass.size !== 'caps') gap('size-mismatch', 'size');
  if (
    pass.preflight === null ||
    pass.preflight.reaped !== 'clean' ||
    !['cpu', 'memory', 'pids'].every((c) => pass.preflight!.controllers.includes(c))
  )
    gap('preflight-failed');
  if (pass.limits === null) gap('limits-unread');
  else {
    const want = expectedLimits(id);
    for (const k of Object.keys(want) as (keyof WorkerLimitsText)[])
      if (pass.limits[k] !== want[k]) gap('limits-mismatch', k);
  }
  if (pass.stopped !== null) gap('pass-stopped');
  if (!pass.groupStable) gap('group-changed');
  const m = pass.meter;
  // Each workload has four operations plus the window repeats. Only verify also
  // emits four work counts. Two equal totals can still omit a complete operation.
  const expectedRecords = pass.samples
    .slice(0, MAX_PASS_SAMPLES)
    .reduce((total, sample) => total + 12 + 2 * (sample.window?.repeats ?? 0), 0);
  if (
    m === null ||
    m.dropped !== 0 ||
    m.callbackErrors !== 0 ||
    m.accepted !== m.recorded ||
    m.recorded !== expectedRecords
  )
    gap('meter-incomplete');
  const ev = pass.memoryEvents;
  if (
    ev.before === null ||
    ev.after === null ||
    ev.after.oom !== ev.before.oom ||
    ev.after.oomKill !== ev.before.oomKill ||
    ev.after.max < ev.before.max
  )
    gap('memory-events');
  if (!readingsGrow(pass.samples)) gap('counter-regression', 'sequence');
  const ids = table.map((w) => w.id);
  if (pass.samples.length !== ids.length || pass.samples.some((s, i) => s.workload !== ids[i]))
    gap('samples-mismatch');
  if (options.live && table.some((w) => w.double)) gap('double-workload');
  const quota = BENCH_PROFILE.passes[id].cpuQuotaMicros;
  for (const s of pass.samples.slice(0, MAX_PASS_SAMPLES)) {
    const w = table.find((x) => x.id === s.workload);
    const field = w ? w.id : 'workload';
    if (!s.verified) gap('work-unverified', field);
    const want = w ? expectedCounts(w, pass.size) : null;
    if (
      !w ||
      s.cap !== w.cap ||
      want === null ||
      !sameCounts(s.expected, want) ||
      !sameCounts(s.reported, want)
    )
      gap('work-unbound', field);
    if (!validMeasurement(s.wallMicros, s.workerMicros)) gap('wall-invalid', field);
    cpuGaps(s, field, quota, gap);
    // Reconstruct both counts. A short window cannot skip its extension, and the second
    // pass cannot choose a different count. Check the quota on each side of the reading.
    const used = delta(s);
    const win = s.window;
    if (win?.atEstimate) {
      if (id !== 'normal') gap('repeats-mismatch', field);
      cpuGaps({ before: win.before, after: win.atEstimate }, field, quota, gap);
      cpuGaps({ before: win.atEstimate, after: win.after }, field, quota, gap);
    }
    if (id === 'normal' && win && used && deltaValid(used) && used.usage > 0) {
      const first = windowRepeats(used.usage);
      const span = delta({ before: win.before, after: win.atEstimate ?? win.after });
      const count = span ? windowRepeats(span.usage, first) : first;
      if (win.repeats !== count || count > first !== (win.atEstimate !== undefined))
        gap('repeats-mismatch', field);
    }
    if (
      win === null ||
      !win.confirmed ||
      !isCount(win.repeats) ||
      win.repeats < 1 ||
      win.repeats > BENCH_PROFILE.maxRepeats ||
      !isCount(win.wallMicros) ||
      win.wallMicros < win.repeats
    )
      gap('window-invalid', field);
    if (win !== null) cpuGaps(win, `${field}/window`, quota, gap);
  }
  if (pass.memoryPeakBytes === null) gap('memory-unread');
  else if (pass.memoryPeakBytes === 0 || pass.memoryPeakBytes > BENCH_PROFILE.worker.memoryMaxBytes)
    gap('memory-exceeded');
  if (!supervisorClean(pass.supervisorClose)) gap('supervisor-unclean');
  if (pass.reap !== 'clean' || pass.workerGroupsLeft !== 0 || !pass.storeRemoved)
    gap('cleanup-failed');
  return gaps;
}

/**
 * The CPU gaps of one span: missing readings, regression, zero use, and the quota bound. A short
 * span can end in the period where it started: zero periods with positive use within one quota
 * is valid.
 */
function cpuGaps(
  span: { readonly before: CpuStat | null; readonly after: CpuStat | null },
  field: string,
  quota: number,
  gap: (code: GapCode, field?: string) => void
): void {
  const d = delta(span);
  if (d === null) return gap('sample-unread', field);
  if (!deltaValid(d)) return gap('counter-regression', field);
  if (d.usage === 0) gap('cpu-zero', field);
  // The kernel bound of a quota: at most one quota per period, plus one partial period.
  if (d.usage > quota * (d.periods + 1)) gap('quota-exceeded', field);
}

export interface Ratio {
  readonly workload: string;
  /** Slowdown wall time over normal wall time, to three decimals for display, or null. */
  readonly ratio: number | null;
}

/**
 * The slowdown verdict per workload, on the windows. Both windows must have the same repeats. A
 * workload is judged when its normal window used at least `judgeUsageMicros` of CPU: under a
 * quarter quota it then spans several periods. A judged workload needs throttled periods and a
 * positive throttled time in the slowdown window, and `slow >= minSlowdownRatio * normal` in raw
 * microseconds. At least one workload must be judged.
 */
export function slowdownRatios(
  normal: PassRecord,
  slow: PassRecord
): { ratios: Ratio[]; gaps: Gap[] } {
  const ratios: Ratio[] = [];
  const gaps: Gap[] = [];
  const gap = (code: GapCode, field?: string) =>
    gaps.push(
      field === undefined ? { code, case: 'slowdown-4x' } : { code, case: 'slowdown-4x', field }
    );
  let judged = 0;
  for (const id of profileWorkloads()) {
    const n = normal.samples.find((x) => x.workload === id)?.window ?? null;
    const s = slow.samples.find((x) => x.workload === id)?.window ?? null;
    const dn = n ? delta(n) : null;
    const ds = s ? delta(s) : null;
    if (
      !n ||
      !s ||
      !dn ||
      !ds ||
      !deltaValid(dn) ||
      !deltaValid(ds) ||
      n.repeats !== s.repeats ||
      !isCount(n.wallMicros) ||
      !isCount(s.wallMicros) ||
      n.wallMicros === 0
    ) {
      ratios.push({ workload: id, ratio: null });
      gap('window-invalid', id);
      continue;
    }
    const ratio = Math.round((s.wallMicros / n.wallMicros) * 1000) / 1000;
    ratios.push({ workload: id, ratio });
    if (dn.usage < BENCH_PROFILE.judgeUsageMicros) continue;
    judged++;
    if (ds.throttled < 1 || ds.throttledMicros < 1) gap('not-throttled', id);
    if (s.wallMicros < BENCH_PROFILE.minSlowdownRatio * n.wallMicros) gap('ratio-low', id);
  }
  if (judged === 0) gap('slowdown-unjudged');
  return { ratios, gaps };
}

/**
 * The calibration verdict of design D6, on the normal pass: every workload of the profile has a
 * timed unit within `calibrationMs`, compared in raw microseconds. `micros` is the slowest one.
 */
export function calibration(normal: PassRecord): {
  verdict: 'within' | 'over' | 'absent';
  micros: number | null;
} {
  const walls = profileWorkloads().map(
    (id) => normal.samples.find((x) => x.workload === id)?.wallMicros
  );
  if (!walls.every((w) => isCount(w) && w > 0)) return { verdict: 'absent', micros: null };
  const micros = Math.max(...(walls as number[]));
  return { verdict: micros <= BENCH_PROFILE.calibrationMs * 1000 ? 'within' : 'over', micros };
}

export interface BenchCheck {
  readonly accepted: boolean;
  readonly work: boolean;
  readonly slowdown: boolean;
  readonly calibration: {
    readonly verdict: 'within' | 'over' | 'absent';
    readonly micros: number | null;
  };
  readonly ratios: readonly Ratio[];
  readonly gaps: readonly Gap[];
}

/** Exactly the six pins of a study, each in its format. */
export function pinsComplete(pins: unknown): pins is StudyPins {
  const r = rec(pins);
  const names = Object.keys(PIN_FORMATS) as (keyof StudyPins)[];
  return (
    r !== null &&
    Object.keys(r).length === names.length &&
    names.every((k) => typeof own(r, k) === 'string' && PIN_FORMATS[k].test(own(r, k) as string))
  );
}

/**
 * Check a parsed evidence file against the pins of its run: `evaluateBenchEvidence`, and the
 * saved `verdicts` of the file equal to that result. `accepted` needs zero gaps.
 */
export function checkBenchEvidence(value: unknown, expectedPins: unknown): BenchCheck {
  const check = evaluateBenchEvidence(value, expectedPins);
  const saved = own(rec(value), 'verdicts');
  let same = false;
  try {
    same = saved !== undefined && canonicalJson(saved) === canonicalJson(check);
  } catch {
    same = false;
  }
  if (same) return check;
  return {
    ...check,
    accepted: false,
    gaps: [...check.gaps, { code: 'verdict-mismatch', field: 'verdicts' }],
  };
}

/**
 * The verdicts of a parsed evidence file, computed from its passes. A saved `verdicts` field is
 * not read. `accepted` needs zero gaps.
 */
export function evaluateBenchEvidence(value: unknown, expectedPins: unknown): BenchCheck {
  const gaps: Gap[] = [];
  const top = rec(value);
  if (own(top, 'schema') !== EVIDENCE_SCHEMA) gaps.push({ code: 'schema-mismatch' });
  const profile = rec(own(top, 'profile'));
  if (
    profile === null ||
    Object.keys(profile).length !== 2 ||
    own(profile, 'id') !== PROFILE_ID ||
    own(profile, 'sha256') !== profileSha256()
  )
    gaps.push({ code: 'profile-mismatch' });
  const pins = rec(own(top, 'pins'));
  const want = rec(expectedPins);
  if (
    !pinsComplete(pins) ||
    !pinsComplete(want) ||
    (Object.keys(PIN_FORMATS) as (keyof StudyPins)[]).some((k) => pins[k] !== want[k])
  )
    gaps.push({ code: 'pins-mismatch' });
  const list = own(top, 'passes');
  const passes = new Map<CaseId, PassRecord>();
  if (!Array.isArray(list) || list.length > CASE_IDS.length)
    gaps.push({ code: 'schema-mismatch', field: 'passes' });
  const order: string[] = [];
  for (const raw of Array.isArray(list) ? list.slice(0, CASE_IDS.length + 1) : []) {
    const id = own(rec(raw), 'case');
    if (typeof id === 'string') order.push(id);
    if (typeof id !== 'string' || !(CASE_IDS as readonly string[]).includes(id)) {
      gaps.push({ code: 'pass-unknown' });
      continue;
    }
    if (passes.has(id as CaseId)) gaps.push({ code: 'pass-repeated', case: id as CaseId });
    else passes.set(id as CaseId, shapePass(raw, id as CaseId));
  }
  if (order.some((id, i) => id !== CASE_IDS[i])) gaps.push({ code: 'pass-order' });
  for (const id of CASE_IDS) {
    const p = passes.get(id);
    if (!p) gaps.push({ code: 'pass-missing', case: id });
    else gaps.push(...checkPass(p, { live: true }));
  }
  const normal = passes.get('normal');
  const slow = passes.get('slowdown-4x');
  const ratios = normal && slow ? slowdownRatios(normal, slow) : null;
  if (ratios) gaps.push(...ratios.gaps);
  if (normal && slow)
    for (const id of profileWorkloads()) {
      const a = normal.samples.find((x) => x.workload === id)?.reported ?? null;
      const b = slow.samples.find((x) => x.workload === id)?.reported ?? null;
      if (
        a === null ||
        b === null ||
        a.digest !== b.digest ||
        a.digest !== BENCH_PROFILE.results[id as keyof typeof BENCH_PROFILE.results]
      )
        gaps.push({ code: 'answer-mismatch', field: id });
    }
  const cal = normal ? calibration(normal) : { verdict: 'absent' as const, micros: null };
  if (cal.verdict === 'over') gaps.push({ code: 'calibration-over' });
  if (cal.verdict === 'absent') gaps.push({ code: 'calibration-absent' });
  const workCodes: GapCode[] = [
    'work-unverified',
    'work-unbound',
    'answer-mismatch',
    'samples-mismatch',
    'double-workload',
    'size-mismatch',
    'pass-stopped',
    'pass-missing',
    'pass-order',
    'meter-incomplete',
  ];
  const slowCodes: GapCode[] = [
    'not-throttled',
    'quota-exceeded',
    'slowdown-unjudged',
    'ratio-low',
    'limits-mismatch',
    'limits-unread',
    'cpu-zero',
    'counter-regression',
    'sample-unread',
    'window-invalid',
    'repeats-mismatch',
    'wall-invalid',
    'pass-missing',
    'pass-order',
  ];
  return {
    accepted: gaps.length === 0,
    work: !gaps.some((g) => workCodes.includes(g.code)),
    slowdown: !!ratios && !gaps.some((g) => slowCodes.includes(g.code)),
    calibration: cal,
    ratios: ratios?.ratios ?? [],
    gaps,
  };
}

/** Read a pass record strictly: a field of the wrong type becomes null or false, never a guess. */
function shapePass(raw: unknown, id: CaseId): PassRecord {
  const r = rec(raw);
  const str = (v: unknown) => (typeof v === 'string' ? v : null);
  const int = (v: unknown) => (isCount(v) ? v : null);
  const lim = rec(own(r, 'limits'));
  const limits =
    lim &&
    str(own(lim, 'memoryMax')) !== null &&
    str(own(lim, 'swapMax')) !== null &&
    str(own(lim, 'cpuMax')) !== null &&
    str(own(lim, 'pidsMax')) !== null
      ? (lim as unknown as WorkerLimitsText)
      : null;
  const stat = (v: unknown): CpuStat | null => {
    const s = rec(v);
    const u = int(own(s, 'usageMicros'));
    const p = int(own(s, 'periods'));
    const t = int(own(s, 'throttled'));
    const tm = int(own(s, 'throttledMicros'));
    return u === null || p === null || t === null || tm === null
      ? null
      : { usageMicros: u, periods: p, throttled: t, throttledMicros: tm };
  };
  const counts = (v: unknown): WorkCounts | null => {
    const c = rec(v);
    const size = int(own(c, 'size'));
    const units = int(own(c, 'units'));
    const results = int(own(c, 'results'));
    return size === null || units === null || results === null ? null : { size, units, results };
  };
  const reportedOf = (v: unknown): ReportedWork | null => {
    const c = counts(v);
    const digest = int(own(rec(v), 'digest'));
    return c === null || digest === null ? null : { ...c, digest };
  };
  const windowOf = (v: unknown): WindowSample | null => {
    const w = rec(v);
    const repeats = int(own(w, 'repeats'));
    const wall = int(own(w, 'wallMicros'));
    if (w === null || repeats === null || wall === null) return null;
    const atEstimate = stat(own(w, 'atEstimate'));
    if (own(w, 'atEstimate') !== undefined && !atEstimate) return null;
    return {
      repeats,
      ...(atEstimate ? { atEstimate } : {}),
      wallMicros: wall,
      before: stat(own(w, 'before')),
      after: stat(own(w, 'after')),
      confirmed: own(w, 'confirmed') === true,
    };
  };
  const eventsOf = (v: unknown): MemoryEventCounts | null => {
    const e = rec(v);
    const oom = int(own(e, 'oom'));
    const oomKill = int(own(e, 'oomKill'));
    const max = int(own(e, 'max'));
    return oom === null || oomKill === null || max === null ? null : { oom, oomKill, max };
  };
  const events = rec(own(r, 'memoryEvents'));
  const meterRaw = rec(own(r, 'meter'));
  const meterCounts = ['accepted', 'dropped', 'callbackErrors', 'recorded'].map((k) =>
    int(own(meterRaw, k))
  );
  const meter = meterCounts.every((v) => v !== null)
    ? {
        accepted: meterCounts[0]!,
        dropped: meterCounts[1]!,
        callbackErrors: meterCounts[2]!,
        recorded: meterCounts[3]!,
      }
    : null;
  const pre = rec(own(r, 'preflight'));
  const controllers = own(pre, 'controllers');
  const preflight =
    pre &&
    Array.isArray(controllers) &&
    controllers.every((c) => typeof c === 'string') &&
    str(own(pre, 'reaped'))
      ? { controllers: controllers as string[], reaped: own(pre, 'reaped') as string }
      : null;
  const close = rec(own(r, 'supervisorClose'));
  const stoppedRaw = rec(own(r, 'stopped'));
  const list = own(r, 'samples');
  const samples = (Array.isArray(list) ? list.slice(0, MAX_PASS_SAMPLES) : []).map(
    (x): OpSample => {
      const s = rec(x);
      return {
        workload: str(own(s, 'workload')) ?? '',
        cap: str(own(s, 'cap')) ?? '',
        expected: counts(own(s, 'expected')) ?? { size: -1, units: -1, results: -1 },
        reported: reportedOf(own(s, 'reported')),
        wallMicros: int(own(s, 'wallMicros')) ?? -1,
        workerMicros: int(own(s, 'workerMicros')),
        before: stat(own(s, 'before')),
        after: stat(own(s, 'after')),
        verified: own(s, 'verified') === true,
        window: windowOf(own(s, 'window')),
      };
    }
  );
  const size = own(r, 'size');
  return {
    case: id,
    size: size === 'caps' || size === 'tiny' ? size : ('unknown' as WorkloadSize),
    preflight,
    limits,
    samples,
    stopped:
      own(r, 'stopped') === null
        ? null
        : {
            workload: str(own(stoppedRaw, 'workload')) ?? '',
            op: str(own(stoppedRaw, 'op')) ?? 'unknown',
          },
    memoryPeakBytes: int(own(r, 'memoryPeakBytes')),
    memoryEvents: {
      before: eventsOf(own(events, 'before')),
      after: eventsOf(own(events, 'after')),
    },
    groupStable: own(r, 'groupStable') === true,
    meter,
    supervisorClose:
      close && Object.values(close).every(isCount) ? (close as Record<string, number>) : null,
    reap: str(own(r, 'reap')) ?? 'unknown',
    workerGroupsLeft: int(own(r, 'workerGroupsLeft')),
    storeRemoved: own(r, 'storeRemoved') === true,
  };
}
