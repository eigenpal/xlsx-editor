// The measured value of one counter of one case, recomputed from the `work` events of an action
// report (`../action/schema.ts`). A report is untrusted data (diagnostics.md, "Evidence
// boundaries"), so `readEvidence` runs the same check as every other reader, `checkReport`
// (`../action/reconcile.ts`): the shape check, then the arithmetic check. Then it adds the checks
// that a decision depends on. It never reads the `decisions` or the totals that a report carries
// as a verdict: each value comes from the events again, so a forged total cannot pass.
//
// The rules (diagnostics.md, "Evidence a developer or agent can read" and "Review a regression"):
// - Unknown is not zero. A sample with no `work` record for a counter has no value. A record with
//   `count: 0` is a measured zero: an exercised observation point.
// - A sample is one root action of a case. Work of a child action counts for its root.
// - A root action belongs to the case whose ID equals its `kind`, and to no other case. There is
//   no fallback to the only case of a report. Work of any other root is unattributed: it can
//   belong to any case, so a measurement with matching unattributed work is a lower bound only.
// - A sample failed when its root ends in a state outside `SAMPLE_STATES`, or when an action or a
//   span of its tree ends `failed`. A failed sample accepts no count (`decide.ts`).
// - A lost record, a gap, an open action or outstanding work makes the value a lower bound too.
// - A report that fails `reconcile`, duplicate or decreasing sequence numbers, a duplicate action
//   or case, a parent cycle, a sum past `Number.MAX_SAFE_INTEGER`, one counter in two units, a
//   `complete` flag beside a loss, a cache summary whose `builds` or `visits` differ from their
//   `work` events, a case with more samples than the run declares, a complete case with fewer, and
//   work of a case from a caller that the case does not list make the report inconsistent. An
//   inconsistent report never passes. A case lists at most `REPORT_LIMITS.items` callers: a full
//   list can be a cut list, so only a shorter list refuses an unlisted caller.

import {
  OWNERS,
  PHASES,
  REPORT_LIMITS,
  TERMINAL_STATES,
  type ActionRecord,
  type ActionReport,
  type CaseRecord,
  type WorkRecord,
  type LifecycleState,
} from '../action/schema.ts';
import { reconcile } from '../action/reconcile.ts';
import { validateReport } from '../action/validate.ts';
import { MIN_SAMPLES, type Statistic, type WorkLimit } from './limits.ts';

/** The largest seed, sample or warmup count that a reproduction argument can carry. */
export const MAX_ARGUMENT_NUMBER = 999_999_999;

/** Why a report is inconsistent. Codes only: a report string never enters a message. */
export const INCONSISTENCIES = [
  'reconcile',
  'work-sequence',
  'cache-sequence',
  'lifecycle-sequence',
  'duplicate-action',
  'unknown-parent',
  'parent-cycle',
  'unknown-contributor',
  'duplicate-case',
  'duplicate-gap',
  'complete-with-loss',
  'unit-conflict',
  'cache-builds',
  'cache-visits',
  'overflow',
  'unbounded-argument',
  'sample-count',
  'unknown-caller',
] as const;
export type Inconsistency = (typeof INCONSISTENCIES)[number];

/**
 * The terminal states of a root action that end a sample with a checked result. A refusal is a
 * result: a refusal case ends `refused`. Any other terminal state fails the sample.
 */
export const SAMPLE_STATES: readonly LifecycleState[] = ['published', 'completed', 'refused'];

/** A validated report and the facts that every measurement of it shares. */
export interface Evidence {
  readonly report: ActionReport;
  /** The arithmetic defects, once each, in `INCONSISTENCIES` order. Empty when consistent. */
  readonly inconsistencies: readonly Inconsistency[];
  /**
   * The errors of `reconcile`, at most 50. Each names a record position, a validated identifier
   * of the report and a rule. Empty when `reconcile` passes.
   */
  readonly errors: readonly string[];
  /** True when a record was lost or the report names a gap. */
  readonly lost: boolean;
  /** True when the report is incomplete for any reason. */
  readonly incomplete: boolean;
  readonly cases: ReadonlyMap<string, CaseRecord>;
  /** The root actions of each case, in ascending action ID. */
  readonly samples: ReadonlyMap<string, readonly number[]>;
  /** The root of each action. */
  readonly rootOf: ReadonlyMap<number, number>;
  /** Whether each root action and all of its descendants reached a terminal state. */
  readonly closed: ReadonlyMap<number, boolean>;
  /** The root actions whose sample failed. */
  readonly failed: ReadonlySet<number>;
  /** The `work` records grouped by root action. Unattributed records are under `unattributed`. */
  readonly workByRoot: ReadonlyMap<number, readonly WorkRecord[]>;
  readonly unattributed: readonly WorkRecord[];
}

export type EvidenceResult =
  | { readonly ok: true; readonly evidence: Evidence }
  | { readonly ok: false; readonly errors: readonly string[] };

const strictlyIncreasing = (records: readonly { readonly seq: number }[]): boolean =>
  records.every((record, i) => i === 0 || record.seq > records[i - 1]!.seq);

/** The root of each action, or null on an unknown parent or a cycle. */
function rootsOf(
  actions: ReadonlyMap<number, ActionRecord>
): { roots: Map<number, number> } | { defect: Inconsistency } {
  const roots = new Map<number, number>();
  for (const action of actions.values()) {
    let current = action;
    // A parent chain never exceeds the number of actions; a longer walk is a cycle.
    for (let steps = 0; current.parent !== null; steps += 1) {
      if (steps >= actions.size) return { defect: 'parent-cycle' };
      const parent = actions.get(current.parent);
      if (parent === undefined) return { defect: 'unknown-parent' };
      current = parent;
    }
    roots.set(action.id, current.id);
  }
  return { roots };
}

/**
 * The checked evidence of an untrusted report, or the shape errors that refuse it. The shape and
 * arithmetic checks are those of `checkReport`: a report that fails the arithmetic is read, so that
 * the review can list every decision, but it is inconsistent and never passes.
 */
export function readEvidence(value: unknown): EvidenceResult {
  const shape = validateReport(value);
  if (!shape.ok) return { ok: false, errors: shape.errors };
  const report = value as ActionReport;
  const defects = new Set<Inconsistency>();
  const arithmetic = reconcile(report);
  if (!arithmetic.ok) defects.add('reconcile');

  if (!strictlyIncreasing(report.work)) defects.add('work-sequence');
  if (!strictlyIncreasing(report.cache)) defects.add('cache-sequence');
  if (!strictlyIncreasing(report.lifecycle)) defects.add('lifecycle-sequence');
  if (new Set(report.gaps).size !== report.gaps.length) defects.add('duplicate-gap');
  const lossy = report.loss.events > 0 || report.loss.bytes > 0;
  if (report.complete && (lossy || report.gaps.length > 0)) defects.add('complete-with-loss');
  const { run } = report;
  if (
    run.seed > MAX_ARGUMENT_NUMBER ||
    run.samples > MAX_ARGUMENT_NUMBER ||
    run.warmup > MAX_ARGUMENT_NUMBER
  )
    defects.add('unbounded-argument');

  const actions = new Map<number, ActionRecord>();
  for (const action of report.actions) {
    if (actions.has(action.id)) defects.add('duplicate-action');
    actions.set(action.id, action);
  }
  for (const action of report.actions)
    for (const id of action.contributors) if (!actions.has(id)) defects.add('unknown-contributor');
  const walked = rootsOf(actions);
  const roots = 'roots' in walked ? walked.roots : new Map<number, number>();
  if ('defect' in walked) defects.add(walked.defect);

  const cases = new Map<string, CaseRecord>();
  for (const record of report.cases) {
    if (cases.has(record.case)) defects.add('duplicate-case');
    cases.set(record.case, record);
  }
  const caseOfRoot = (root: number): string | null => {
    const kind = actions.get(root)!.kind;
    return cases.has(kind) ? kind : null;
  };

  const samples = new Map<string, number[]>();
  const closed = new Map<number, boolean>();
  const failed = new Set<number>();
  for (const [id, root] of roots) {
    const action = actions.get(id)!;
    const done =
      action.state !== null && TERMINAL_STATES.includes(action.state) && action.outstanding === 0;
    if (id === root) {
      const owner = caseOfRoot(root);
      if (owner !== null) {
        const list = samples.get(owner);
        if (list === undefined) samples.set(owner, [root]);
        else list.push(root);
      }
      if (action.state !== null && !SAMPLE_STATES.includes(action.state)) failed.add(root);
    }
    if (action.state === 'failed') failed.add(root);
    closed.set(root, (closed.get(root) ?? true) && done);
  }
  for (const record of report.lifecycle) {
    const root = roots.get(record.action);
    if (root !== undefined && record.state === 'failed') failed.add(root);
  }
  for (const list of samples.values()) list.sort((a, b) => a - b);

  // Each case has one root action for each declared sample. More is a forged or mixed run. Fewer
  // in a case that says it is complete contradicts the case, unless a lost record explains it.
  for (const record of report.cases) {
    const count = samples.get(record.case)?.length ?? 0;
    if (count > run.samples || (count < run.samples && record.complete && !lossy))
      defects.add('sample-count');
  }

  const workByRoot = new Map<number, WorkRecord[]>();
  const unattributed: WorkRecord[] = [];
  const units = new Map<string, string>();
  for (const record of report.work) {
    const definition = `${record.owner}|${record.read ?? ''}|${record.counter}`;
    const unit = units.get(definition);
    if (unit !== undefined && unit !== record.unit) defects.add('unit-conflict');
    units.set(definition, record.unit);
    const root = roots.get(record.action);
    const owner = root === undefined ? null : caseOfRoot(root);
    if (root === undefined || owner === null) unattributed.push(record);
    else {
      const listed = cases.get(owner)!.callers;
      if (listed.length < REPORT_LIMITS.items && !listed.includes(record.caller))
        defects.add('unknown-caller');
      const list = workByRoot.get(root);
      if (list === undefined) workByRoot.set(root, [record]);
      else list.push(record);
    }
  }

  // A cache summary and the work events of the same read count the same physical builds and
  // visits. A summary that disagrees with its events is a forged or broken total.
  for (const summary of report.caches) {
    for (const [counter, unit, field] of [
      ['builds', 'build', 'cache-builds'],
      ['visits', null, 'cache-visits'],
    ] as const) {
      const matching = report.work.filter(
        (record) =>
          record.owner === summary.owner &&
          record.read === summary.read &&
          record.counter === counter &&
          (unit === null || record.unit === unit)
      );
      if (matching.length === 0) continue;
      const total = matching.reduce((sum, record) => sum + record.count, 0);
      if (!Number.isSafeInteger(total)) defects.add('overflow');
      else if (total !== summary[counter]) defects.add(field);
    }
  }

  return {
    ok: true,
    evidence: {
      report,
      inconsistencies: INCONSISTENCIES.filter((code) => defects.has(code)),
      errors: arithmetic.errors,
      lost: lossy || report.gaps.includes('lost-event'),
      incomplete: !report.complete || lossy || report.gaps.length > 0,
      cases,
      samples,
      rootOf: roots,
      closed,
      failed,
      workByRoot,
      unattributed,
    },
  };
}

/** The work of one caller toward one measurement. */
export interface CallerShare {
  readonly caller: string;
  readonly count: number;
}

/** Why a measurement has no accepted value, or `measured`. */
export type MeasurementStatus =
  'measured' | 'missing-case' | 'missing-counter' | 'insufficient-samples' | 'overflow';

/** The value of one counter of one case. */
export interface Measurement {
  readonly status: MeasurementStatus;
  /** The statistic over the samples, or null when no sample measured the counter. */
  readonly actual: number | null;
  /** The root actions of the case. */
  readonly samples: number;
  /** The samples that measured the counter. */
  readonly measuredSamples: number;
  /** Every caller of the selected samples, highest work first, then by ID. Never shortened. */
  readonly callers: readonly CallerShare[];
  /** The caller of the largest single record of the selected samples, or null. */
  readonly peakCaller: string | null;
  /**
   * The lowest value of one sample, with the callers and the peak caller of that sample, or null
   * when no sample measured the counter. An exact pin checks it, so that a short sample cannot
   * hide behind the maximum.
   */
  readonly lowest: {
    readonly value: number;
    readonly callers: readonly CallerShare[];
    readonly peakCaller: string | null;
  } | null;
  /**
   * True when the value is a lower bound only: a lost record, a gap, an open action, outstanding
   * work, fewer samples than the run declares, or matching unattributed work.
   */
  readonly lowerBound: boolean;
  /** True when matching unattributed work exists. */
  readonly unattributed: boolean;
}

/** The counter of a limit, without its bounds. */
export type CounterKey = Pick<WorkLimit, 'case' | 'phase' | 'owner' | 'counter' | 'unit'>;

const matches = (record: WorkRecord, key: CounterKey): boolean =>
  record.phase === key.phase &&
  record.owner === key.owner &&
  record.counter === key.counter &&
  record.unit === key.unit;

/** The callers of `records`, highest work first, then by ID. */
export function callerShares(records: readonly WorkRecord[]): CallerShare[] {
  const totals = new Map<string, number>();
  for (const record of records)
    totals.set(record.caller, (totals.get(record.caller) ?? 0) + record.count);
  return [...totals]
    .map(([caller, count]) => ({ caller, count }))
    .sort((a, b) => b.count - a.count || (a.caller < b.caller ? -1 : a.caller > b.caller ? 1 : 0));
}

/** The caller of the largest single record, the first in sequence on a tie, or null. */
export function peakCallerOf(
  records: readonly { readonly caller: string; readonly count: number }[]
): string | null {
  let peak: { readonly caller: string; readonly count: number } | null = null;
  for (const record of records) if (peak === null || record.count > peak.count) peak = record;
  return peak?.caller ?? null;
}

/** The nearest-rank percentile of ascending `values`. */
const percentile = (ascending: readonly number[], p: number): number =>
  ascending[Math.max(0, Math.ceil(p * ascending.length) - 1)]!;

/** The records of one counter in one root action. */
export const recordsOf = (evidence: Evidence, root: number, key: CounterKey): WorkRecord[] =>
  (evidence.workByRoot.get(root) ?? []).filter((record) => matches(record, key));

/** The value of `key` under `statistic` in `evidence`. */
export function measure(evidence: Evidence, key: CounterKey, statistic: Statistic): Measurement {
  const roots = evidence.samples.get(key.case) ?? [];
  const unattributed = evidence.unattributed.some((record) => matches(record, key));
  const base = {
    samples: roots.length,
    unattributed,
  };
  if (!evidence.cases.has(key.case))
    return {
      ...base,
      status: 'missing-case',
      actual: null,
      measuredSamples: 0,
      callers: [],
      peakCaller: null,
      lowest: null,
      lowerBound: true,
    };

  const perSample: { root: number; value: number; records: WorkRecord[] }[] = [];
  for (const root of roots) {
    const records = recordsOf(evidence, root, key);
    if (records.length === 0) continue;
    const value = records.reduce((sum, record) => sum + record.count, 0);
    perSample.push({ root, value, records });
  }
  const openSample = roots.some((root) => evidence.closed.get(root) !== true);
  const lowerBound =
    evidence.incomplete ||
    openSample ||
    unattributed ||
    roots.length < evidence.report.run.samples ||
    perSample.length < roots.length;

  if (perSample.length === 0)
    return {
      ...base,
      status: 'missing-counter',
      actual: null,
      measuredSamples: 0,
      callers: [],
      peakCaller: null,
      lowest: null,
      lowerBound,
    };

  let actual: number;
  let selected: typeof perSample;
  if (statistic === 'total') {
    actual = perSample.reduce((sum, sample) => sum + sample.value, 0);
    selected = perSample;
  } else if (statistic === 'max') {
    actual = perSample.reduce((most, sample) => Math.max(most, sample.value), 0);
    selected = [perSample.find((sample) => sample.value === actual)!];
  } else {
    const ascending = perSample.map((sample) => sample.value).sort((a, b) => a - b);
    actual = percentile(ascending, statistic === 'p95' ? 0.95 : 0.99);
    selected = perSample.filter((sample) => sample.value >= actual);
  }
  const records = selected.flatMap((sample) => sample.records);
  // The first sample in root order with the lowest value.
  const low = perSample.reduce((least, sample) => (sample.value < least.value ? sample : least));
  const overflow =
    !Number.isSafeInteger(actual) ||
    perSample.some((sample) => !Number.isSafeInteger(sample.value));
  return {
    ...base,
    status: overflow
      ? 'overflow'
      : perSample.length < MIN_SAMPLES[statistic]
        ? 'insufficient-samples'
        : 'measured',
    actual: overflow ? null : actual,
    measuredSamples: perSample.length,
    callers: callerShares(records),
    peakCaller: peakCallerOf(records),
    lowest: overflow
      ? null
      : {
          value: low.value,
          callers: callerShares(low.records),
          peakCaller: peakCallerOf(low.records),
        },
    lowerBound,
  };
}

/**
 * At most `cap` callers of `shares`, highest first. The peak caller is always kept: when it falls
 * past the cap, it replaces the last kept caller. `omitted` counts the callers left out.
 */
export function shortenCallers(
  shares: readonly CallerShare[],
  peakCaller: string | null,
  cap: number = REPORT_LIMITS.items
): { readonly callers: readonly string[]; readonly omitted: number } {
  const ids = shares.map((share) => share.caller);
  if (ids.length <= cap) return { callers: ids, omitted: 0 };
  const kept = ids.slice(0, cap);
  if (peakCaller !== null && !kept.includes(peakCaller) && ids.includes(peakCaller))
    kept[cap - 1] = peakCaller;
  return { callers: kept, omitted: ids.length - cap };
}

/** The sort order of a work key: phase order, then owner order, then counter, then unit. */
export function compareKeys(
  a: Pick<WorkRecord, 'phase' | 'owner' | 'counter' | 'unit'>,
  b: Pick<WorkRecord, 'phase' | 'owner' | 'counter' | 'unit'>
): number {
  return (
    PHASES.indexOf(a.phase) - PHASES.indexOf(b.phase) ||
    OWNERS.indexOf(a.owner) - OWNERS.indexOf(b.owner) ||
    (a.counter < b.counter ? -1 : a.counter > b.counter ? 1 : 0) ||
    (a.unit < b.unit ? -1 : a.unit > b.unit ? 1 : 0)
  );
}
