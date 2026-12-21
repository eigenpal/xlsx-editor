// The advisory comparison of a head report with a base report (diagnostics.md, "Review a
// regression"). A comparison never changes an absolute verdict (`decide.ts`): it only reports
// which comparable costs increased, decreased, stayed or became unmeasurable.
//
// The rules:
// - Compare only matching inputs: the same profile, instrumentation, fixture ID and SHA-256
//   (never an unknown digest), seed, viewport, enabled capabilities, warmup and samples, and for
//   the case the same adapter, state, route, variant, expected outcome and check IDs. The root
//   actions of the case must also end in the same terminal states on both sides: a commit that the
//   base refused is another input than a commit that the head completed. A caller (the runner)
//   can name base cases that it refused against its own trusted case definitions
//   (`changedCases`). Otherwise the entry is `unavailable` with `changed-input`, also when the head
//   is lower: a changed input never shows as an improvement.
// - A limit names no read, no mode and no caller, so the same counter of another read, mode or
//   caller is another metric. The metric of each sample is the set of its read, mode and caller
//   triples, and sample `i` of the base pairs with sample `i` of the head, in root action order.
//   With the same triples in each sample, every status is possible. When each head sample
//   measures each triple of its base sample and more, only growth is real: more work is
//   `worsened` or `new-warning`, and anything else is `changed-input`. Any other difference is
//   `changed-input`. So moved work, or work of mixed modes, never shows as an improvement.
// - A base that is refused, inconsistent, lost or failed gives `unavailable`. A base without the
//   counter, or whose samples of an exact pin differ, gives `missing-baseline`. Missing data is
//   never a zero or an improvement.
// - A case in the base and not in the head is `missing-case`: a coverage failure stays visible.
// - A count compares exactly. A timing (unit `ms`) within `timingNoisePct` of the base is
//   `stable`.
// - A new or worsened entry lists the callers whose work grew, highest growth first, and always
//   keeps the peak caller of the head.
// - The first difference of a case runs over every work key on both sides, not only the limited
//   ones, in `PHASES` order, then owner order, counter, unit, read and mode, so a new or vanished
//   counter shows. A work key holds its read and its mode, so the same counter of another read or
//   mode is a new key and a vanished key, never one changed value. It runs only for a case with
//   the same identity and end states on both sides, whose checked result each side accepts: a
//   changed, failed, incomplete or incorrect case shows no difference.

import {
  REPORT_LIMITS,
  type DecisionReason,
  type Mode,
  type Owner,
  type Phase,
  type Unit,
  type WorkRecord,
} from '../action/schema.ts';
import { MIN_SAMPLES, type WorkLimit } from './limits.ts';
import { caseFinding } from './decide.ts';
import {
  compareKeys,
  measure,
  peakCallerOf,
  recordsOf,
  type Evidence,
  type EvidenceResult,
  type Measurement,
} from './measure.ts';

/** The status of one compared counter. */
export const COMPARISON_STATUSES = [
  'new-warning',
  'worsened',
  'improved',
  'stable',
  'missing-case',
  'unavailable',
] as const;
export type ComparisonStatus = (typeof COMPARISON_STATUSES)[number];

/** One compared counter of one case. */
export interface ComparisonEntry {
  readonly case: string;
  readonly phase: Phase;
  readonly owner: Owner;
  readonly counter: string;
  readonly unit: Unit;
  readonly status: ComparisonStatus;
  /** Why the entry is `unavailable` or `missing-case`, or null. */
  readonly reason: DecisionReason | null;
  readonly before: number | null;
  readonly after: number | null;
  /** `after - before` when both are accepted, or null. */
  readonly delta: number | null;
  readonly target: number | null;
  readonly limit: number;
  /** The responsible callers, at most `REPORT_LIMITS.items`. */
  readonly callers: readonly string[];
  readonly omittedCallers: number;
}

/** The first work key of a case whose value differs between base and head. */
export interface FirstDifference {
  readonly case: string;
  readonly phase: Phase;
  readonly owner: Owner;
  readonly counter: string;
  readonly unit: Unit;
  /** The read of the work, or null for work outside a read. */
  readonly read: string | null;
  /** The draft or committed mode of the work, or null. */
  readonly mode: Mode | null;
  /** The total over the samples of the case, or null when the side has no such work. */
  readonly before: number | null;
  readonly after: number | null;
  /** The callers whose work changed, largest change first. */
  readonly callers: readonly string[];
  readonly omittedCallers: number;
}

/** The comparison of a head with a base. */
export interface Comparison {
  /** False when no entry could compare: the reason is then on each entry too. */
  readonly available: boolean;
  readonly reason: DecisionReason | null;
  readonly entries: readonly ComparisonEntry[];
  readonly differences: readonly FirstDifference[];
}

export interface CompareOptions {
  /** A timing change within this percentage of the base is `stable`. Default 5. */
  readonly timingNoisePct?: number;
  /**
   * The base cases whose identity the caller refused against its trusted case definitions. Each
   * compares as `changed-input` and shows no first difference.
   */
  readonly changedCases?: readonly string[];
}

const sameList = (a: readonly string[], b: readonly string[]): boolean => {
  const left = [...a].sort();
  const right = [...b].sort();
  return left.length === right.length && left.every((value, i) => value === right[i]);
};

/** Whether the runs of two reports measured the same input. */
export function sameRun(base: Evidence, head: Evidence): boolean {
  const a = base.report.run;
  const b = head.report.run;
  return (
    a.profile === b.profile &&
    a.instrumentation === b.instrumentation &&
    a.fixture.id === b.fixture.id &&
    a.fixture.digest !== null &&
    a.fixture.digest === b.fixture.digest &&
    a.seed === b.seed &&
    (a.viewport === null
      ? b.viewport === null
      : b.viewport !== null &&
        a.viewport.width === b.viewport.width &&
        a.viewport.height === b.viewport.height) &&
    sameList(a.capabilities, b.capabilities) &&
    a.warmup === b.warmup &&
    a.samples === b.samples
  );
}

/** Whether a case ran with the same input on both sides. */
function sameCase(base: Evidence, head: Evidence, caseId: string): boolean {
  const a = base.cases.get(caseId);
  const b = head.cases.get(caseId);
  return (
    a !== undefined &&
    b !== undefined &&
    a.adapter === b.adapter &&
    a.state === b.state &&
    a.route === b.route &&
    a.variant === b.variant &&
    a.expected === b.expected &&
    sameList(a.checks, b.checks)
  );
}

/** The terminal state of each root action of a case, in root order. */
const endStates = (evidence: Evidence, caseId: string): string[] => {
  const actions = new Map(evidence.report.actions.map((action) => [action.id, action]));
  return (evidence.samples.get(caseId) ?? []).map((root) => actions.get(root)?.state ?? 'open');
};

/** Whether the root actions of a case ended in the same states, sample by sample. */
const sameEnds = (base: Evidence, head: Evidence, caseId: string): boolean => {
  const a = endStates(base, caseId);
  const b = endStates(head, caseId);
  return a.length === b.length && a.every((state, i) => state === b[i]);
};

/** The callers of a key with their change from base to head, largest growth first. */
function callerChanges(
  before: ReadonlyMap<string, number>,
  after: ReadonlyMap<string, number>
): { caller: string; change: number }[] {
  const callers = new Set([...before.keys(), ...after.keys()]);
  return [...callers]
    .map((caller) => ({ caller, change: (after.get(caller) ?? 0) - (before.get(caller) ?? 0) }))
    .filter((entry) => entry.change !== 0)
    .sort(
      (a, b) =>
        Math.abs(b.change) - Math.abs(a.change) ||
        b.change - a.change ||
        (a.caller < b.caller ? -1 : a.caller > b.caller ? 1 : 0)
    );
}

/** The callers of a change, capped, always with `keep` when it changed or is the head peak. */
function capCallers(
  ordered: readonly string[],
  keep: string | null
): { callers: readonly string[]; omitted: number } {
  const cap = REPORT_LIMITS.items;
  const all = keep !== null && !ordered.includes(keep) ? [...ordered, keep] : [...ordered];
  if (all.length <= cap) return { callers: all, omitted: 0 };
  const kept = all.slice(0, cap);
  if (keep !== null && !kept.includes(keep)) kept[cap - 1] = keep;
  return { callers: kept, omitted: all.length - cap };
}

/** The read, mode and caller triples of the records of `limit`, one set for each sample. */
function signature(evidence: Evidence, limit: WorkLimit): Set<string>[] {
  return (evidence.samples.get(limit.case) ?? []).map(
    (root) =>
      new Set(
        recordsOf(evidence, root, limit).map(
          (record) => `${record.read ?? ''}|${record.mode ?? ''}|${record.caller}`
        )
      )
  );
}

/** How the reads, modes and callers of the head relate to those of the base, sample by sample. */
function metricChange(base: Evidence, head: Evidence, limit: WorkLimit): 'same' | 'more' | 'other' {
  const before = signature(base, limit);
  const after = signature(head, limit);
  if (before.length !== after.length) return 'other';
  let more = false;
  for (const [i, items] of before.entries()) {
    const next = after[i]!;
    for (const item of items) if (!next.has(item)) return 'other';
    if (next.size !== items.size) more = true;
  }
  return more ? 'more' : 'same';
}

const totals = (m: Measurement): Map<string, number> =>
  new Map(m.callers.map((share) => [share.caller, share.count]));

/** Why a side cannot serve as a comparison input, or null. */
function sideReason(
  evidence: Evidence,
  limit: WorkLimit,
  measured: Measurement,
  side: 'base' | 'head'
): DecisionReason | null {
  if (evidence.inconsistencies.length > 0) return 'inconsistent-total';
  if (caseFinding(evidence, limit.case) !== null)
    return side === 'base' ? 'missing-baseline' : 'incomplete-sample';
  if (measured.status === 'overflow') return 'inconsistent-total';
  if (measured.status === 'missing-counter' || measured.actual === null)
    return side === 'base' ? 'missing-baseline' : 'missing-counter';
  if (
    measured.status === 'insufficient-samples' ||
    measured.measuredSamples < MIN_SAMPLES[limit.statistic]
  )
    return 'insufficient-samples';
  // An exact pin holds for each sample. A side whose samples differ has no single value: its
  // maximum would hide the short sample.
  if (
    limit.bound === 'exact' &&
    measured.lowest !== null &&
    measured.lowest.value !== measured.actual
  )
    return side === 'base' ? 'missing-baseline' : 'incomplete-sample';
  if (measured.lowerBound)
    return evidence.lost
      ? 'lost-event'
      : measured.unattributed
        ? 'unattributed-work'
        : 'incomplete-sample';
  return null;
}

/** Whether a value breaches the target, or the limit when there is no target. */
const overTarget = (value: number, limit: WorkLimit): boolean =>
  limit.bound === 'exact'
    ? value !== limit.limit
    : limit.bound === 'under'
      ? value >= (limit.target ?? limit.limit)
      : value > (limit.target ?? limit.limit);

/** The comparison entry of one limit. */
function entryOf(
  base: Evidence | null,
  head: Evidence,
  runReason: DecisionReason | null,
  limit: WorkLimit,
  noisePct: number,
  changed: ReadonlySet<string>
): ComparisonEntry {
  const after = measure(head, limit, limit.statistic);
  const before = base === null ? null : measure(base, limit, limit.statistic);
  const entry = (
    status: ComparisonStatus,
    reason: DecisionReason | null,
    values: { before: number | null; after: number | null },
    callers: { callers: readonly string[]; omitted: number }
  ): ComparisonEntry => ({
    case: limit.case,
    phase: limit.phase,
    owner: limit.owner,
    counter: limit.counter,
    unit: limit.unit,
    status,
    reason,
    before: values.before,
    after: values.after,
    delta:
      status === 'unavailable' ||
      status === 'missing-case' ||
      values.before === null ||
      values.after === null
        ? null
        : values.after - values.before,
    target: limit.target,
    limit: limit.limit,
    callers: callers.callers,
    omittedCallers: callers.omitted,
  });
  const headCallers = capCallers(
    after.callers.map((share) => share.caller),
    after.peakCaller
  );
  const none = { before: null, after: null };
  if (base === null || before === null)
    return entry('unavailable', runReason ?? 'missing-baseline', none, headCallers);
  if (runReason !== null) return entry('unavailable', runReason, none, headCallers);
  if (base.cases.has(limit.case) && !head.cases.has(limit.case))
    return entry('missing-case', 'missing-counter', none, { callers: [], omitted: 0 });
  if (!base.cases.has(limit.case))
    return entry('unavailable', 'missing-baseline', none, headCallers);
  if (!sameCase(base, head, limit.case))
    return entry('unavailable', 'changed-input', none, headCallers);
  const baseReason = sideReason(base, limit, before, 'base');
  if (baseReason !== null) return entry('unavailable', baseReason, none, headCallers);
  const headReason = sideReason(head, limit, after, 'head');
  if (headReason !== null) return entry('unavailable', headReason, none, headCallers);
  // After the side checks, so that a failed or lost sample keeps its own reason.
  if (changed.has(limit.case) || !sameEnds(base, head, limit.case))
    return entry('unavailable', 'changed-input', none, headCallers);
  const metric = metricChange(base, head, limit);
  if (metric === 'other') return entry('unavailable', 'changed-input', none, headCallers);

  const b = before.actual!;
  const a = after.actual!;
  const change = a - b;
  const noise = limit.unit === 'ms' ? (Math.abs(b) * noisePct) / 100 : 0;
  const values = { before: b, after: a };
  const changes = callerChanges(totals(before), totals(after));
  // A head with an added read or mode shows only its growth.
  if (metric === 'more' && change <= noise)
    return entry('unavailable', 'changed-input', none, headCallers);
  if (Math.abs(change) <= noise) return entry('stable', null, values, headCallers);
  if (change < 0)
    return entry(
      'improved',
      null,
      values,
      capCallers(
        changes.filter((c) => c.change < 0).map((c) => c.caller),
        null
      )
    );
  const grew = capCallers(
    changes.filter((c) => c.change > 0).map((c) => c.caller),
    after.peakCaller
  );
  const status = overTarget(a, limit) && !overTarget(b, limit) ? 'new-warning' : 'worsened';
  return entry(status, null, values, grew);
}

/** The work key of a record: its phase, owner, counter, unit, read and mode. */
const workKey = (record: WorkRecord): string =>
  `${record.phase}|${record.owner}|${record.counter}|${record.unit}|${record.read ?? ''}|${record.mode ?? ''}`;

/** The order of two first differences: `compareKeys`, then read, then mode. */
function compareWorkKeys(a: FirstDifference, b: FirstDifference): number {
  const text = (x: string | null, y: string | null): number => {
    const left = x ?? '';
    const right = y ?? '';
    return left < right ? -1 : left > right ? 1 : 0;
  };
  return compareKeys(a, b) || text(a.read, b.read) || text(a.mode, b.mode);
}

/** The total of each work key over the samples of a case, keyed and ordered. */
function keyTotals(
  evidence: Evidence,
  caseId: string
): Map<
  string,
  { key: FirstDifference; records: { caller: string; count: number }[]; total: number }
> {
  const out = new Map<
    string,
    { key: FirstDifference; records: { caller: string; count: number }[]; total: number }
  >();
  for (const root of evidence.samples.get(caseId) ?? [])
    for (const record of evidence.workByRoot.get(root) ?? []) {
      const id = workKey(record);
      let slot = out.get(id);
      if (slot === undefined) {
        slot = {
          key: {
            case: caseId,
            phase: record.phase,
            owner: record.owner,
            counter: record.counter,
            unit: record.unit,
            read: record.read,
            mode: record.mode,
            before: null,
            after: null,
            callers: [],
            omittedCallers: 0,
          },
          records: [],
          total: 0,
        };
        out.set(id, slot);
      }
      slot.records.push({ caller: record.caller, count: record.count });
      slot.total += record.count;
    }
  return out;
}

const byCaller = (records: readonly { caller: string; count: number }[]): Map<string, number> => {
  const out = new Map<string, number>();
  for (const record of records)
    out.set(record.caller, (out.get(record.caller) ?? 0) + record.count);
  return out;
};

/** The first work key of `caseId` that differs between `base` and `head`, or null. */
export function firstDifference(
  base: Evidence,
  head: Evidence,
  caseId: string
): FirstDifference | null {
  const before = keyTotals(base, caseId);
  const after = keyTotals(head, caseId);
  const ids = [...new Set([...before.keys(), ...after.keys()])];
  const slots = ids
    .map((id) => ({ id, slot: (after.get(id) ?? before.get(id))! }))
    .sort((x, y) => compareWorkKeys(x.slot.key, y.slot.key));
  for (const { id } of slots) {
    const b = before.get(id);
    const a = after.get(id);
    if (b !== undefined && a !== undefined && b.total === a.total) {
      const changes = callerChanges(byCaller(b.records), byCaller(a.records));
      // The same total from different callers is still a difference of the work.
      if (changes.length === 0) continue;
    }
    const changes = callerChanges(byCaller(b?.records ?? []), byCaller(a?.records ?? []));
    const peak = a === undefined ? null : peakCallerOf(a.records);
    const capped = capCallers(
      changes.map((c) => c.caller),
      peak
    );
    const key = (a ?? b)!.key;
    return {
      ...key,
      before: b?.total ?? null,
      after: a?.total ?? null,
      callers: capped.callers,
      omittedCallers: capped.omitted,
    };
  }
  return null;
}

/**
 * The comparison of `head` with `base` for `limits`. `base` is the untrusted read of the base
 * report, or null when no base ran. The head must be a checked report.
 */
export function compare(
  base: EvidenceResult | null,
  head: Evidence,
  limits: readonly WorkLimit[],
  options: CompareOptions = {}
): Comparison {
  const noisePct = options.timingNoisePct ?? 5;
  if (!Number.isFinite(noisePct) || noisePct < 0)
    throw new Error('compare: noise is not a finite nonnegative number');
  const baseEvidence = base !== null && base.ok ? base.evidence : null;
  const runReason: DecisionReason | null =
    baseEvidence === null
      ? 'missing-baseline'
      : sameRun(baseEvidence, head)
        ? null
        : 'changed-input';
  const changed = new Set(options.changedCases ?? []);
  const entries = limits.map((limit) =>
    entryOf(baseEvidence, head, runReason, limit, noisePct, changed)
  );
  const differences: FirstDifference[] = [];
  // A first difference needs two whole, consistent records of the same input.
  const whole = (evidence: Evidence): boolean =>
    evidence.inconsistencies.length === 0 && !evidence.incomplete;
  if (baseEvidence !== null && runReason === null && whole(baseEvidence) && whole(head)) {
    const caseIds = [...new Set(limits.map((limit) => limit.case))];
    for (const caseId of caseIds) {
      if (
        changed.has(caseId) ||
        !sameCase(baseEvidence, head, caseId) ||
        !sameEnds(baseEvidence, head, caseId)
      )
        continue;
      // A failed, incomplete or incorrect result on either side compares no work.
      if (caseFinding(baseEvidence, caseId) !== null || caseFinding(head, caseId) !== null)
        continue;
      const difference = firstDifference(baseEvidence, head, caseId);
      if (difference !== null) differences.push(difference);
    }
  }
  const available = entries.some(
    (entry) => entry.status !== 'unavailable' && entry.status !== 'missing-case'
  );
  return {
    available,
    reason: available ? null : (runReason ?? entries[0]?.reason ?? 'missing-baseline'),
    entries,
    differences,
  };
}
