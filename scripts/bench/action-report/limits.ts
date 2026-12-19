// The absolute work limits of the action checks, and their advisory targets
// (`openspec/changes/workbook-action-performance/diagnostics.md`, "Review a regression": "Keep an
// advisory target separate from the enforced limit"). A limit is trusted configuration that a
// reviewer writes, but `defineLimits` still checks it against the report vocabulary of
// `../action/schema.ts`, so a typo cannot select no work and pass.
//
// The rules:
// - `max` passes at `actual <= limit`. `under` passes only at `actual < limit`: equality fails, as
//   the 200 ms response target of diagnostics.md, "Check visible work and the next input", step 5.
//   `exact` passes only at `actual === limit`; less work fails too, so a pin is tightened on
//   purpose and never left loose.
// - A target is advisory. Over the target and within the limit gives `warn`, never `fail`.
// - A statistic over the samples of a case. `max` and `total` need one sample. `p95` needs 20 and
//   `p99` needs 100 (design.md, "Initial measurements and missing counters": "Collect at least 20
//   observations for p95 and 100 for p99. Label smaller samples insufficient").

import {
  BOUNDS,
  CASE_ID_PATTERN,
  ID_PATTERN,
  OWNERS,
  PHASES,
  REPORT_LIMITS,
  UNITS,
  type Bound,
  type Owner,
  type Phase,
  type Unit,
} from '../action/schema.ts';

/** How the samples of a case become one value. A sample is one root action of the case. */
export const STATISTICS = ['max', 'total', 'p95', 'p99'] as const;
export type Statistic = (typeof STATISTICS)[number];

/** The samples that each statistic needs. Fewer gives `insufficient-samples`. */
export const MIN_SAMPLES: Readonly<Record<Statistic, number>> = Object.freeze({
  max: 1,
  total: 1,
  p95: 20,
  p99: 100,
});

/** One absolute limit on one counter of one case. */
export interface WorkLimit {
  readonly case: string;
  readonly phase: Phase;
  readonly owner: Owner;
  readonly counter: string;
  readonly unit: Unit;
  readonly statistic: Statistic;
  readonly bound: Bound;
  /** The enforced limit. A breach fails the check on every runner. */
  readonly limit: number;
  /** The advisory target, or null. Never with an `exact` bound. */
  readonly target: number | null;
}

/** The fields that identify one counter of one case. Two limits cannot share a key. */
export function limitKey(
  limit: Pick<WorkLimit, 'case' | 'phase' | 'owner' | 'counter' | 'unit'>
): string {
  return `${limit.case}|${limit.phase}|${limit.owner}|${limit.counter}|${limit.unit}`;
}

/** Whether `actual` satisfies `limit` under `bound`. */
export function withinBound(actual: number, limit: number, bound: Bound): boolean {
  switch (bound) {
    case 'max':
      return actual <= limit;
    case 'under':
      return actual < limit;
    case 'exact':
      return actual === limit;
  }
}

const isLimitNumber = (value: unknown): value is number =>
  typeof value === 'number' && Number.isFinite(value) && value >= 0;

const isId = (value: unknown, pattern: RegExp): value is string =>
  typeof value === 'string' && value.length <= REPORT_LIMITS.idLength && pattern.test(value);

/** The fields of a limit. A limit with another field is refused. */
const LIMIT_FIELDS = new Set([
  'case',
  'phase',
  'owner',
  'counter',
  'unit',
  'statistic',
  'bound',
  'limit',
  'target',
]);

/**
 * `limits`, checked and frozen. Throws on an unknown field, an identifier or value outside the
 * report vocabulary, a limit that is not finite and nonnegative, a target with an `exact` bound,
 * a target that does not sit inside its limit, a duplicate key, or an empty list.
 */
export function defineLimits(limits: readonly WorkLimit[]): readonly WorkLimit[] {
  if (limits.length === 0) throw new Error('work limits: the list is empty');
  if (limits.length > REPORT_LIMITS.records)
    throw new Error(`work limits: more than ${REPORT_LIMITS.records} limits`);
  const keys = new Set<string>();
  const out: WorkLimit[] = [];
  limits.forEach((limit, index) => {
    const at = `work limits[${index}]`;
    for (const key of Object.keys(limit))
      if (!LIMIT_FIELDS.has(key)) throw new Error(`${at}: unknown field`);
    if (!isId(limit.case, CASE_ID_PATTERN)) throw new Error(`${at}.case: not a case identifier`);
    if (!PHASES.includes(limit.phase)) throw new Error(`${at}.phase: not a phase`);
    if (!OWNERS.includes(limit.owner)) throw new Error(`${at}.owner: not an owner`);
    if (!isId(limit.counter, ID_PATTERN)) throw new Error(`${at}.counter: not an identifier`);
    if (!UNITS.includes(limit.unit)) throw new Error(`${at}.unit: not a unit`);
    if (!STATISTICS.includes(limit.statistic)) throw new Error(`${at}.statistic: not a statistic`);
    if (!BOUNDS.includes(limit.bound)) throw new Error(`${at}.bound: not a bound`);
    if (!isLimitNumber(limit.limit))
      throw new Error(`${at}.limit: not a finite nonnegative number`);
    if (limit.target !== null) {
      if (!isLimitNumber(limit.target))
        throw new Error(`${at}.target: not a finite nonnegative number`);
      if (limit.bound === 'exact') throw new Error(`${at}.target: an exact limit has no target`);
      if (limit.target > limit.limit) throw new Error(`${at}.target: above the limit`);
    }
    if (limit.bound === 'under' && limit.limit === 0)
      throw new Error(`${at}.limit: nothing is under 0`);
    const key = limitKey(limit);
    if (keys.has(key)) throw new Error(`${at}: a second limit on the same counter`);
    keys.add(key);
    out.push(
      Object.freeze({
        case: limit.case,
        phase: limit.phase,
        owner: limit.owner,
        counter: limit.counter,
        unit: limit.unit,
        statistic: limit.statistic,
        bound: limit.bound,
        limit: limit.limit,
        target: limit.target,
      })
    );
  });
  return Object.freeze(out);
}
