// The shape check of an action report (`schema.ts`). Every reader runs it on a report before it
// compares, formats or publishes it, also on a report that this checkout wrote: a report is
// untrusted data (diagnostics.md, "Evidence boundaries"). It refuses unknown fields, strings
// outside their pattern or allowlist, numbers that are not finite or are negative, and arrays
// over their caps. It never echoes a refused string: an error names the field path and the rule.
// `reconcile.ts` checks the arithmetic after this check passes.

import {
  ACTION_REPORT_VERSION,
  ADAPTERS,
  ARGUMENT_PATTERN,
  BASELINE_STATES,
  BOUNDS,
  CACHE_OUTCOMES,
  CALIBRATION_STATES,
  CASE_ID_PATTERN,
  CASE_STATES,
  CHARGE_METHODS,
  DECISION_OUTCOMES,
  DECISION_REASONS,
  DIGEST_PATTERN,
  GAP_CODES,
  ID_PATTERN,
  INSTRUMENTATION,
  INVALIDATION_REASONS,
  LIFECYCLE_STATES,
  MEMORY_POINTS,
  MISS_REASONS,
  MODES,
  OWNERS,
  PHASES,
  PROFILES,
  REPORT_LIMITS,
  REVISION_PATTERN,
  UNITS,
  type ActionReport,
} from './schema.ts';

/** A rule for one value. */
type Rule =
  | { readonly kind: 'id'; readonly pattern: RegExp }
  | { readonly kind: 'enum'; readonly values: readonly string[] }
  | { readonly kind: 'count' }
  | { readonly kind: 'number' }
  | { readonly kind: 'signed' }
  | { readonly kind: 'bool' }
  | { readonly kind: 'literal'; readonly value: number }
  | { readonly kind: 'nullable'; readonly rule: Rule }
  | { readonly kind: 'list'; readonly rule: Rule; readonly max: number }
  | { readonly kind: 'object'; readonly fields: Readonly<Record<string, Rule>> }
  | { readonly kind: 'tally'; readonly keys: readonly string[] };

const id: Rule = { kind: 'id', pattern: ID_PATTERN };
const caseId: Rule = { kind: 'id', pattern: CASE_ID_PATTERN };
const oneOf = (values: readonly string[]): Rule => ({ kind: 'enum', values });
const count: Rule = { kind: 'count' };
const num: Rule = { kind: 'number' };
const bool: Rule = { kind: 'bool' };
const orNull = (rule: Rule): Rule => ({ kind: 'nullable', rule });
const list = (rule: Rule, max: number = REPORT_LIMITS.items): Rule => ({ kind: 'list', rule, max });
const obj = (fields: Record<string, Rule>): Rule => ({ kind: 'object', fields });

const RUN = obj({
  revision: { kind: 'id', pattern: REVISION_PATTERN },
  profile: oneOf(PROFILES),
  instrumentation: oneOf(INSTRUMENTATION),
  capabilities: list(id),
  fixture: obj({ id: caseId, digest: orNull({ kind: 'id', pattern: DIGEST_PATTERN }) }),
  seed: count,
  viewport: orNull(obj({ width: num, height: num })),
  warmup: count,
  samples: count,
});

const CASE = obj({
  case: caseId,
  route: orNull(id),
  callers: list(id),
  checks: list(id),
  adapter: oneOf(ADAPTERS),
  state: oneOf(CASE_STATES),
  variant: id,
  expected: id,
  actual: orNull(id),
  complete: bool,
});

const ACTION = obj({
  id: count,
  parent: orNull(count),
  contributors: list(count),
  kind: id,
  start: num,
  firstResponse: orNull(num),
  nextInput: orNull(num),
  end: orNull(num),
  state: orNull(oneOf(LIFECYCLE_STATES)),
  outstanding: count,
});

const WORK = obj({
  seq: count,
  action: count,
  span: count,
  causes: list(count),
  owner: oneOf(OWNERS),
  caller: id,
  phase: oneOf(PHASES),
  read: orNull(id),
  counter: id,
  mode: orNull(oneOf(MODES)),
  generation: count,
  unit: oneOf(UNITS),
  count,
  durationMs: orNull(num),
});

const CACHE_EVENT = obj({
  seq: count,
  action: count,
  span: count,
  owner: oneOf(OWNERS),
  read: id,
  input: count,
  generation: count,
  outcome: oneOf(CACHE_OUTCOMES),
  reason: orNull(oneOf(MISS_REASONS)),
  invalidation: orNull(oneOf(INVALIDATION_REASONS)),
  visits: count,
  chargeMethod: orNull(oneOf(CHARGE_METHODS)),
  chargedBytes: count,
  releasedBytes: count,
  ageMs: orNull(num),
});

const CACHE_SUMMARY = obj({
  owner: oneOf(OWNERS),
  read: id,
  requests: count,
  hits: count,
  joins: count,
  misses: count,
  bypasses: count,
  refusals: count,
  missReasons: { kind: 'tally', keys: MISS_REASONS },
  builds: count,
  buildRetries: count,
  buildsCompleted: count,
  buildsAbandoned: count,
  visits: count,
  distinctVisits: count,
  repeatVisits: count,
  admitted: count,
  evicted: count,
  invalidated: count,
  entries: count,
  chargeMethod: orNull(oneOf(CHARGE_METHODS)),
  chargedBytes: count,
  releasedBytes: count,
  retainedBytes: count,
  limitEntries: orNull(count),
  limitBytes: orNull(count),
});

const LIFECYCLE = obj({
  seq: count,
  action: count,
  span: orNull(count),
  state: oneOf(LIFECYCLE_STATES),
  cause: orNull(count),
  at: num,
});

const MEMORY = obj({
  profile: oneOf(PROFILES),
  phase: oneOf(PHASES),
  point: oneOf(MEMORY_POINTS),
  chargedBytes: count,
  chargeMethod: orNull(oneOf(CHARGE_METHODS)),
  observedHeapBytes: orNull(num),
  observedBufferBytes: orNull(num),
  peakProcessBytes: orNull(num),
  uncertaintyBytes: orNull(num),
  calibration: oneOf(CALIBRATION_STATES),
});

const DECISION = obj({
  case: caseId,
  seed: count,
  phase: oneOf(PHASES),
  owner: oneOf(OWNERS),
  callers: list(id),
  counter: id,
  unit: oneOf(UNITS),
  actual: orNull(num),
  target: orNull(num),
  limit: orNull(num),
  bound: oneOf(BOUNDS),
  baseline: oneOf(BASELINE_STATES),
  // A delta can be negative: an improvement.
  delta: orNull({ kind: 'signed' }),
  outcome: oneOf(DECISION_OUTCOMES),
  reason: orNull(oneOf(DECISION_REASONS)),
  reproduce: list({ kind: 'id', pattern: ARGUMENT_PATTERN }),
});

const events = REPORT_LIMITS.events;
const records = REPORT_LIMITS.records;

/** The rule of a whole report. */
export const REPORT_RULE: Rule = obj({
  version: { kind: 'literal', value: ACTION_REPORT_VERSION },
  run: RUN,
  cases: list(CASE, records),
  actions: list(ACTION, records),
  work: list(WORK, events),
  cache: list(CACHE_EVENT, events),
  caches: list(CACHE_SUMMARY, records),
  lifecycle: list(LIFECYCLE, events),
  memory: list(MEMORY, records),
  decisions: list(DECISION, records),
  loss: obj({ events: count, bytes: count }),
  complete: bool,
  gaps: list(oneOf(GAP_CODES), GAP_CODES.length),
});

/**
 * The result of a check: the errors, each a field path and a rule, at most `MAX_ERRORS`. When the
 * check stopped at the cap, the last error is `TRUNCATED_ERROR`, so a reader never takes the list
 * for every error of the report.
 */
export interface CheckResult {
  readonly ok: boolean;
  readonly errors: readonly string[];
}

/** The errors that one check returns at most, the truncation note included. */
export const MAX_ERRORS = 50;

/** The last error of a list that the check cut at `MAX_ERRORS`. */
export const TRUNCATED_ERROR = 'report: more errors, not listed';

/**
 * A bounded list of errors. `push` keeps at most `MAX_ERRORS - 1` errors, and then one truncation
 * note. `full` tells a caller to stop the walk, so a value with many bad fields costs no more than
 * the cap.
 */
class Errors {
  readonly list: string[] = [];
  private truncated = false;
  get full(): boolean {
    return this.truncated;
  }
  push(message: string): void {
    if (this.truncated) return;
    if (this.list.length < MAX_ERRORS - 1) this.list.push(message);
    else {
      this.list.push(TRUNCATED_ERROR);
      this.truncated = true;
    }
  }
}

const isRecord = (x: unknown): x is Record<string, unknown> =>
  typeof x === 'object' && x !== null && !Array.isArray(x);

/** Whether an own key is a name that can pollute a prototype. */
const UNSAFE_KEYS = new Set(['__proto__', 'constructor', 'prototype']);

/**
 * The errors of `value` under `rule`, pushed onto `out`. Its depth is bounded by the rule, never by
 * the value, so a deep hostile value costs no more than a flat one.
 */
function check(value: unknown, rule: Rule, at: string, out: Errors): void {
  if (out.full) return;
  switch (rule.kind) {
    case 'nullable':
      if (value !== null) check(value, rule.rule, at, out);
      return;
    case 'id':
      if (
        typeof value !== 'string' ||
        value.length > REPORT_LIMITS.idLength ||
        !rule.pattern.test(value)
      )
        out.push(`${at}: not an allowed identifier`);
      return;
    case 'enum':
      if (typeof value !== 'string' || !rule.values.includes(value))
        out.push(`${at}: not an allowed value`);
      return;
    case 'count':
      if (typeof value !== 'number' || !Number.isSafeInteger(value) || value < 0)
        out.push(`${at}: not a whole nonnegative number`);
      return;
    case 'number':
      if (typeof value !== 'number' || !Number.isFinite(value))
        out.push(`${at}: not a finite number`);
      else if (value < 0) out.push(`${at}: negative`);
      return;
    case 'signed':
      if (typeof value !== 'number' || !Number.isFinite(value))
        out.push(`${at}: not a finite number`);
      return;
    case 'bool':
      if (typeof value !== 'boolean') out.push(`${at}: not a boolean`);
      return;
    case 'literal':
      if (value !== rule.value) out.push(`${at}: not version ${rule.value}`);
      return;
    case 'list':
      if (!Array.isArray(value)) {
        out.push(`${at}: not a list`);
        return;
      }
      if (value.length > rule.max) {
        out.push(`${at}: more than ${rule.max} items`);
        return;
      }
      for (let i = 0; i < value.length && !out.full; i += 1)
        check(value[i], rule.rule, `${at}[${i}]`, out);
      return;
    case 'tally':
      if (!isRecord(value)) {
        out.push(`${at}: not an object`);
        return;
      }
      for (const key of Object.keys(value)) {
        if (out.full) return;
        if (UNSAFE_KEYS.has(key) || !rule.keys.includes(key)) out.push(`${at}: unknown field`);
        else check(value[key], count, `${at}.${key}`, out);
      }
      return;
    case 'object': {
      if (!isRecord(value)) {
        out.push(`${at}: not an object`);
        return;
      }
      for (const key of Object.keys(value)) {
        if (out.full) return;
        if (UNSAFE_KEYS.has(key) || !Object.hasOwn(rule.fields, key))
          out.push(`${at}: unknown field`);
      }
      for (const [key, sub] of Object.entries(rule.fields)) {
        if (out.full) return;
        if (!Object.hasOwn(value, key)) out.push(`${at}.${key}: missing`);
        else check(value[key], sub, `${at}.${key}`, out);
      }
      return;
    }
  }
}

/** The shape errors of a report. A report with any error must not be compared or published. */
export function validateReport(value: unknown): CheckResult {
  const errors = new Errors();
  check(value, REPORT_RULE, 'report', errors);
  return { ok: errors.list.length === 0, errors: errors.list };
}

/** `value` as a report, or an error that names the first refused field. */
export function parseReport(value: unknown): ActionReport {
  const result = validateReport(value);
  if (!result.ok) throw new Error(`invalid action report: ${result.errors.slice(0, 5).join('; ')}`);
  return value as ActionReport;
}
