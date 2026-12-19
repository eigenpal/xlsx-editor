// The absolute verdicts of the action work checks: one `DecisionRecord` (`../action/schema.ts`)
// for each limit (`limits.ts`), from the events of one untrusted report (`measure.ts`).
// diagnostics.md, "Diagnostic commands": "Return a failing exit status for a required gap,
// incorrect answer, breached limit or invalid report. Keep advisory warnings visible." And
// "Review a regression": "Fail deterministic regressions independently of the availability of the
// base."
//
// The order of the checks of one limit:
// 1. An inconsistent report fails with `inconsistent-total`, whatever its values.
// 2. A case that is missing, incomplete, has an incorrect result or a failed sample accepts no
//    count: `unavailable` with `missing-counter` or `incomplete-sample`. The review lists the case
//    and fails.
// 3. A missing counter is `unavailable`, `missing-counter`. Never zero.
// 4. A value that is a lower bound fails when it already breaches the limit. Otherwise it is
//    `unavailable`: `lost-event`, `unattributed-work` or `incomplete-sample`. A percentile of an
//    incomplete set is no bound, so it is always `unavailable`.
// 5. Too few samples for the statistic is `unavailable`, `insufficient-samples`.
// 6. Otherwise the bound decides. An `exact` pin under the `max` statistic holds for each sample:
//    the lowest sample must equal the pin too, so a short sample cannot hide behind the maximum.
//    A timing limit (unit `ms`) fails only on a controlled run; on an ordinary run its breach is a
//    `warn` (diagnostics.md: "Keep ordinary CI timing advisory").
//
// A reproduction names a real command (`../action-runner/options.ts`): `--trace` for a report
// with event instrumentation, `--work` for counters, and only for the `happy-dom` profile, whose
// cases that command runs. Another profile has no command yet, so its reproduction is empty until
// its runner is integrated. So is a run whose sample or warmup count the command refuses.
//
// Every string of a decision is a validated identifier of the limit or the report, and every
// decision passes `validateReport` again inside its report before the review returns it.

import {
  ARGUMENT_PATTERN,
  type ActionReport,
  type DecisionOutcome,
  type DecisionReason,
  type DecisionRecord,
  type RunRecord,
} from '../action/schema.ts';
import { validateReport } from '../action/validate.ts';
import { withinBound, type WorkLimit } from './limits.ts';
import {
  MAX_ARGUMENT_NUMBER,
  measure,
  shortenCallers,
  type CallerShare,
  type Evidence,
  type Measurement,
} from './measure.ts';

/** Why a case accepts no work count. */
export const CASE_FINDINGS = [
  'missing-case',
  'incomplete-case',
  'incorrect-result',
  'failed-action',
] as const;
export type CaseFindingReason = (typeof CASE_FINDINGS)[number];

/** A case that a limit names and whose result the review cannot accept. Fails the review. */
export interface CaseFinding {
  readonly case: string;
  readonly reason: CaseFindingReason;
}

/** One verdict and the facts that the decision record cannot hold. */
export interface Verdict {
  readonly decision: DecisionRecord;
  /** The callers left out of `decision.callers` by the cap. The peak caller is never left out. */
  readonly omittedCallers: number;
  /** The samples that measured the counter, and the root actions of the case. */
  readonly measuredSamples: number;
  readonly samples: number;
}

/** The options of a decision run. */
export interface DecideOptions {
  /** A controlled run on a quiet machine. Only then does a timing limit fail. */
  readonly controlled?: boolean;
}

/**
 * The ranges of the numbers that the work and trace commands accept
 * (`../action-runner/options.ts`). A test parses each reproduction with that command.
 */
export const REPRODUCTION_RANGES = Object.freeze({
  seed: Object.freeze([0, MAX_ARGUMENT_NUMBER] as const),
  samples: Object.freeze([1, 100] as const),
  warmup: Object.freeze([0, 10] as const),
});

const inRange = (value: number, [min, max]: readonly [number, number]): boolean =>
  Number.isSafeInteger(value) && value >= min && value <= max;

/**
 * The arguments that run `case` again with the configuration of `run`, as tokens, or none when no
 * command can run it: a profile other than `happy-dom`, or a number outside
 * `REPRODUCTION_RANGES`. Each token matches `ARGUMENT_PATTERN`.
 */
export function reproduction(run: RunRecord, caseId: string): string[] {
  if (
    run.profile !== 'happy-dom' ||
    !inRange(run.seed, REPRODUCTION_RANGES.seed) ||
    !inRange(run.samples, REPRODUCTION_RANGES.samples) ||
    !inRange(run.warmup, REPRODUCTION_RANGES.warmup)
  )
    return [];
  const tokens = [
    run.instrumentation === 'events' ? '--trace' : '--work',
    '--case',
    caseId,
    '--fixture',
    run.fixture.id,
    '--seed',
    String(run.seed),
    '--samples',
    String(run.samples),
    '--warmup',
    String(run.warmup),
    '--json',
  ];
  for (const token of tokens)
    if (!ARGUMENT_PATTERN.test(token)) throw new Error('reproduction: an argument is not allowed');
  return tokens;
}

/** The finding of `caseId` in `evidence`, or null when its result is accepted. */
export function caseFinding(evidence: Evidence, caseId: string): CaseFinding | null {
  const record = evidence.cases.get(caseId);
  if (record === undefined) return { case: caseId, reason: 'missing-case' };
  if (record.actual === null || record.actual !== record.expected)
    return { case: caseId, reason: 'incorrect-result' };
  const roots = evidence.samples.get(caseId) ?? [];
  if (roots.some((root) => evidence.failed.has(root)))
    return { case: caseId, reason: 'failed-action' };
  if (!record.complete) return { case: caseId, reason: 'incomplete-case' };
  return null;
}

/** Whether a lower bound `actual` already proves a breach of `limit`. */
const lowerBoundBreaches = (actual: number, limit: WorkLimit): boolean =>
  limit.bound === 'under' ? actual >= limit.limit : actual > limit.limit;

/** The outcome and reason of one limit, and the sample value that decided it. */
interface Outcome {
  readonly outcome: DecisionOutcome;
  readonly reason: DecisionReason | null;
  /** The lowest sample, when an exact pin failed on it. Otherwise the measured value decided. */
  readonly lowest?: NonNullable<Measurement['lowest']>;
}

/** The outcome and reason of one limit. */
function verdictOf(
  evidence: Evidence,
  limit: WorkLimit,
  measured: Measurement,
  finding: CaseFinding | null,
  controlled: boolean
): Outcome {
  if (evidence.inconsistencies.length > 0) return { outcome: 'fail', reason: 'inconsistent-total' };
  if (finding !== null)
    return {
      outcome: 'unavailable',
      reason: finding.reason === 'missing-case' ? 'missing-counter' : 'incomplete-sample',
    };
  if (measured.status === 'overflow') return { outcome: 'fail', reason: 'inconsistent-total' };
  const breach: DecisionOutcome = limit.unit === 'ms' && !controlled ? 'warn' : 'fail';
  const { actual } = measured;
  if (measured.lowerBound) {
    const bounded = limit.statistic === 'max' || limit.statistic === 'total';
    if (bounded && actual !== null && lowerBoundBreaches(actual, limit))
      return { outcome: breach, reason: 'over-limit' };
    if (measured.status === 'missing-counter' && !evidence.lost && !measured.unattributed)
      return { outcome: 'unavailable', reason: 'missing-counter' };
    return {
      outcome: 'unavailable',
      reason: evidence.lost
        ? 'lost-event'
        : measured.unattributed
          ? 'unattributed-work'
          : 'incomplete-sample',
    };
  }
  if (measured.status === 'missing-counter' || actual === null)
    return { outcome: 'unavailable', reason: 'missing-counter' };
  if (measured.status === 'insufficient-samples')
    return { outcome: 'unavailable', reason: 'insufficient-samples' };
  if (!withinBound(actual, limit.limit, limit.bound))
    return {
      outcome: breach,
      reason: limit.bound === 'exact' && actual < limit.limit ? 'under-limit' : 'over-limit',
    };
  const { lowest } = measured;
  if (
    limit.bound === 'exact' &&
    limit.statistic === 'max' &&
    lowest !== null &&
    lowest.value !== limit.limit
  )
    return { outcome: breach, reason: 'under-limit', lowest };
  if (limit.target !== null && !withinBound(actual, limit.target, limit.bound))
    return { outcome: 'warn', reason: 'over-target' };
  return { outcome: 'pass', reason: null };
}

/** The verdicts of `limits` on `evidence`, in the order of `limits`, and the case findings. */
export function decide(
  evidence: Evidence,
  limits: readonly WorkLimit[],
  options: DecideOptions = {}
): { readonly verdicts: readonly Verdict[]; readonly cases: readonly CaseFinding[] } {
  const controlled = options.controlled === true;
  const { run } = evidence.report;
  const findings = new Map<string, CaseFinding | null>();
  const verdicts = limits.map((limit): Verdict => {
    if (!findings.has(limit.case)) findings.set(limit.case, caseFinding(evidence, limit.case));
    const finding = findings.get(limit.case) ?? null;
    const measured = measure(evidence, limit, limit.statistic);
    const { outcome, reason, lowest } = verdictOf(evidence, limit, measured, finding, controlled);
    // A short sample reports its own value and callers, never those of the maximum.
    const shares: readonly CallerShare[] = lowest?.callers ?? measured.callers;
    const shortened = shortenCallers(shares, lowest ? lowest.peakCaller : measured.peakCaller);
    const accepted = finding === null && evidence.inconsistencies.length === 0;
    const decision: DecisionRecord = {
      case: limit.case,
      seed: run.seed,
      phase: limit.phase,
      owner: limit.owner,
      callers: shortened.callers,
      counter: limit.counter,
      unit: limit.unit,
      actual: accepted ? (lowest?.value ?? measured.actual) : null,
      target: limit.target,
      limit: limit.limit,
      bound: limit.bound,
      baseline: 'unavailable',
      delta: null,
      outcome,
      reason,
      // A seed or count past `MAX_ARGUMENT_NUMBER` already fails the report as inconsistent.
      reproduce: evidence.inconsistencies.includes('unbounded-argument')
        ? []
        : reproduction(run, limit.case),
    };
    return {
      decision,
      omittedCallers: shortened.omitted,
      measuredSamples: measured.measuredSamples,
      samples: measured.samples,
    };
  });
  const cases = [...findings.values()].filter((finding) => finding !== null);
  return { verdicts, cases };
}

/**
 * Throws unless `decisions` pass the report check inside `report`. The review checks its own
 * output as untrusted data before a caller prints it.
 */
export function assertDecisions(report: ActionReport, decisions: readonly DecisionRecord[]): void {
  const checked = validateReport({ ...report, decisions });
  if (!checked.ok)
    throw new Error(`action review: invalid decisions: ${checked.errors.slice(0, 5).join('; ')}`);
}
