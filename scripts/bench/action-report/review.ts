// The work review of one action report: the absolute verdicts (`decide.ts`), the advisory
// comparison with a base (`compare.ts`), and the exit status. The parent command
// (`bun run bench:actions --work [--compare base.json] --json`) prints a review as JSON on stdout.
//
// diagnostics.md, "Diagnostic commands": "Return a failing exit status for a required gap,
// incorrect answer, breached limit or invalid report. Keep advisory warnings visible. A comparison
// can be unavailable while independent absolute checks still run." So `failed` is true for an
// invalid head, an inconsistent head, a case finding, a `fail` verdict, or an `unavailable`
// verdict: every limit is required. A comparison never sets `failed`.
//
// The head and the base pass the same check as every other reader, `checkReport`
// (`../action/reconcile.ts`), inside `readEvidence`. A head that fails the shape check is
// invalid. A head that fails the arithmetic check is inconsistent (`reconcile`): its errors are in
// `errors` and each decision fails.
//
// The review holds only the fields that its types name, built one by one from checked values.
// It copies no object of the input report, so an unapproved field of an input cannot reach the
// output. Its decisions pass `validateReport` again inside the head report.

import type { DecisionRecord } from '../action/schema.ts';
import { compare, type CompareOptions, type Comparison } from './compare.ts';
import { assertDecisions, decide, type CaseFinding, type DecideOptions } from './decide.ts';
import { defineLimits, type WorkLimit } from './limits.ts';
import { readEvidence, type Inconsistency } from './measure.ts';

/** The version of the review output. A reader refuses another version. */
export const WORK_REVIEW_VERSION = 1 as const;

/** The verdict counts of a review. */
export interface ReviewSummary {
  readonly pass: number;
  readonly warn: number;
  readonly fail: number;
  readonly unavailable: number;
  /** The comparison entries that are `new-warning` or `worsened`. */
  readonly warnings: number;
}

/** One review. */
export interface WorkReview {
  readonly version: typeof WORK_REVIEW_VERSION;
  /** False when the head report failed its shape check. Then `errors` names the fields. */
  readonly valid: boolean;
  /**
   * The shape errors of an invalid head, or the arithmetic errors of `reconcile` for a valid one.
   * Each names a field path or record position, validated identifiers and a rule. Never a
   * string outside the report allowlists.
   */
  readonly errors: readonly string[];
  /** The arithmetic defects of the head. Each fails the review. */
  readonly inconsistencies: readonly Inconsistency[];
  readonly decisions: readonly DecisionRecord[];
  /** For each decision, the callers that the cap left out. */
  readonly omittedCallers: readonly number[];
  readonly cases: readonly CaseFinding[];
  /** The advisory comparison, or null when no base was given. */
  readonly comparison: Comparison | null;
  readonly summary: ReviewSummary;
  readonly failed: boolean;
}

export interface ReviewOptions extends DecideOptions, CompareOptions {
  /**
   * The base report as parsed JSON, untrusted. `undefined` runs no comparison. `null` means that
   * the base run failed or wrote no report: each comparison is then `missing-baseline`.
   */
  readonly base?: unknown;
}

/** The review of the parsed, untrusted `head` report against `limits`. */
export function review(
  head: unknown,
  limits: readonly WorkLimit[],
  options: ReviewOptions = {}
): WorkReview {
  const checkedLimits = defineLimits(limits);
  const read = readEvidence(head);
  if (!read.ok)
    return {
      version: WORK_REVIEW_VERSION,
      valid: false,
      errors: [...read.errors],
      inconsistencies: [],
      decisions: [],
      omittedCallers: [],
      cases: [],
      comparison: null,
      summary: { pass: 0, warn: 0, fail: 0, unavailable: 0, warnings: 0 },
      failed: true,
    };
  const evidence = read.evidence;
  const { verdicts, cases } = decide(evidence, checkedLimits, options);

  let comparison: Comparison | null = null;
  if (options.base !== undefined) {
    const base = options.base === null ? null : readEvidence(options.base);
    comparison = compare(base, evidence, checkedLimits, options);
  }

  const decisions = verdicts.map((verdict, i): DecisionRecord => {
    const entry = comparison?.entries[i];
    const compared =
      entry !== undefined &&
      entry.delta !== null &&
      (entry.status === 'new-warning' ||
        entry.status === 'worsened' ||
        entry.status === 'improved' ||
        entry.status === 'stable');
    return {
      ...verdict.decision,
      baseline: compared ? 'available' : 'unavailable',
      delta: compared ? entry.delta : null,
    };
  });
  assertDecisions(evidence.report, decisions);

  const count = (outcome: DecisionRecord['outcome']): number =>
    decisions.filter((decision) => decision.outcome === outcome).length;
  const summary: ReviewSummary = {
    pass: count('pass'),
    warn: count('warn'),
    fail: count('fail'),
    unavailable: count('unavailable'),
    warnings:
      comparison?.entries.filter(
        (entry) => entry.status === 'new-warning' || entry.status === 'worsened'
      ).length ?? 0,
  };
  return {
    version: WORK_REVIEW_VERSION,
    valid: true,
    errors: [...evidence.errors],
    inconsistencies: evidence.inconsistencies,
    decisions,
    omittedCallers: verdicts.map((verdict) => verdict.omittedCallers),
    cases,
    comparison,
    summary,
    failed:
      evidence.inconsistencies.length > 0 ||
      cases.length > 0 ||
      summary.fail > 0 ||
      summary.unavailable > 0,
  };
}
