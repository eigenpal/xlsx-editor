// The executed checks of the stale calculation flag site (`cases.ts`), for the action coverage
// (`scripts/bench/action-runner/coverage.ts`). `runChecks` runs every case on each call, in this
// process, and binds each record to the fingerprint that the inventory gives the site now. The
// site is a core site, so `browser` adds nothing.
//
// The site is listed by hand (`SITE`): when the inventory does not list it, or lists it with
// another kind, other adapters or other states, the run gives an error and no record. The site
// is verified only when every case observes its expected outcome, and the cases hold a positive
// case and a control with another outcome. An error names a check ID, never a path or a value.

import {
  parseEvidence,
  subjectsOf,
  type Inventory,
  type OutcomeEvidence,
} from '../../action-inventory/index.ts';
import { CASES, SITE, inputDigest, observe, outcomeOf, type Flag, type FlagCase } from './cases.ts';

/** One run of one case: the outcome that it requires and the outcome that it observed. */
export interface FlagRun {
  readonly k: FlagCase;
  readonly actual: string;
}

/** Run `cases` with `flag` in place of the site: a test passes a fault. */
export function runCases(cases: readonly FlagCase[] = CASES, flag?: Flag): FlagRun[] {
  return cases.map((k) => ({ k, actual: outcomeOf(k, observe(k, flag)) }));
}

/** The problems of `runs`: a failed case, or no positive case and control with two outcomes. */
export function verifyRuns(runs: readonly FlagRun[]): string[] {
  const problems: string[] = [];
  for (const r of runs)
    if (r.actual !== r.k.expected) problems.push(`calc-flag: ${r.k.check} ${r.actual}`);
  const roles = new Set(runs.map((r) => r.k.role));
  if (!roles.has('positive') || !roles.has('control'))
    problems.push('calc-flag: no positive case and control');
  if (new Set(runs.map((r) => r.k.expected)).size < 2)
    problems.push('calc-flag: no control with another outcome');
  return problems;
}

/** The checks of the site, bound to `head`. */
export async function runChecks(
  head: Inventory,
  browser: boolean,
  runs: readonly FlagRun[] = runCases()
): Promise<{ records: OutcomeEvidence[]; errors: string[] }> {
  void browser;
  const s = subjectsOf(head).get(SITE);
  if (!s) return { records: [], errors: ['calc-flag: the inventory does not list the site'] };
  if (s.kind !== 'consumer' || s.adapters.join() !== 'core' || s.states.join() !== 'active')
    return {
      records: [],
      errors: ['calc-flag: the inventory lists another kind, adapters or states'],
    };
  const errors = verifyRuns(runs);
  const records: OutcomeEvidence[] = runs.map((r) => ({
    subject: { kind: s.kind, id: SITE },
    fingerprint: s.fingerprint,
    check: r.k.check,
    adapter: 'core',
    state: 'active',
    inputDigest: inputDigest(r.k),
    expected: r.k.expected,
    actual: r.actual,
  }));
  const parsed = parseEvidence({ schema: 1, records });
  if (!parsed.ok) return { records: [], errors: errors.concat(parsed.errors) };
  return { records: parsed.records, errors };
}
