// The executed checks of the table op sites, for the action coverage
// (`scripts/bench/action-runner/coverage.ts`). `runChecks` runs every case on each call, in this
// process, and binds each verified record to the fingerprint that the inventory gives its site
// now. Every site is a core site, so `browser` adds nothing.
//
// The sites are a fixed list (`SITES`): a site that the inventory no longer lists, or lists with
// another kind, other adapters or other states, is an error, so a drift of the source fails. An
// error names a check ID or a site label, never a path, a name, or a value. The outcome codes
// are digests.

import { createHash } from 'node:crypto';
import {
  parseEvidence,
  subjectsOf,
  type Inventory,
  type OutcomeEvidence,
} from '../../action-inventory/index.ts';
import { SOURCE_CASES } from './cases.ts';
import { runCases, verifyChecks } from './checks.ts';
import { faultControls } from './faults.ts';
import { SITES } from './sites.ts';

const digest = (text: string) => createHash('sha256').update(text).digest('hex');
/** An outcome code: the outcome stays inside the digest. */
const code = (text: string) => 'v-' + digest(text).slice(0, 40);

const sameList = (a: readonly string[], b: readonly string[]) =>
  a.length === b.length && a.every((x, i) => x === b[i]);

/** The checks of the sites, bound to `head`. */
export async function runChecks(
  head: Inventory,
  browser: boolean
): Promise<{ records: OutcomeEvidence[]; errors: string[] }> {
  void browser;
  const subjects = subjectsOf(head);
  const errors: string[] = [];
  for (const [id, site] of Object.entries(SITES)) {
    const s = subjects.get(id);
    if (!s) errors.push(`${site.label}: the inventory does not list the site`);
    else if (
      s.kind !== site.kind ||
      !sameList(s.adapters, site.adapters) ||
      !sameList(s.states, site.states)
    )
      errors.push(`${site.label}: the inventory lists another kind, adapters or states`);
  }
  const records = runCases(SOURCE_CASES);
  errors.push(...verifyChecks(records));
  // A seeded absence or a wrong destination that its check does not detect is an error.
  for (const f of faultControls())
    if (!f.detected) errors.push(`table-ops.fault.${f.control}: the check does not detect it`);
  const evidence: OutcomeEvidence[] = [];
  for (const r of records) {
    const s = subjects.get(r.id);
    if (!s) continue;
    evidence.push({
      subject: { kind: s.kind, id: r.id },
      fingerprint: s.fingerprint,
      check: r.check,
      adapter: 'core',
      state: r.state,
      inputDigest: r.inputDigest,
      expected: code(r.expected),
      actual: code(r.actual),
    });
  }
  const parsed = parseEvidence({ schema: 1, records: evidence });
  if (!parsed.ok) return { records: [], errors: errors.concat(parsed.errors) };
  return { records: parsed.records, errors };
}
