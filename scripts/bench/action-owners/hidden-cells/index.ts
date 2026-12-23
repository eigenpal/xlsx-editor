// Core evidence for the readers that keep hidden rows and columns out of a command. A site that
// the inventory lacks, a control with the answer of its case, or two cases with one answer gives
// an error and no records.
import { createHash } from 'node:crypto';
import { isDeepStrictEqual } from 'node:util';
import {
  EVIDENCE_SCHEMA,
  INVENTORY_SCHEMA,
  parseEvidence,
  type Inventory,
  type OutcomeEvidence,
} from '../../action-inventory/index.ts';
import { PLANS, book, observe } from './cases.ts';
import { siteOf, sites, type Site } from './sites.ts';

const digest = (v: string | Uint8Array) => createHash('sha256').update(v).digest('hex');
const code = (v: object) => 'v-' + digest(JSON.stringify(v)).slice(0, 40);

export interface Probe {
  readonly site: Site;
  readonly variant: 'first' | 'alternate';
  readonly inputDigest: string;
  readonly expected: object;
  readonly actual: object;
  readonly control: { readonly expected: object; readonly actual: object };
}

export async function collect(): Promise<Probe[]> {
  const out: Probe[] = [];
  for (const site of sites)
    for (const [i, { layout, args, expected, control }] of PLANS[site].entries())
      out.push({
        site,
        variant: i === 0 ? 'first' : 'alternate',
        inputDigest: digest(JSON.stringify([site, digest(book(layout)), args])),
        expected,
        actual: await observe(site, layout, args),
        control: { expected: control[1], actual: await observe(site, control[0], args) },
      });
  return out;
}

export function bind(head: Inventory, probes: readonly Probe[]) {
  const errors: string[] = [];
  const records: OutcomeEvidence[] = [];
  if (head.schema !== INVENTORY_SCHEMA || !head.complete || head.skipped.length !== 0)
    return { records, errors: ['hidden-cells.incomplete'] };
  for (const site of sites) {
    const label = `hidden-cells.${site}`;
    const want = siteOf(site);
    const matches = head.consumers.filter((c) => c.id === want.id);
    const [subject] = matches;
    if (
      matches.length !== 1 ||
      !subject ||
      subject.site !== want.site ||
      subject.kind !== 'read' ||
      subject.owner !== want.owner ||
      subject.reader !== want.reader ||
      !isDeepStrictEqual(subject.adapters, ['core']) ||
      !isDeepStrictEqual(subject.states, ['active'])
    ) {
      errors.push(`${label}.drift`);
      continue;
    }
    const answers = new Set<string>();
    for (const variant of ['first', 'alternate']) {
      const check = `${label}.${variant}`;
      const rows = probes.filter((p) => p.site === site && p.variant === variant);
      const [row] = rows;
      if (rows.length !== 1 || !row) {
        errors.push(`${check}.missing-or-duplicate`);
        continue;
      }
      if (
        isDeepStrictEqual(row.control.expected, row.expected) ||
        !isDeepStrictEqual(row.control.actual, row.control.expected)
      )
        errors.push(`${check}.control`);
      if (!isDeepStrictEqual(row.actual, row.expected)) errors.push(`${check}.outcome`);
      const expected = code(row.expected);
      answers.add(expected);
      records.push({
        subject: { kind: 'consumer', id: want.id },
        fingerprint: subject.fingerprint,
        check,
        adapter: 'core',
        state: 'active',
        inputDigest: row.inputDigest,
        expected,
        actual: code(row.actual),
      });
    }
    if (answers.size !== 2) errors.push(`${label}.no-contrast`);
  }
  if (probes.length !== records.length) errors.push('hidden-cells.unbound');
  const parsed = parseEvidence({ schema: EVIDENCE_SCHEMA, records });
  if (!parsed.ok) return { records: [], errors: [...errors, ...parsed.errors] };
  return { records: errors.length ? [] : parsed.records, errors };
}

export async function runChecks(
  head: Inventory,
  _browser = false
): Promise<{ records: OutcomeEvidence[]; errors: string[] }> {
  try {
    return bind(head, await collect());
  } catch {
    return { records: [], errors: ['hidden-cells.execution'] };
  }
}
