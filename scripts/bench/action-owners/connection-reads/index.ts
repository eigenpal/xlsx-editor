// Core evidence only. Run these checks against the same source as the inventory.
// Fail closed on missing cases, altered controls, unreadable outcomes or site drift.
import { createHash } from 'node:crypto';
import { isDeepStrictEqual } from 'node:util';
import {
  EVIDENCE_SCHEMA,
  INVENTORY_SCHEMA,
  parseEvidence,
  type Inventory,
  type OutcomeEvidence,
} from '../../action-inventory/index.ts';
import { SITES, siteId, sites, states, type Site } from './sites.ts';
import type { Probe } from './case.ts';

const digest = (v: string | Uint8Array) => createHash('sha256').update(v).digest('hex');
const code = (v: object) => 'v-' + digest(JSON.stringify(v)).slice(0, 40);

function contract(site: Site) {
  switch (site) {
    case 'listen':
      return { variants: ['disconnect', 'replace'], controls: ['retain', 'wake'] };
    case 'height':
      return { variants: ['grow', 'shrink'], controls: ['walk', 'reused-view'] };
    case 'held':
      return { variants: ['kept', 'released'], controls: ['extra-read', 'untyped'] };
    default:
      return { variants: ['first', 'alternate'], controls: ['extra-read', 'wrong-input'] };
  }
}

export function bind(head: Inventory, probes: readonly Probe[]) {
  const errors: string[] = [];
  const records: OutcomeEvidence[] = [];
  if (head.schema !== INVENTORY_SCHEMA || !head.complete || head.skipped.length !== 0)
    return { records, errors: ['connection-reads.incomplete'] };
  for (const site of sites) {
    const [file, name, reader] = SITES[site];
    const id = siteId(site);
    const matches = head.consumers.filter((s) => s.id === id);
    const subject = matches[0];
    const label = 'connection-reads.' + site;
    const subscription = site === 'listen';
    if (
      matches.length !== 1 ||
      !subject ||
      subject.site !== 'packages/core/src/' + file + '.ts#' + name ||
      subject.kind !== (subscription ? 'subscription' : 'read') ||
      subject.reader !== reader ||
      subject.owner !== (subscription ? 'editor' : 'store') ||
      !isDeepStrictEqual(subject.adapters, ['core']) ||
      !isDeepStrictEqual(subject.states, states(site))
    ) {
      errors.push(label + '.drift');
      continue;
    }
    const { variants, controls } = contract(site);
    for (const state of states(site)) {
      const expectedCodes = new Set<string>();
      for (const variant of variants) {
        const check = label + '.' + state + '.' + variant;
        const rows = probes.filter(
          (p) => p.site === site && p.state === state && p.variant === variant
        );
        const row = rows[0];
        if (
          rows.length !== 1 ||
          !row ||
          !row.books.length ||
          !row.books.every((b) => b.byteLength) ||
          !row.expected ||
          !row.actual
        ) {
          errors.push(check + '.missing-or-duplicate');
          continue;
        }
        if (
          !isDeepStrictEqual(
            row.controls.map((c) => c.name),
            controls
          ) ||
          row.controls.some(
            (c) =>
              !c.expected ||
              !c.actual ||
              isDeepStrictEqual(c.expected, row.expected) ||
              !isDeepStrictEqual(c.actual, c.expected)
          )
        ) {
          errors.push(check + '.control');
          continue;
        }
        const expected = code(row.expected);
        const actual = code(row.actual);
        if (!isDeepStrictEqual(row.actual, row.expected) || actual !== expected)
          errors.push(check + '.outcome');
        expectedCodes.add(expected);
        records.push({
          subject: { kind: 'consumer', id },
          fingerprint: subject.fingerprint,
          check,
          adapter: 'core',
          state,
          inputDigest: digest(JSON.stringify([check, row.books.map(digest), row.args])),
          expected,
          actual,
        });
      }
      if (expectedCodes.size !== 2) errors.push(label + '.' + state + '.no-contrast');
    }
  }
  if (probes.length !== records.length) errors.push('connection-reads.unbound');
  const parsed = parseEvidence({ schema: EVIDENCE_SCHEMA, records });
  if (!parsed.ok) return { records: [], errors: [...errors, ...parsed.errors] };
  return { records: errors.length ? [] : parsed.records, errors };
}

export async function collect(): Promise<Probe[]> {
  const { readCases } = await import('./reads.ts');
  const { heldCases } = await import('./held.ts');
  const { heightCases } = await import('./height.ts');
  const { lifecycleCases } = await import('./lifecycle.ts');
  return [
    ...(await readCases()),
    ...(await heldCases()),
    ...(await heightCases()),
    ...(await lifecycleCases()),
  ];
}

export async function runChecks(
  head: Inventory,
  _browser = false
): Promise<{ records: OutcomeEvidence[]; errors: string[] }> {
  try {
    return bind(head, await collect());
  } catch {
    return { records: [], errors: ['connection-reads.execution'] };
  }
}
