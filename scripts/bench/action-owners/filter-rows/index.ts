// The executed checks of the reads that the notices about new rows of a filtered list make, for
// the action coverage (`scripts/bench/action-runner/coverage.ts`). Every site is a core site, so
// `browser` adds nothing.
//
// `cases.ts` measures one exported function at a time, at two sizes and with cold and warm
// indexes. `route.ts` runs the commands of a real editor. A record holds the part of a case that
// its site made: the calls, the index builds, the cells looked up, the rows visited, and what the
// notices then say. A site needs two cases with two outcomes, and the route must reach it.
//
// The sites are in three groups with their own cases and route: the notices (`sites.ts`), the count
// of a new row in the totals of the workbook (`count-sites.ts`), and the search for the records that
// a changed key takes out of their total (`change-sites.ts`). A helper of the count keeps
// its answer for a sheet revision, so some of its sites run and read nothing (`KEPT_SITES`). Their
// records say so, and a read there is a changed outcome.
//
// One missing, changed or unplanned read gives an error and no records. An error names a check or
// a site, never a value.

import { createHash } from 'node:crypto';
import { isDeepStrictEqual } from 'node:util';
import { readZip } from '../../../../packages/ooxml-core/src/zip.ts';
import {
  EVIDENCE_SCHEMA,
  INVENTORY_SCHEMA,
  parseEvidence,
  type Inventory,
  type OutcomeEvidence,
} from '../../action-inventory/index.ts';
import { CASES, runCase, type Outcome, type Result } from './cases.ts';
import { CHANGE_CASES, runChangeCase, runChangeRoute } from './change-cases.ts';
import { CHANGE_SITES } from './change-sites.ts';
import { COUNT_CASES, runCountCase } from './count-cases.ts';
import { runCountRoute } from './count-route.ts';
import { COUNT_SITES, KEPT_SITES } from './count-sites.ts';
import { REACHED, reachOf, runRoute, type RouteResult } from './route.ts';
import type { Told, ToldCount } from './run.ts';
import { NOTICE_SITES, type SiteGroup } from './sites.ts';
import type { Read } from './trace.ts';

const digest = (v: string | Uint8Array) => createHash('sha256').update(v).digest('hex');
const code = (v: object) => 'v-' + digest(JSON.stringify(v)).slice(0, 40);

/**
 * The digest of each part of a workbook. The zip writer keeps the local time of an entry, so the
 * bytes of one workbook differ between two time zones.
 */
function bookDigest(bytes: Uint8Array) {
  const zip = readZip(bytes);
  if (!zip.ok) throw new Error('filter-rows.zip');
  return [...zip.entries].map(([name, part]) => [name, digest(part)]);
}

export interface Observed<T extends object = Told> {
  readonly results: readonly Result<T>[];
  readonly route: RouteResult;
}

/** The sites of one group, with the names of their cases. */
export interface Checked extends SiteGroup {
  /** The start of each check name. */
  readonly prefix: string;
  readonly cases: readonly string[];
  /** The sites that must read nothing. */
  readonly kept: ReadonlySet<string>;
}
export const NOTICES: Checked = {
  ...NOTICE_SITES,
  prefix: 'filter-rows',
  cases: CASES.map((k) => k.name),
  kept: new Set(),
};
export const COUNT: Checked = {
  ...COUNT_SITES,
  prefix: 'filter-rows.count',
  cases: COUNT_CASES.map((k) => k.name),
  kept: KEPT_SITES,
};
export const CHANGE: Checked = {
  ...CHANGE_SITES,
  prefix: 'filter-rows.change',
  cases: CHANGE_CASES.map((k) => k.name),
  kept: new Set(),
};

export async function collect(): Promise<Observed> {
  return { results: CASES.map(runCase), route: await runRoute() };
}
export async function collectCount(): Promise<Observed<ToldCount>> {
  return { results: COUNT_CASES.map(runCountCase), route: await runCountRoute() };
}
export async function collectChange(): Promise<Observed<ToldCount>> {
  return { results: CHANGE_CASES.map(runChangeCase), route: await runChangeRoute() };
}

const has = (outcomes: readonly Outcome<object>[], site: string) =>
  outcomes.some((o) => o.reads.some((r) => r.sites.includes(site)));

/** The part of an outcome that `site` made: its own calls in order, and what the notices say. */
const partOf = (outcomes: readonly Outcome<object>[], site: string) =>
  outcomes.map(({ told, reads }) => {
    const own = reads.filter((r) => r.sites.includes(site));
    return {
      told,
      calls: own.length,
      reads: own.map(({ builds, cells, at, rows, walked, kept }) => [
        ...[builds, cells, at, rows],
        ...(walked === undefined ? [] : [{ walked }]),
        ...(kept ? ['kept'] : []),
      ]),
    };
  });

/** What the editor did at a site. A kept site also tells that none of its calls read an index. */
function reachedAt(site: string, { kept }: Checked, reads: readonly Read[]) {
  const reach = reachOf(site, reads);
  if (!kept.has(site)) return { want: REACHED, got: reach };
  const read = reads.some((r) => r.sites.includes(site) && !r.kept);
  return { want: { ...REACHED, read: false }, got: { ...reach, read } };
}

/** The sites of the source files in `head` that differ from the reviewed list. */
export function drift(head: Inventory, { files, sites, prefix }: Checked = NOTICES): string[] {
  const errors: string[] = [];
  const listed = head.consumers.filter((c) => files.some((f) => c.site.startsWith(`${f}#`)));
  const known = new Map(sites.map((s) => [s.id, s]));
  for (const c of listed) if (!known.has(c.id)) errors.push(`${prefix}.new-site`);
  for (const s of sites) {
    const own = listed.filter((c) => c.id === s.id);
    const [c] = own;
    const helper = c?.via[0]?.split('#')[1] ?? null;
    if (
      own.length !== 1 ||
      !c ||
      c.kind !== 'read' ||
      c.owner !== 'store' ||
      c.reader !== `store.${s.reader}` ||
      c.site !== `${s.file}#${s.unit}` ||
      helper !== s.helper ||
      !isDeepStrictEqual(c.adapters, ['core']) ||
      !isDeepStrictEqual(c.states, ['active'])
    )
      errors.push(`${prefix}.${s.site}.drift`);
  }
  return errors;
}

export function bind(
  head: Inventory,
  { results, route }: Observed<object>,
  group: Checked = NOTICES
) {
  const { prefix } = group;
  if (head.schema !== INVENTORY_SCHEMA || !head.complete || head.skipped.length !== 0)
    return { records: [], errors: [`${prefix}.incomplete`] };
  const errors = drift(head, group);
  if (
    !isDeepStrictEqual(
      results.map((r) => r.name),
      group.cases
    )
  )
    errors.push(`${prefix}.cases`);
  // The whole list: a read with no planned site, or in another order, is a change too.
  for (const r of results)
    if (!isDeepStrictEqual(r.actual, r.expected)) errors.push(`${prefix}.${r.name}.outcome`);
  if (!isDeepStrictEqual(route.actual, route.expected)) errors.push(`${prefix}.editor.outcome`);
  const inputsOf = new Map(
    results.map((r) => [r.name, r.inputs.map((i) => [bookDigest(i.bytes), i.steps])])
  );
  const routeInput = route.bytes.map(bookDigest);
  const records: OutcomeEvidence[] = [];
  for (const { site, id } of group.sites) {
    const subject = head.consumers.find((c) => c.id === id);
    if (!subject) continue;
    const outcomes = new Set<string>();
    const add = (name: string, input: unknown, expected: object, actual: object) => {
      const check = `${prefix}.${site}.${name}`;
      if (!isDeepStrictEqual(actual, expected)) errors.push(check);
      records.push({
        subject: { kind: 'consumer', id },
        fingerprint: subject.fingerprint,
        check,
        adapter: 'core',
        state: 'active',
        inputDigest: digest(JSON.stringify([check, input])),
        expected: code(expected),
        actual: code(actual),
      });
    };
    for (const { name, expected, actual } of results) {
      if (!has(expected, site)) continue;
      const want = partOf(expected, site);
      add(name, inputsOf.get(name), want, partOf(actual, site));
      outcomes.add(code(want));
    }
    if (outcomes.size < 2) errors.push(`${prefix}.${site}.no-contrast`);
    const { want, got } = reachedAt(site, group, route.reads);
    add('editor', routeInput, want, got);
  }
  const parsed = parseEvidence({ schema: EVIDENCE_SCHEMA, records });
  if (!parsed.ok) return { records: [], errors: [...errors, ...parsed.errors] };
  return { records: errors.length ? [] : parsed.records, errors };
}

export async function runChecks(
  head: Inventory,
  _browser = false
): Promise<{ records: OutcomeEvidence[]; errors: string[] }> {
  try {
    const notices = bind(head, await collect());
    const count = bind(head, await collectCount(), COUNT);
    const change = bind(head, await collectChange(), CHANGE);
    return {
      records: [...notices.records, ...count.records, ...change.records],
      errors: [...notices.errors, ...count.errors, ...change.errors],
    };
  } catch {
    return { records: [], errors: ['filter-rows.execution'] };
  }
}
