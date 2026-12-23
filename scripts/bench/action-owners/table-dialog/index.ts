// The executed checks of the table dialog (`packages/core/src/editor/table-dialog.ts`, and the
// `TableDialog` and `DialogHost` parts of both adapters), for the action coverage
// (`scripts/bench/action-runner/coverage.ts`). There are three groups:
//
// - `core-checks.ts`: the model and the filter notice in a real editor, on every call.
// - `probe-cases.ts` and `probe.ts`: the listeners and the readers of the adapter parts, in a
//   child process with its own DOM for each adapter. Only with `browser`.
// - `browser-cases.ts` and `run.ts`: the routes, with real input in a real browser, in a child
//   process for each adapter. Only with `browser`.
//
// Each check states what it must give before it runs. A fault row runs a check again with a
// fault and must differ, or the check is an error. A child is untrusted: it gives a value for each
// row of the fixed list, in order, and this process compares them. A child that does not start,
// ends by a signal or with another status, or prints another shape gives no record.
//
// A record names the current fingerprint of its subject. A subject that the inventory does not
// list as the checks state it, or that has no record for one of its adapters and states, is an
// error. Errors hold check names, adapters and fixed codes only.

import { spawnSync } from 'node:child_process';
import { join } from 'node:path';
import { isDeepStrictEqual } from 'node:util';
import {
  EVIDENCE_SCHEMA,
  parseEvidence,
  subjectsOf,
  type Adapter,
  type Inventory,
  type OutcomeEvidence,
  type SubjectState,
} from '../../action-inventory/index.ts';
import { sha256 } from '../../action-inventory/redact.ts';
import { outcomeCode } from '../cell-text/index.ts';
import { book, type BookKey } from './book.ts';
import { FAULTS, PAGE_ADAPTERS, RUNS, routeOf, type PageAdapter } from './browser-cases.ts';
import { CORE_CHECKS, CORE_SITES, FAULTS as CORE_FAULTS, runCheck } from './core-checks.ts';
import { PROBE_CHECKS, ROWS } from './probe-cases.ts';

const ROOT = join(import.meta.dir, '../../../..');
const MAX_OUTPUT = 512 * 1024;

/** One executed check: its subjects, its input, and what it must give and gave. */
export interface Row {
  readonly name: string;
  readonly adapter: Adapter;
  readonly state: SubjectState;
  readonly sites: readonly string[];
  readonly book: BookKey;
  /** The rest of the input, as plain JSON. */
  readonly input: unknown;
  readonly want: unknown;
  readonly seen: unknown;
}

const isRecord = (v: unknown): v is Record<string, unknown> =>
  typeof v === 'object' && v !== null && !Array.isArray(v);
/** The value with the keys of each object in one order, so its digest does not depend on them. */
const ordered = (v: unknown): unknown =>
  Array.isArray(v)
    ? v.map(ordered)
    : isRecord(v)
      ? Object.fromEntries(
          Object.keys(v)
            .sort()
            .map((k) => [k, ordered(v[k])])
        )
      : (v ?? null);

const digests = new Map<BookKey, string>();
function bookDigest(key: BookKey): string {
  const known = digests.get(key) ?? sha256(Buffer.from(book(key)).toString('hex'));
  digests.set(key, known);
  return known;
}

/** The records of `rows`, bound to `head`, and an error for each row that gave another value. */
export function bindRows(head: Inventory, rows: readonly Row[]) {
  const subjects = subjectsOf(head);
  const records: OutcomeEvidence[] = [];
  const errors: string[] = [];
  for (const row of rows) {
    const check = `table-dialog.${row.adapter}.${row.name}`;
    if (!isDeepStrictEqual(ordered(row.seen), ordered(row.want))) {
      errors.push(`${check}: another outcome`);
      continue;
    }
    for (const id of row.sites) {
      const subject = subjects.get(id);
      if (!subject?.adapters.includes(row.adapter) || !subject.states.includes(row.state)) {
        errors.push(`${check}: the inventory lists no such site`);
        continue;
      }
      records.push({
        subject: { kind: subject.kind, id },
        fingerprint: subject.fingerprint,
        check,
        adapter: row.adapter,
        state: row.state,
        inputDigest: sha256(
          JSON.stringify([check, row.state, bookDigest(row.book), ordered(row.input)])
        ),
        expected: outcomeCode(ordered(row.want)),
        actual: outcomeCode(ordered(row.seen)),
      });
    }
  }
  const has = new Set(records.map((r) => `${r.subject.id} ${r.adapter} ${r.state}`));
  const ran = new Set(rows.map((r) => r.adapter));
  for (const id of new Set(rows.flatMap((r) => r.sites))) {
    const subject = subjects.get(id);
    for (const adapter of subject?.adapters ?? [])
      for (const state of subject!.states)
        if (ran.has(adapter) && !has.has(`${id} ${adapter} ${state}`))
          errors.push(`table-dialog.${adapter}: ${subject!.owner} has no check for ${state}`);
  }
  const parsed = parseEvidence({ schema: EVIDENCE_SCHEMA, records });
  if (parsed.ok) return { records: parsed.records, errors };
  return { records: [], errors: [...errors, ...parsed.errors.map((e) => `table-dialog: ${e}`)] };
}

async function coreRows() {
  const rows: Row[] = [];
  const errors: string[] = [];
  for (const k of CORE_CHECKS)
    rows.push({
      ...k,
      adapter: 'core',
      sites: [CORE_SITES[k.site]],
      input: null,
      seen: await runCheck(k),
    });
  for (const { fault, names } of CORE_FAULTS)
    for (const k of CORE_CHECKS.filter((c) => names.includes(c.name)))
      if (isDeepStrictEqual(await runCheck(k, fault), k.want))
        errors.push(`table-dialog.core.${k.name}: ${fault} undetected`);
  return { rows, errors };
}

/** The JSON of one bounded child, or null. */
function child(script: string, args: readonly string[], timeout: number): unknown {
  const run = spawnSync(process.execPath, [join(import.meta.dir, script), ...args], {
    cwd: ROOT,
    timeout,
    killSignal: 'SIGKILL',
    maxBuffer: MAX_OUTPUT,
    stdio: ['ignore', 'pipe', 'ignore'],
  });
  if (run.error || run.signal !== null || run.status !== 0) return null;
  try {
    return JSON.parse(run.stdout.toString('utf8'));
  } catch {
    return null;
  }
}

/** The rows of the listener probe from its output: a value for each row of `ROWS`. */
export function probeRows(adapter: PageAdapter, output: unknown) {
  const rows: Row[] = [];
  if (!Array.isArray(output) || output.length !== ROWS.length)
    return { rows, errors: [`table-dialog.${adapter}: the probe did not run`] };
  const errors: string[] = [];
  ROWS.forEach(({ name, fault }, i) => {
    const k = PROBE_CHECKS.find((c) => c.name === name)!;
    const seen: unknown = output[i];
    if (fault === null) rows.push({ ...k, adapter, sites: k.sites(adapter), input: null, seen });
    else if (isDeepStrictEqual(ordered(seen), ordered(k.want)))
      errors.push(`table-dialog.${adapter}.${name}: ${fault} undetected`);
  });
  return { rows, errors };
}

/** The rows of the browser run from its output: an observation for each row of `RUNS`. */
export function browserRows(adapter: PageAdapter, output: unknown) {
  const rows: Row[] = [];
  const ran =
    isRecord(output) && output.schema === 1 && output.adapter === adapter ? output.rows : null;
  if (!Array.isArray(ran) || ran.length !== RUNS.length)
    return { rows, errors: [`table-dialog.${adapter}: the browser did not run`] };
  const errors: string[] = [];
  RUNS.forEach(({ case: k, fault }, i) => {
    const row: unknown = ran[i];
    const seen = isRecord(row) && row.name === k.name && row.fault === fault && row.observation;
    if (!isRecord(seen)) {
      errors.push(`table-dialog.${adapter}.${k.name}: did not run`);
      return;
    }
    if (fault === null) {
      const sites = k.sites.map((site) => routeOf(adapter, site));
      rows.push({ ...k, adapter, sites, input: [k.at, k.steps], seen });
      return;
    }
    const { differs } = FAULTS.find((f) => f.fault === fault && f.name === k.name)!;
    if (differs.some((field) => !Object.hasOwn(seen, field) || seen[field] === k.want[field]))
      errors.push(`table-dialog.${adapter}.${k.name}: ${fault} undetected`);
  });
  return { rows, errors };
}

/** Run the checks of the table dialog. The adapters run only with `browser`, one at a time. */
export async function runChecks(
  head: Inventory,
  browser: boolean
): Promise<{ records: OutcomeEvidence[]; errors: string[] }> {
  const groups = [await coreRows()];
  if (browser)
    for (const adapter of PAGE_ADAPTERS)
      groups.push(
        probeRows(adapter, child('probe.ts', [adapter], 300_000)),
        browserRows(adapter, child('run.ts', ['--adapter', adapter], 1_200_000))
      );
  const bound = bindRows(
    head,
    groups.flatMap((g) => g.rows)
  );
  return { records: bound.records, errors: [...groups.flatMap((g) => g.errors), ...bound.errors] };
}
