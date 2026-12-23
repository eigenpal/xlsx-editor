// The executed checks of a double-click on the grid, for the action coverage
// (`scripts/bench/action-runner/coverage.ts`). The routes belong to core, and both adapters reach
// them, so `runChecks` runs the browser checks only with `browser`: one bounded child process for
// each adapter, one after the other (`run.ts`). The end of a series of clicks is an adapter check
// too, in a child process with a DOM of its own (`series.ts`), and so is the start and the end of a
// refusal (`lift-adapters.ts`), and so is the button that opens the full messages
// (`details-adapters.ts`). Without `browser` it runs the core checks of the held status strip
// (`hold.ts`), of the refusal that stays in view (`lift.ts`), and of the open messages
// (`details.ts`) alone, and checks the sites.
//
// It follows the number format dialog owner. The output of a child is untrusted data: it must
// hold one row for each case of `cases.ts`, in order, with the input digest that this process
// computes and an observation of exactly the fields of `Observation`. A control row must equal
// the exact observation of its fault, and never becomes evidence. A route row becomes one record
// at the current fingerprint of the route. Any error in an adapter gives no record of it.

import { spawnSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { join } from 'node:path';
import {
  parseEvidence,
  subjectsOf,
  type Inventory,
  type OutcomeEvidence,
} from '../../action-inventory/index.ts';
import { childOutput } from '../format-dialog/index.ts';
import {
  ADAPTERS,
  ALL_CASES,
  OWNER,
  ROUTES,
  STATES,
  clickWorkbook,
  expectedOf,
  faultOf,
  inputDigest,
  type ClickAdapter,
  type Observation,
} from './cases.ts';
import { buttonRecords } from './details-adapters.ts';
import { detailsRecords } from './details.ts';
import { holdRecords } from './hold.ts';
import { refusalRecords } from './lift-adapters.ts';
import { liftRecords } from './lift.ts';
import { seriesRecords } from './series.ts';

const RUNNER = join(import.meta.dir, 'run.ts');
const ROOT = join(import.meta.dir, '../../../..');
/** The longest run of one adapter. The child's own watchdog stops its browser before. */
const TIMEOUT_MS = 900_000;
const MAX_OUTPUT = 256 * 1024;
const MAX_TEXT = 256;

const text = (v: unknown) => typeof v === 'string' && v.length <= MAX_TEXT;
const textOrNull = (v: unknown) => v === null || text(v);
const flag = (v: unknown) => typeof v === 'boolean';
const count = (v: unknown) => Number.isSafeInteger(v);

/** The fields of an observation, in the order of its outcome digest, each with its shape. */
const FIELDS: Readonly<Record<keyof Observation, (v: unknown) => boolean>> = {
  doubleClicks: count,
  canvasRemoved: flag,
  opened: textOrNull,
  selection: text,
  refusal: textOrNull,
  revisionDelta: count,
  changeEvents: count,
  rejectionEvents: count,
  cells: text,
  bytesSame: flag,
};
const NAMES = Object.keys(FIELDS) as (keyof Observation)[];

const isRecord = (v: unknown): v is Record<string, unknown> =>
  typeof v === 'object' && v !== null && !Array.isArray(v);
const sameKeys = (v: Record<string, unknown>, keys: readonly string[]) =>
  Object.keys(v).length === keys.length && keys.every((k) => Object.hasOwn(v, k));

function observationOf(v: unknown): Observation | null {
  if (!isRecord(v) || !sameKeys(v, NAMES)) return null;
  return NAMES.every((name) => FIELDS[name](v[name])) ? (v as unknown as Observation) : null;
}

/** An outcome code: the observation stays inside the digest. */
export const outcomeCode = (o: Observation): string =>
  'v-' +
  createHash('sha256')
    .update(JSON.stringify(NAMES.map((n) => [n, o[n]])))
    .digest('hex')
    .slice(0, 40);

/** The records of one adapter's run output, bound to `head`. Errors hold fixed text only. */
export function recordsOfRun(
  head: Inventory,
  adapter: ClickAdapter,
  output: unknown
): { records: OutcomeEvidence[]; errors: string[] } {
  const fail = (code: string) => ({ records: [], errors: [`${OWNER}.${adapter}: ${code}`] });
  if (!isRecord(output) || !sameKeys(output, ['schema', 'adapter', 'rows'])) return fail('shape');
  if (output.schema !== 1 || output.adapter !== adapter) return fail('schema');
  const rows = output.rows;
  if (!Array.isArray(rows) || rows.length !== ALL_CASES.length) return fail('row-count');
  const subjects = subjectsOf(head);
  if (Object.values(ROUTES).some((id) => !subjects.has(id))) return fail('no-route');
  const records: OutcomeEvidence[] = [];
  const errors: string[] = [];
  const bytes = clickWorkbook();
  for (const [i, k] of ALL_CASES.entries()) {
    const row: unknown = rows[i];
    const label = `${OWNER}.${adapter} ${k.check}`;
    if (
      !isRecord(row) ||
      !sameKeys(row, ['check', 'state', 'inputDigest', 'observation', 'error']) ||
      row.check !== k.check ||
      row.state !== k.state
    )
      return fail('row-shape');
    const digest = inputDigest(adapter, k, bytes);
    if (row.inputDigest !== digest) return fail('input-digest');
    if (row.error !== null) {
      errors.push(`${label}: did not run`);
      continue;
    }
    const observed = observationOf(row.observation);
    if (!observed) return fail('observation-shape');
    const actual = outcomeCode(observed);
    const fault = faultOf(k);
    if (fault) {
      if (actual !== outcomeCode(fault)) errors.push(`${label}: control undetected`);
      continue;
    }
    const expected = outcomeCode(expectedOf(k));
    if (actual !== expected) errors.push(`${label}: outcome is not verified`);
    const subject = subjects.get(ROUTES[k.flow])!;
    records.push({
      subject: { kind: subject.kind, id: subject.id },
      fingerprint: subject.fingerprint,
      check: k.check,
      adapter,
      state: k.state,
      inputDigest: digest,
      expected,
      actual,
    });
  }
  if (errors.length > 0) return { records: [], errors };
  const parsed = parseEvidence({ schema: 1, records });
  return parsed.ok ? { records: parsed.records, errors: [] } : fail('evidence');
}

/** The site errors of `head`: the inventory must list each route as this owner covers it. */
export function siteErrors(head: Inventory): string[] {
  const subjects = subjectsOf(head);
  return [...new Set(Object.values(ROUTES))].flatMap((id) => {
    const s = subjects.get(id);
    if (!s) return [`${OWNER}.site: the inventory does not list a site`];
    return s.kind === 'route' &&
      s.adapters.join() === ADAPTERS.join() &&
      s.states.join() === STATES.join()
      ? []
      : [`${OWNER}.site: the inventory lists another kind, adapters or states`];
  });
}

/** The checks of the routes, bound to `head`. The browser runs only with `browser`. */
export async function runChecks(
  head: Inventory,
  browser: boolean
): Promise<{ records: OutcomeEvidence[]; errors: string[] }> {
  const core = [holdRecords(head), liftRecords(head), detailsRecords(head)];
  const errors = [...siteErrors(head), ...core.flatMap((checks) => checks.errors)];
  const records: OutcomeEvidence[] = core.flatMap((checks) => checks.records);
  if (!browser) return { records, errors };
  for (const checks of [seriesRecords(head), refusalRecords(head), buttonRecords(head)]) {
    records.push(...checks.records);
    errors.push(...checks.errors);
  }
  for (const adapter of ADAPTERS) {
    const run = childOutput(
      spawnSync(process.execPath, [RUNNER, '--adapter', adapter], {
        cwd: ROOT,
        timeout: TIMEOUT_MS,
        killSignal: 'SIGKILL',
        maxBuffer: MAX_OUTPUT,
        stdio: ['ignore', 'pipe', 'inherit'],
      })
    );
    if (run.error) {
      errors.push(`${OWNER}.${adapter}: ${run.error}`);
      continue;
    }
    const mapped = recordsOfRun(head, adapter, run.output);
    records.push(...mapped.records);
    errors.push(...mapped.errors);
  }
  return { records, errors };
}
