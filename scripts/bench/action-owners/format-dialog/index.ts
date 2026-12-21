// The executed checks of the number format dialog routes, for the action coverage
// (`scripts/bench/action-runner/coverage.ts`). Every site is a route of the React or the Vue
// adapter, so `runChecks` runs the browser checks only with `browser`: one bounded child process
// for each adapter, one after the other (`run.ts`). Without `browser` it checks the sites alone.
//
// A child that fails to start, ends with a status other than 0, or ends by a signal gives no
// record, whatever it printed. The child's output is untrusted data. It must hold one row for
// each case of `cases.ts`, in order, with the input digest that this process computes for the
// case, and an observation of exactly the fields of `Observation`. A control row must equal the
// exact observation of its fault (`faultOf`) in every field, and never becomes evidence. A route row becomes one record of its inventory route, at the route's
// current fingerprint, with the expected observation of `cases.ts` and the observed one, each as
// an outcome digest. Any other shape is an error with a constant code, and an error in an adapter
// gives no record of that adapter.
//
// The sites are a fixed list (`SITES`): a route that the inventory no longer lists, or lists
// with another kind, other adapters or other states, is an error, so a drift of the source fails.

import { spawnSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { join } from 'node:path';
import {
  parseEvidence,
  subjectsOf,
  type Inventory,
  type OutcomeEvidence,
} from '../../action-inventory/index.ts';
import {
  ADAPTERS,
  ALL_CASES,
  SITES,
  expectedOf,
  faultOf,
  inputDigest,
  routeId,
  type DialogAdapter,
  type Observation,
} from './cases.ts';

const RUNNER = join(import.meta.dir, 'run.ts');
const ROOT = join(import.meta.dir, '../../../..');
/** The longest run of one adapter. The child's own watchdog stops its browser before. */
const TIMEOUT_MS = 900_000;
const MAX_OUTPUT = 256 * 1024;

/** The type of each field: a short string, a whole number, a boolean, or either one or null. */
type FieldType = 'string' | 'number' | 'boolean' | 'code' | 'flag';

/** The fields of an observation, in the order of its outcome digest, with their types. */
const FIELDS: Readonly<Record<keyof Observation, FieldType>> = {
  code: 'string',
  dispatched: 'boolean',
  revisionDelta: 'number',
  changeEvents: 'number',
  rejectionEvents: 'number',
  dialogOpen: 'boolean',
  openerEnabled: 'flag',
  targetNumFmtId: 'number',
  targetCode: 'code',
  targetXf: 'string',
  numFmtDelta: 'number',
  cellXfDelta: 'number',
  contentSame: 'boolean',
  othersFormatSame: 'boolean',
  bytesSame: 'boolean',
  refusal: 'code',
};
/** The longest string field: a cell format record of the generated workbook is short. */
const MAX_TEXT = 256;
const NAMES = Object.keys(FIELDS) as (keyof Observation)[];

const isRecord = (v: unknown): v is Record<string, unknown> =>
  typeof v === 'object' && v !== null && !Array.isArray(v);
const sameKeys = (v: Record<string, unknown>, keys: readonly string[]) =>
  Object.keys(v).length === keys.length && keys.every((k) => Object.hasOwn(v, k));

/** The observation in `v`, or null when its shape is not exactly `Observation`. */
function observationOf(v: unknown): Observation | null {
  if (!isRecord(v) || !sameKeys(v, NAMES)) return null;
  for (const name of NAMES) {
    const value = v[name];
    const type = FIELDS[name];
    const ok =
      type === 'code'
        ? value === null || (typeof value === 'string' && value.length <= MAX_TEXT)
        : type === 'flag'
          ? value === null || typeof value === 'boolean'
          : type === 'number'
            ? Number.isSafeInteger(value)
            : type === 'string'
              ? typeof value === 'string' && value.length <= MAX_TEXT
              : typeof value === 'boolean';
    if (!ok) return null;
  }
  return v as unknown as Observation;
}

/** An outcome code: the observation stays inside the digest. */
export const outcomeCode = (o: Observation): string =>
  'v-' +
  createHash('sha256')
    .update(JSON.stringify(NAMES.map((n) => [n, o[n]])))
    .digest('hex')
    .slice(0, 40);

/**
 * The records of one adapter's run output, bound to `head`. Errors name the adapter, a check ID
 * or a fixed code only.
 */
export function recordsOfRun(
  head: Inventory,
  adapter: DialogAdapter,
  output: unknown
): { records: OutcomeEvidence[]; errors: string[] } {
  const fail = (code: string) => ({ records: [], errors: [`format-dialog.${adapter}: ${code}`] });
  if (!isRecord(output) || !sameKeys(output, ['schema', 'adapter', 'rows'])) return fail('shape');
  if (output.schema !== 1 || output.adapter !== adapter) return fail('schema');
  const rows = output.rows;
  if (!Array.isArray(rows) || rows.length !== ALL_CASES.length) return fail('row-count');
  const subjects = subjectsOf(head);
  const records: OutcomeEvidence[] = [];
  const errors: string[] = [];
  for (let i = 0; i < ALL_CASES.length; i += 1) {
    const k = ALL_CASES[i]!;
    const row: unknown = rows[i];
    const label = `format-dialog.${adapter} ${k.check}`;
    if (
      !isRecord(row) ||
      !sameKeys(row, ['check', 'state', 'inputDigest', 'observation', 'error']) ||
      row.check !== k.check ||
      row.state !== k.state
    )
      return fail('row-shape');
    if (row.inputDigest !== inputDigest(adapter, k)) return fail('input-digest');
    if (row.error !== null) {
      errors.push(`${label}: did not run`);
      continue;
    }
    const observed = observationOf(row.observation);
    if (!observed) return fail('observation-shape');
    const fault = faultOf(k);
    if (fault) {
      // A control passes only with every field of its fault's observation, not its code alone.
      if (outcomeCode(observed) !== outcomeCode(fault)) errors.push(`${label}: control undetected`);
      continue;
    }
    const expected = expectedOf(k);
    if (outcomeCode(observed) !== outcomeCode(expected))
      errors.push(`${label}: outcome is not verified`);
    const id = routeId(adapter, k.flow);
    const s = subjects.get(id);
    if (!s) continue;
    records.push({
      subject: { kind: s.kind, id },
      fingerprint: s.fingerprint,
      check: k.check,
      adapter,
      state: k.state,
      inputDigest: row.inputDigest,
      expected: outcomeCode(expected),
      actual: outcomeCode(observed),
    });
  }
  if (errors.length > 0) return { records: [], errors };
  const parsed = parseEvidence({ schema: 1, records });
  return parsed.ok ? { records: parsed.records, errors: [] } : fail('evidence');
}

/** Runs one adapter's browser checks in a bounded child, with no shell. */
function runAdapter(adapter: DialogAdapter): { output: unknown; error: string | null } {
  const run = spawnSync(process.execPath, [RUNNER, '--adapter', adapter], {
    cwd: ROOT,
    timeout: TIMEOUT_MS,
    killSignal: 'SIGKILL',
    maxBuffer: MAX_OUTPUT,
    stdio: ['ignore', 'pipe', 'inherit'],
  });
  return childOutput(run);
}

/**
 * The parsed output of a finished child, or an error code. Only a child that started, ended by
 * itself with status 0, and printed JSON gives an output: a failed start, a signal (a time limit
 * or an outside kill), or any other status refuses the run before its output is read.
 */
export function childOutput(run: {
  readonly error?: Error | undefined;
  readonly status: number | null;
  readonly signal: string | null;
  readonly stdout: Buffer | Uint8Array | null;
}): { output: unknown; error: string | null } {
  if (run.error) return { output: null, error: 'child-failed' };
  if (run.signal !== null) return { output: null, error: 'child-signal' };
  if (run.status !== 0) return { output: null, error: 'child-status' };
  try {
    return { output: JSON.parse(Buffer.from(run.stdout ?? []).toString('utf8')), error: null };
  } catch {
    return { output: null, error: 'output-not-json' };
  }
}

/** The site errors of `head`: a route that the inventory does not list as `SITES` states. */
export function siteErrors(head: Inventory): string[] {
  const subjects = subjectsOf(head);
  const errors: string[] = [];
  for (const [id, site] of Object.entries(SITES)) {
    const s = subjects.get(id);
    if (!s) errors.push(`${site.label}: the inventory does not list the site`);
    else if (
      s.kind !== site.kind ||
      s.adapters.join() !== site.adapters.join() ||
      s.states.join() !== site.states.join()
    )
      errors.push(`${site.label}: the inventory lists another kind, adapters or states`);
  }
  return errors;
}

/** The checks of the dialog routes, bound to `head`. The browser runs only with `browser`. */
export async function runChecks(
  head: Inventory,
  browser: boolean
): Promise<{ records: OutcomeEvidence[]; errors: string[] }> {
  const errors = siteErrors(head);
  const records: OutcomeEvidence[] = [];
  if (!browser) return { records, errors };
  for (const adapter of ADAPTERS) {
    const run = runAdapter(adapter);
    if (run.error) {
      errors.push(`format-dialog.${adapter}: ${run.error}`);
      continue;
    }
    const mapped = recordsOfRun(head, adapter, run.output);
    records.push(...mapped.records);
    errors.push(...mapped.errors);
  }
  return { records, errors };
}
