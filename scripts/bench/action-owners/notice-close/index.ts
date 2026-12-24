// The executed checks of the close button of a status notice, for the action coverage
// (`scripts/bench/action-runner/coverage.ts`): `dismissRowNotice` in core, and the `mousedown` and
// the `click` of the button in each adapter (`cases.ts`). The core checks run on every call, in
// this process (`core-cases.ts`). The page checks run only with `browser`: one bounded child
// process for each adapter, one after the other (`run.ts`).
//
// It follows the grid double-click owner, and fails closed:
// - A route that the inventory lacks, or lists with other adapters or states, gets no record.
// - The output of a child is untrusted data. It must hold one row for each case, in order, with the
//   input digest that this process computes and exactly the fields of `Observation`.
// - Each control row must equal the exact observation of its fault, and never becomes evidence.
// - Any page error of an adapter gives no page record of it.

import { spawnSync } from 'node:child_process';
import { join } from 'node:path';
import {
  parseEvidence,
  subjectsOf,
  type Inventory,
  type OutcomeEvidence,
} from '../../action-inventory/index.ts';
import { childOutput } from '../format-dialog/index.ts';
import { detected, outcomeCode } from '../save-keys/index.ts';
import {
  ADAPTERS,
  ALL_CASES,
  OWNER,
  SITES,
  digestOf,
  expectedOf,
  faultOf,
  flowOf,
  inputDigest,
  noticeWorkbook,
  routeOf,
  type NoticeAdapter,
  type Observation,
} from './cases.ts';
import type { CoreRow } from './core-cases.ts';

const RUNNER = join(import.meta.dir, 'run.ts');
const ROOT = join(import.meta.dir, '../../../..');
/** The longest run of one adapter. The child's own watchdog stops its browser before. */
const TIMEOUT_MS = 900_000;
const MAX_OUTPUT = 256 * 1024;
const MAX_TEXT = 256;

export interface Checked {
  records: OutcomeEvidence[];
  errors: string[];
}

const text = (v: unknown) => typeof v === 'string' && v.length <= MAX_TEXT;
const flag = (v: unknown) => typeof v === 'boolean';
const count = (v: unknown) => Number.isSafeInteger(v);
const orNull = (is: (v: unknown) => boolean) => (v: unknown) => v === null || is(v);

/** The fields of an observation, in the order of its outcome digest, each with its shape. */
const FIELDS: Readonly<Record<keyof Observation, (v: unknown) => boolean>> = {
  shown: text,
  mousedowns: count,
  clicks: count,
  prevented: orNull(flag),
  held: orNull(text),
  gestureFocus: text,
  gestureLeft: text,
  gestureSelection: text,
  gestureNotifications: count,
  gestureChanges: count,
  gestureSelections: count,
  gestureRejections: count,
  gestureRevision: count,
  focus: text,
  left: text,
  selection: text,
  changes: count,
  rejections: count,
  revision: count,
  cells: text,
  bytesSame: flag,
};
const NAMES = Object.keys(FIELDS) as (keyof Observation)[];

const isRecord = (v: unknown): v is Record<string, unknown> =>
  typeof v === 'object' && v !== null && !Array.isArray(v);
const sameKeys = (v: Record<string, unknown>, keys: readonly string[]) =>
  Object.keys(v).length === keys.length && keys.every((k) => Object.hasOwn(v, k));
const isObservation = (v: unknown): v is Observation =>
  isRecord(v) && sameKeys(v, NAMES) && NAMES.every((name) => FIELDS[name](v[name]));

/** The outcome code of a page observation, for any order of its fields. */
export const pageCode = (o: Observation): string => outcomeCode(NAMES.map((n) => [n, o[n]]));

/** The site errors of `head`, and the routes that they name. */
export function siteErrors(head: Inventory): { errors: string[]; ids: Set<string> } {
  const subjects = subjectsOf(head);
  const wrong = SITES.filter(({ id, adapters, states }) => {
    const s = subjects.get(id);
    return (
      s?.kind !== 'route' ||
      s.adapters.join() !== adapters.join() ||
      s.states.join() !== states.join()
    );
  });
  return {
    errors: wrong.map((s) => `${OWNER}.site ${s.label}: missing, or other adapters or states`),
    ids: new Set(wrong.map((s) => s.id)),
  };
}

const parsed = (records: OutcomeEvidence[], errors: string[]): Checked => {
  const out = parseEvidence({ schema: 1, records });
  return out.ok
    ? { records: out.records, errors }
    : { records: [], errors: [...errors, 'evidence'] };
};

/** The records of the core rows, bound to `head`. */
export function recordsOfCore(head: Inventory, rows: readonly CoreRow[]): Checked {
  const subjects = subjectsOf(head);
  const drifted = siteErrors(head).ids;
  const records: OutcomeEvidence[] = [];
  const errors: string[] = [];
  const book = noticeWorkbook();
  for (const { check: k, actual, faults } of rows) {
    if (detected(actual, k.expected) || actual === undefined)
      errors.push(`${k.check}: outcome is not verified`);
    for (const fault of k.faults)
      if (!detected(faults[fault], k.expected))
        errors.push(`${k.check}: control undetected ${fault}`);
    const subject = subjects.get(k.subject);
    if (!subject || drifted.has(k.subject)) continue;
    records.push({
      subject: { kind: subject.kind, id: k.subject },
      fingerprint: subject.fingerprint,
      check: k.check,
      adapter: 'core',
      state: k.state,
      inputDigest: digestOf(book, k.check, k.state, k.input),
      expected: outcomeCode(k.expected),
      actual: outcomeCode(actual),
    });
  }
  return parsed(records, errors);
}

/** The records of one adapter's run output, bound to `head`. Errors hold fixed text only. */
export function recordsOfRun(head: Inventory, adapter: NoticeAdapter, output: unknown): Checked {
  const fail = (code: string) => ({ records: [], errors: [`${OWNER}.${adapter}: ${code}`] });
  if (!isRecord(output) || !sameKeys(output, ['schema', 'adapter', 'rows'])) return fail('shape');
  if (output.schema !== 1 || output.adapter !== adapter) return fail('schema');
  const rows = output.rows;
  if (!Array.isArray(rows) || rows.length !== ALL_CASES.length) return fail('row-count');
  const subjects = subjectsOf(head);
  const drifted = siteErrors(head).ids;
  const records: OutcomeEvidence[] = [];
  const errors: string[] = [];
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
    const digest = inputDigest(adapter, k);
    if (row.inputDigest !== digest) return fail('input-digest');
    if (row.error !== null) {
      errors.push(`${label}: did not run`);
      continue;
    }
    if (!isObservation(row.observation)) return fail('observation-shape');
    const actual = pageCode(row.observation);
    const fault = faultOf(k);
    if (fault) {
      if (actual !== pageCode(fault)) errors.push(`${label}: control undetected`);
      continue;
    }
    const expected = pageCode(expectedOf(k));
    if (actual !== expected) errors.push(`${label}: outcome is not verified`);
    const id = routeOf(adapter, flowOf(k).route);
    const subject = subjects.get(id);
    if (!subject || drifted.has(id)) continue;
    records.push({
      subject: { kind: subject.kind, id },
      fingerprint: subject.fingerprint,
      check: k.check,
      adapter,
      state: k.state,
      inputDigest: digest,
      expected,
      actual,
    });
  }
  return errors.length > 0 ? { records: [], errors } : parsed(records, errors);
}

/**
 * The checks of the five routes, bound to `head`. The browser runs only with `browser`. `ports`
 * gives an adapter another free port than the shared one of the page servers.
 */
export async function runChecks(
  head: Inventory,
  browser: boolean,
  ports: Partial<Record<NoticeAdapter, number>> = {}
): Promise<Checked> {
  // The editor loads only here: an import of this file starts nothing.
  const { runCoreChecks } = await import('./core-cases.ts');
  const core = recordsOfCore(head, await runCoreChecks());
  const errors = [...siteErrors(head).errors, ...core.errors];
  const records = [...core.records];
  if (!browser) return { records, errors };
  for (const adapter of ADAPTERS) {
    const port = ports[adapter];
    const run = childOutput(
      spawnSync(
        process.execPath,
        [RUNNER, '--adapter', adapter, ...(port ? ['--port', String(port)] : [])],
        {
          cwd: ROOT,
          timeout: TIMEOUT_MS,
          killSignal: 'SIGKILL',
          maxBuffer: MAX_OUTPUT,
          stdio: ['ignore', 'pipe', 'inherit'],
        }
      )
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
