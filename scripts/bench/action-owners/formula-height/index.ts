// Executed evidence for the height of the formula bar's content field (`subjects.ts`): the drag, the
// click and the keys of the control, the keys of the field that change the height, the listeners
// behind them, and the keys of the field that each adapter handles after them.
//
// The core checks run on every call, in this process, in a DOM window of their own
// (`core-checks.ts`). The adapter checks run only with `browser`, each host in a bounded child
// process with its own global DOM (`probe.ts`). Without it, they give no record. No check opens a
// port. A DOM without layout has no wrapped line, no real pointer capture and no size observer:
// only a browser shows those.
//
// It fails closed:
// - A subject that the inventory lacks, or holds with other adapters or states, gets no record.
// - A record proves a subject only when its observation equals the expected one, which `cases.ts`
//   fixes before the run. A missing observation is the outcome `missing`.
// - Each fault of a check must change its outcome. A fault run with no observation detects
//   nothing.
// Records and errors hold only check IDs, constant labels, inventory IDs and digests.

import { createHash } from 'node:crypto';
import { spawnSync } from 'node:child_process';
import { join } from 'node:path';
import {
  parseEvidence,
  subjectsOf,
  type Inventory,
  type OutcomeEvidence,
} from '../../action-inventory/index.ts';
import { detected, outcomeCode } from '../save-keys/index.ts';
import { hostChecks, type HeightCheck } from './cases.ts';
import { HOSTS, subjectDrift, subjectOf, type Host } from './subjects.ts';

const sha = (v: string | Uint8Array) => createHash('sha256').update(v).digest('hex');

/** One executed check: what it observed, and what each of its faults gave. */
export interface HeightRow {
  readonly check: HeightCheck;
  readonly actual: unknown;
  readonly faults: Readonly<Record<string, unknown>>;
}

/** Bind executed rows to `head`. Exported for the tests. */
export function bindRows(
  head: Inventory,
  rows: readonly HeightRow[],
  input: string
): { records: OutcomeEvidence[]; errors: string[] } {
  const { errors, ids: drifted } = subjectDrift(head);
  const subjects = subjectsOf(head);
  const records: OutcomeEvidence[] = [];
  for (const { check: k, actual, faults } of rows) {
    const expected = outcomeCode(k.expected);
    const observed = outcomeCode(actual);
    if (observed !== expected) errors.push('formula-height: unverified ' + k.check);
    for (const fault of k.faults)
      if (!detected(faults[fault], k.expected))
        errors.push(`formula-height: undetected ${fault} ${k.check}`);
    const declared = subjectOf(k.subject);
    if (!declared?.runtimes.includes(k.runtime) || !declared.states.includes(k.state)) {
      errors.push('formula-height: not required ' + k.check);
      continue;
    }
    const subject = subjects.get(declared.id);
    if (!subject || drifted.has(declared.id)) continue;
    records.push({
      subject: { kind: subject.kind, id: declared.id },
      fingerprint: subject.fingerprint,
      check: k.check,
      adapter: k.runtime,
      state: k.state,
      inputDigest: sha(JSON.stringify([k.check, k.runtime, k.state, k.body, k.arg, input])),
      expected,
      actual: observed,
    });
  }
  const parsed = parseEvidence({ schema: 1, records });
  if (!parsed.ok) return { records: [], errors: errors.concat(parsed.errors) };
  return { records: parsed.records, errors };
}

const PROBE = join(import.meta.dir, 'probe.ts');
const ROOT = join(import.meta.dir, '../../../..');
const TIMEOUT_MS = 240_000;
const MAX_OUTPUT = 256 * 1024;

type Observed = Readonly<Record<string, unknown>>;
export interface HostRun {
  readonly observed: Observed;
  /** The observations with each fault, by check and fault name. */
  readonly faults: Readonly<Record<string, Observed>>;
  readonly errors: readonly string[];
}

const isRecord = (v: unknown): v is Observed =>
  typeof v === 'object' && v !== null && !Array.isArray(v);

/** Read only the fixed check keys and fault names of one probe line, which is untrusted data. */
export function readProbe(host: Host, text: string): HostRun {
  const fail = (code: string): HostRun => ({
    observed: {},
    faults: {},
    errors: [`formula-height: ${host} ${code}`],
  });
  let parsed: unknown;
  try {
    parsed = JSON.parse(text.trim().split('\n').pop() ?? '');
  } catch {
    return fail('probe output is not JSON');
  }
  if (!isRecord(parsed) || parsed.schema !== 1) return fail('probe output has another shape');
  if ('error' in parsed) return fail('probe failed');
  const { observed, faults } = parsed;
  if (parsed.host !== host || !isRecord(observed) || !isRecord(faults))
    return fail('probe output has another shape');
  const known = new Map<string, readonly string[]>(
    hostChecks(host).map((k) => [k.check, k.faults])
  );
  const extra =
    Object.keys(observed).some((key) => !known.has(key)) ||
    Object.entries(faults).some(
      ([key, own]) =>
        !isRecord(own) || Object.keys(own).some((name) => !known.get(key)?.includes(name))
    );
  if (extra) return fail('probe output has an unknown check');
  return { observed, faults: faults as Record<string, Observed>, errors: [] };
}

/** Run the probe of `host` in a child process, with no shell, a time limit and an output limit. */
function runProbe(host: Host): HostRun {
  const child = spawnSync(process.execPath, [PROBE, host], {
    cwd: ROOT,
    encoding: 'utf8',
    timeout: TIMEOUT_MS,
    maxBuffer: MAX_OUTPUT,
    stdio: ['ignore', 'pipe', 'ignore'],
    killSignal: 'SIGKILL',
  });
  const ended = !child.error && child.status === 0;
  return readProbe(host, ended ? child.stdout : '{"schema":1,"error":"exit"}');
}

/**
 * Run the formula height checks against the source of `head`. The core checks always run. Only with
 * `browser`, each adapter host runs its checks in a child process, one at a time.
 */
export async function runChecks(
  head: Inventory,
  browser: boolean
): Promise<{ records: OutcomeEvidence[]; errors: string[] }> {
  // The modules of the engine load only here: an import of this file starts nothing.
  const { runCoreChecks } = await import('./core-checks.ts');
  const { runInput } = await import('./cases.ts');
  const { draftBook } = await import('../formula-draft/cases.ts');
  const rows: HeightRow[] = [...runCoreChecks()];
  const errors: string[] = [];
  for (const host of browser ? HOSTS : []) {
    const run = runProbe(host);
    errors.push(...run.errors);
    for (const check of hostChecks(host)) {
      const { [check.check]: actual } = run.observed;
      rows.push({ check, actual, faults: run.faults[check.check] ?? {} });
    }
  }
  const bound = bindRows(head, rows, sha(sha(draftBook()) + JSON.stringify(runInput())));
  return { records: bound.records, errors: [...errors, ...bound.errors] };
}
