// The bounded child processes that run `probe.ts` for one adapter host: one with the sources as
// they are, and one with the faults of `faults.ts`. The child output is untrusted data: only its
// fixed check keys and fault names are read, and any other shape is an error with a constant
// code. A child runs with no shell, a time limit, and an output limit. Another group with the
// same probe arguments and output gives its own suite (`toolbar-focus`).

import { spawnSync } from 'node:child_process';
import { join } from 'node:path';
import { hostChecks } from './cases.ts';
import type { Host } from './subjects.ts';

const ROOT = join(import.meta.dir, '../../../..');
const TIMEOUT_MS = 240_000;
const MAX_OUTPUT = 256 * 1024;

/** A group that runs a probe with these arguments and this output. */
export interface ProbeSuite {
  /** The group name, which starts each error. */
  readonly name: string;
  /** The path of the probe. */
  readonly probe: string;
  checks(host: Host): readonly { readonly check: string; readonly faults: readonly string[] }[];
}
const SUBMENU: ProbeSuite = {
  name: 'submenu',
  probe: join(import.meta.dir, 'probe.ts'),
  checks: hostChecks,
};

type Observed = Record<string, unknown>;
export type RunKind = 'source' | 'faults';

export interface HostRun {
  /** The observations of the sources as they are. */
  readonly observed: Observed;
  /** The observations of the sources with every fault switch, each one off. */
  readonly control: Observed;
  /** The observations with each fault, by check and fault name. */
  readonly faults: Readonly<Record<string, Observed>>;
  readonly errors: readonly string[];
}

const isRecord = (v: unknown): v is Observed =>
  typeof v === 'object' && v !== null && !Array.isArray(v);

/** The known keys of `from`, and whether it holds another one. */
function pick(from: Observed, known: readonly string[]): { out: Observed; extra: boolean } {
  const out: Observed = {};
  for (const key of known) if (Object.hasOwn(from, key)) out[key] = from[key];
  return { out, extra: Object.keys(from).some((key) => !known.includes(key)) };
}

/** Read the fixed checks of one probe line. */
export function readProbe(host: Host, run: RunKind, text: string, suite = SUBMENU) {
  const fail = (code: string) => ({
    observed: {} as Observed,
    faults: {} as Record<string, Observed>,
    errors: [`${suite.name}: ${host} ${run} ${code}`],
  });
  let parsed: unknown;
  try {
    parsed = JSON.parse(text.trim().split('\n').pop() ?? '');
  } catch {
    return fail('probe output is not JSON');
  }
  if (!isRecord(parsed) || parsed.schema !== 1) return fail('probe output has another shape');
  if ('error' in parsed) return fail('probe failed');
  if (
    parsed.host !== host ||
    parsed.run !== run ||
    !isRecord(parsed.observed) ||
    !isRecord(parsed.faults)
  )
    return fail('probe output has another shape');
  const checks = suite.checks(host);
  const names = checks.map((k) => k.check);
  const seen = pick(parsed.observed, names);
  const faulty = pick(parsed.faults, names);
  let extra = seen.extra || faulty.extra;
  const faults: Record<string, Observed> = {};
  for (const { check, faults: own } of checks) {
    const row = faulty.out[check];
    if (!isRecord(row)) continue;
    const { out, extra: more } = pick(row, own);
    faults[check] = out;
    extra ||= more;
  }
  const errors = extra ? [`${suite.name}: ${host} ${run} probe output has an unknown check`] : [];
  return { observed: seen.out, faults, errors };
}

function child(host: Host, run: RunKind, suite: ProbeSuite) {
  const out = spawnSync(process.execPath, [suite.probe, host, run], {
    cwd: ROOT,
    encoding: 'utf8',
    timeout: TIMEOUT_MS,
    maxBuffer: MAX_OUTPUT,
    stdio: ['ignore', 'pipe', 'ignore'],
    killSignal: 'SIGKILL',
  });
  const ended = !out.error && out.status === 0;
  return readProbe(host, run, ended ? out.stdout : '{"schema":1,"error":"exit"}', suite);
}

/** Run both probes of `host`, one after the other. */
export function runHost(host: Host, suite = SUBMENU): HostRun {
  const source = child(host, 'source', suite);
  const faulty = child(host, 'faults', suite);
  return {
    observed: source.observed,
    control: faulty.observed,
    faults: faulty.faults,
    errors: [...source.errors, ...faulty.errors],
  };
}
