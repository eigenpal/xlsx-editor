// The adapter checks run in two bounded child processes for each host: the checks with the faults of
// the harness, on the sources as they are, and the cuts of the key guards (`cuts.ts`). Their output is
// untrusted data: only the fixed check keys are read, and any other shape is an error with a
// constant code. Each child runs with no shell, a time limit, and an output limit.

import { spawnSync } from 'node:child_process';
import { join } from 'node:path';
import { hostChecks } from './cases.ts';
import type { Host } from './subjects.ts';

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

/** Read only the fixed check keys and fault names of one probe line. */
export function readProbe(host: Host, text: string): HostRun {
  const fail = (code: string): HostRun => ({
    observed: {},
    faults: {},
    errors: [`formula-draft: ${host} ${code}`],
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

/** Run one child of the probe of `host`: the checks, or the cuts of the key guards. */
function runChild(host: Host, ...part: readonly 'cut'[]): HostRun {
  const child = spawnSync(process.execPath, [PROBE, host, ...part], {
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

/** Run the checks of `host`, then its cuts. A cut run gives no observation, only its fault. */
export function runProbe(host: Host): HostRun {
  const run = runChild(host);
  const cuts = runChild(host, 'cut');
  const faults = Object.fromEntries(
    hostChecks(host).map(({ check }) => {
      const { cut: _, ...own } = run.faults[check] ?? {};
      const { cut } = cuts.faults[check] ?? {};
      return [check, cut === undefined ? own : { ...own, cut }];
    })
  );
  return { observed: run.observed, faults, errors: [...run.errors, ...cuts.errors] };
}
