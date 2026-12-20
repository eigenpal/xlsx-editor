// The fixed checks of the save key cleanup, with their expected observations, and the bounded
// child process that runs `probe.ts` for one adapter host. The child output is untrusted data:
// only its fixed check keys are read, and any other shape is an error with a constant code. The
// child runs with no shell, a time limit, and an output limit.
//
// The workbook is one worksheet `S` (ECMA-376 Part 1, 18.2.19, `CT_Sheet`) with one row
// (18.3.1.73, `CT_Row`) of stored values (18.3.1.4, `CT_Cell`), built by the repository's
// fixture builder: the same bytes on every run.

import { spawnSync } from 'node:child_process';
import { join } from 'node:path';
import type { SubjectState } from '../../action-inventory/index.ts';
import { buildXlsx, c, row } from '../../../fixtures/builder.ts';
import { SAVE_KEY_SUBJECTS, type Bar, type Host } from './subjects.ts';

export const HOSTS: readonly Host[] = ['react', 'vue'];
export const BARS: readonly Bar[] = ['toolbar', 'menu'];

/** The harness fault of a probe run: a capture-phase `keydown` listener that is never removed. */
export interface ProbeFaults {
  readonly leakKeyListener?: boolean;
}

/** The generated workbook of every run. */
export function saveKeyBook(): Uint8Array {
  return buildXlsx({ sheets: [{ name: 'S', rows: row(1, [c('A1', 1), c('B1', 2)]) }] });
}

export interface SaveKeyCheck {
  readonly check: string;
  readonly host: Host;
  readonly subject: string;
  readonly state: SubjectState;
  readonly expected: unknown;
}

/**
 * The four checks of each subject. Active: the key on the grid saves once and delivers the
 * package bytes; the key in a field of the host page is not taken. Disposed: after the bar loses
 * `onSave`, and after the bar unmounts while the editor stays ready, exactly one listener is
 * gone, the key is not taken, and no save starts.
 */
export function saveKeyChecks(): SaveKeyCheck[] {
  return SAVE_KEY_SUBJECTS.flatMap((s) => {
    const id = `save-keys.${s.host}.${s.bar}`;
    const base = { host: s.host, subject: s.id };
    return [
      {
        ...base,
        check: `${id}.active.inside`,
        state: 'active' as const,
        expected: { taken: true, starts: 1, delivered: 1, zip: true },
      },
      {
        ...base,
        check: `${id}.active.outside`,
        state: 'active' as const,
        expected: { taken: false, starts: 1, delivered: 1 },
      },
      {
        ...base,
        check: `${id}.disposed.no-save-handler`,
        state: 'disposed' as const,
        expected: { removed: 1, taken: false, starts: 1, delivered: 1, status: 'ready' },
      },
      {
        ...base,
        check: `${id}.disposed.unmounted`,
        state: 'disposed' as const,
        expected: {
          restored: 1,
          removed: 1,
          taken: false,
          starts: 1,
          delivered: 1,
          status: 'ready',
        },
      },
    ];
  });
}

/** The checks whose outcome the leak fault must change, in each host and bar. */
export const CONTROL_CHECKS: readonly string[] = HOSTS.flatMap((h) =>
  BARS.flatMap((b) => [
    `save-keys.${h}.${b}.disposed.no-save-handler`,
    `save-keys.${h}.${b}.disposed.unmounted`,
  ])
);

const PROBE = join(import.meta.dir, 'probe.ts');
const ROOT = join(import.meta.dir, '../../../..');
const TIMEOUT_MS = 180_000;
const MAX_OUTPUT = 256 * 1024;

export interface ProbeRun {
  readonly observed: Record<string, unknown>;
  readonly control: Record<string, unknown>;
  readonly errors: string[];
}

const isRecord = (v: unknown): v is Record<string, unknown> =>
  typeof v === 'object' && v !== null && !Array.isArray(v);

/** Read only the fixed check keys of one probe line. */
export function readProbe(host: Host, text: string): ProbeRun {
  const fail = (code: string): ProbeRun => ({
    observed: {},
    control: {},
    errors: [`save-keys: ${host} ${code}`],
  });
  const line = text.trim().split('\n').pop() ?? '';
  let parsed: unknown;
  try {
    parsed = JSON.parse(line);
  } catch {
    return fail('probe output is not JSON');
  }
  if (!isRecord(parsed) || parsed.schema !== 1) return fail('probe output has another shape');
  if ('error' in parsed) return fail('probe failed');
  if (parsed.host !== host || !isRecord(parsed.observed) || !isRecord(parsed.control))
    return fail('probe output has another shape');
  const keys = new Set(
    saveKeyChecks()
      .filter((k) => k.host === host)
      .map((k) => k.check)
  );
  const pick = (from: Record<string, unknown>) => {
    const out: Record<string, unknown> = {};
    for (const key of Object.keys(from)) if (keys.has(key)) out[key] = from[key];
    return out;
  };
  const extra = [parsed.observed, parsed.control].some((o) =>
    Object.keys(o as object).some((k) => !keys.has(k))
  );
  return {
    observed: pick(parsed.observed),
    control: pick(parsed.control),
    errors: extra ? [`save-keys: ${host} probe output has an unknown check`] : [],
  };
}

/** Run the probe of `host` in a child process. */
export function runProbe(host: Host): ProbeRun {
  const child = spawnSync(process.execPath, [PROBE, host], {
    cwd: ROOT,
    encoding: 'utf8',
    timeout: TIMEOUT_MS,
    maxBuffer: MAX_OUTPUT,
    stdio: ['ignore', 'pipe', 'ignore'],
    killSignal: 'SIGKILL',
  });
  if (child.error || child.status !== 0)
    return { observed: {}, control: {}, errors: [`save-keys: ${host} probe did not finish`] };
  return readProbe(host, child.stdout);
}
