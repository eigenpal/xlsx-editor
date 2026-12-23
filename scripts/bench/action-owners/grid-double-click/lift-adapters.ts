// The checks of the adapter part that keeps a refusal in view (`Refusal` in `chrome.tsx` of each
// adapter). It starts `keepRefusalInView` when the refusal of the status strip shows. When the
// refusal goes, or the page removes the editor, it must stop: a listener that stays would hold the
// element of a closed editor.
//
// The cases run in each adapter, in one bounded child process with a DOM of its own
// (`lift-probe.ts`). They need no browser and no port. Each case refuses the commit of a draft in
// B3, and counts the listeners on the visual viewport before and after its step. `lift.ts` checks
// what the listeners do.
//
// Each `want` was written from the comments of the part, not from a run. The fault of each case
// has an exact result of its own, which must show too, or the run gives no record: `kept` gives a
// viewport that drops no listener, and `stay` leaves out the step.

import { spawnSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { join } from 'node:path';
import { isDeepStrictEqual } from 'node:util';
import { subjectsOf, type Inventory, type OutcomeEvidence } from '../../action-inventory/index.ts';
import { childOutput } from '../format-dialog/index.ts';
import { ADAPTERS, OWNER, clickWorkbook, type ClickAdapter } from './cases.ts';

/** The inventory site of each adapter. */
export const REFUSAL_SITES: Readonly<Record<ClickAdapter, string>> = {
  react: 'lifecycle:react/Refusal:useLayoutEffect@cleanup>returns:keepRefusalInView',
  vue: 'lifecycle:vue/Refusal:onCleanup@watch>returns:keepRefusalInView',
};
const STATES = ['active', 'disposed'] as const;

export interface RefusalObservation {
  /** The listeners on the visual viewport while the refusal shows, and after the step. */
  readonly shown: number;
  readonly after: number;
  /** Whether the page shows a refusal after the step. */
  readonly refusal: boolean;
}
export interface RefusalCase {
  readonly name: string;
  readonly state: (typeof STATES)[number];
  /** The user cancels the edit, or the page unmounts the root. */
  readonly step: 'cancel' | 'unmount';
  readonly want: RefusalObservation;
  readonly fault: 'kept' | 'stay';
  readonly faultWant: RefusalObservation;
}

export const REFUSAL_CASES: readonly RefusalCase[] = [
  {
    name: 'active.cancelled',
    state: 'active',
    step: 'cancel',
    want: { shown: 2, after: 0, refusal: false },
    fault: 'kept',
    faultWant: { shown: 2, after: 2, refusal: false },
  },
  {
    name: 'disposed.unmounted',
    state: 'disposed',
    step: 'unmount',
    want: { shown: 2, after: 0, refusal: false },
    fault: 'stay',
    faultWant: { shown: 2, after: 2, refusal: true },
  },
];

/** The output of `lift-probe.ts`: for each case, in order, its result and that of its fault. */
export interface RefusalOutput {
  readonly schema: 1;
  readonly adapter: ClickAdapter;
  readonly rows: readonly (readonly [RefusalObservation, RefusalObservation])[];
}

const PROBE = join(import.meta.dir, 'lift-probe.ts');
const ROOT = join(import.meta.dir, '../../../..');

/** Runs the cases of one adapter in a child process, with a time limit and an output limit. */
export function runRefusals(adapter: ClickAdapter): ReturnType<typeof childOutput> {
  return childOutput(
    spawnSync(process.execPath, [PROBE, adapter], {
      cwd: ROOT,
      timeout: 120_000,
      maxBuffer: 16 * 1024,
      killSignal: 'SIGKILL',
      stdio: ['ignore', 'pipe', 'ignore'],
    })
  );
}

const digest = (v: unknown) => createHash('sha256').update(JSON.stringify(v)).digest('hex');
const outcome = (o: RefusalObservation) =>
  `v-${digest([o.shown, o.after, o.refusal]).slice(0, 40)}`;

/**
 * The records of the sites, bound to `head`. The output of a child is untrusted: it must equal the
 * results of the cases, and an error gives no record of that adapter.
 */
export function refusalRecords(
  head: Inventory,
  run: typeof runRefusals = runRefusals
): { records: OutcomeEvidence[]; errors: string[] } {
  const subjects = subjectsOf(head);
  const book = createHash('sha256').update(clickWorkbook()).digest('hex');
  const records: OutcomeEvidence[] = [];
  const errors: string[] = [];
  for (const adapter of ADAPTERS) {
    const label = `${OWNER}.refusal.${adapter}`;
    const s = subjects.get(REFUSAL_SITES[adapter]);
    if (s?.kind !== 'route' || s.adapters.join() !== adapter || s.states.join() !== STATES.join()) {
      errors.push(`${label}: the inventory does not list the site as covered`);
      continue;
    }
    const { output, error } = run(adapter);
    const want: RefusalOutput = {
      schema: 1,
      adapter,
      rows: REFUSAL_CASES.map((k) => [k.want, k.faultWant]),
    };
    if (error || !isDeepStrictEqual(output, want)) {
      errors.push(`${label}: ${error ?? 'outcome is not verified'}`);
      continue;
    }
    for (const k of REFUSAL_CASES)
      records.push({
        subject: { kind: s.kind, id: REFUSAL_SITES[adapter] },
        fingerprint: s.fingerprint,
        check: `${label}.${k.name}`,
        adapter,
        state: k.state,
        inputDigest: digest([adapter, k.name, k.state, k.step, book]),
        expected: outcome(k.want),
        actual: outcome(k.want),
      });
  }
  return { records, errors };
}
