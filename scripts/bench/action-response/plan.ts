// The planned runs of one `response` command: the measured runs of each selected adapter,
// profile, case and sample, and the fault runs of the self-test. The CLI counts them before any
// work, the runner follows them, and the report validator requires exactly them.
//
// No ECMA-376 subclause applies: this file plans browser checks.

import { RESPONSE_CASES } from './cases.ts';
import type { AdapterName, BuildProfile } from './names.ts';
import type { Fault } from './page.ts';

/** The most runs that one command plans: also the report's bound on its run list. */
export const MAX_RUNS = 512;

/** The most samples of one case in one adapter and profile. */
export const MAX_SAMPLES = 100;

/** How long a display or busy fault holds the page, in ms: well past the 200 ms limit. */
export const FAULT_HOLD_MS = 300;

/** The busy wait of the timing control, in ms. */
export const CONTROL_DELAY_MS = 120;

/**
 * The self-test faults of the case `input.suffix`, with the input and code each must give.
 * `stops` marks a fault whose wrong frame never becomes correct, so the runner never sends the
 * next input: only such a run may end with a state mismatch, and only with no dispatch after it.
 */
export const DISPLAY_FAULTS: readonly {
  fault: Fault;
  input: number;
  code: string;
  stops: boolean;
}[] = [
  { fault: 'caret-hidden', input: 0, code: 'caret-hidden', stops: true },
  { fault: 'glyph-clipped', input: 0, code: 'glyph-clipped', stops: true },
  { fault: 'stale-suffix', input: 0, code: 'stale-suffix', stops: true },
  { fault: 'wrong-active-cell', input: 0, code: 'wrong-active-cell', stops: true },
  { fault: 'delayed-repaint', input: 0, code: 'delayed-repaint', stops: false },
  { fault: 'blocked-input', input: 1, code: 'blocked-input', stops: false },
];

/** The selection of one command. */
export interface Selection {
  readonly adapters: readonly AdapterName[];
  readonly profiles: readonly BuildProfile[];
  readonly cases: readonly string[];
  readonly samples: number;
  readonly selfTest: boolean;
}

/** One planned run. A measured run has no fault and no delay. */
export interface PlannedRun {
  readonly adapter: AdapterName;
  readonly profile: BuildProfile;
  readonly case: string;
  readonly sample: number;
  readonly fault: Fault | null;
  readonly injectedDelayMs: number;
}

/** The identity of a run, for exact coverage checks. */
export const runKey = (r: PlannedRun): string =>
  `${r.adapter}|${r.profile}|${r.case}|${r.sample}|${r.fault ?? '-'}|${r.injectedDelayMs}`;

/** Whether the instrumented profile holds the deferred work of a case: an overlap case. */
export const caseHolds = (id: string): boolean =>
  (RESPONSE_CASES.find((c) => c.id === id)?.hold ?? null) !== null;

/** The number of inputs of each case. */
export const inputsOf = (id: string): number | null =>
  RESPONSE_CASES.find((c) => c.id === id)?.inputs.length ?? null;

/** Every planned run of `selection`, in the order the runner takes them. */
export function plannedRuns(selection: Selection): PlannedRun[] {
  const out: PlannedRun[] = [];
  for (const adapter of selection.adapters)
    for (const profile of selection.profiles)
      for (const id of selection.cases)
        for (let sample = 0; sample < selection.samples; sample += 1)
          out.push({ adapter, profile, case: id, sample, fault: null, injectedDelayMs: 0 });
  if (selection.selfTest)
    for (const adapter of selection.adapters) {
      for (const { fault } of DISPLAY_FAULTS)
        out.push({
          adapter,
          profile: 'production',
          case: 'input.suffix',
          sample: 0,
          fault,
          injectedDelayMs: 0,
        });
      out.push({
        adapter,
        profile: 'production',
        case: 'input.suffix',
        sample: 0,
        fault: null,
        injectedDelayMs: CONTROL_DELAY_MS,
      });
      if (selection.profiles.includes('instrumented'))
        out.push({
          adapter,
          profile: 'instrumented',
          case: 'edit.overlap',
          sample: 0,
          fault: 'misattributed-continuation',
          injectedDelayMs: 0,
        });
    }
  return out;
}

/** The number of planned runs, without building the list: for the check before any work. */
export function plannedRunCount(selection: Selection): number {
  const measured =
    selection.adapters.length *
    selection.profiles.length *
    selection.cases.length *
    selection.samples;
  const perAdapter =
    DISPLAY_FAULTS.length + 1 + (selection.profiles.includes('instrumented') ? 1 : 0);
  return measured + (selection.selfTest ? selection.adapters.length * perAdapter : 0);
}
