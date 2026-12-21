// The versioned report of the response checks (change `workbook-action-performance`,
// diagnostics.md, "Evidence boundaries"). It holds allowlisted identifiers, outcome codes, finite
// numbers and bounded arrays only: no workbook text, no typed text, no paths and no stack.
//
// The validator refuses a report unless every value is consistent with the rest:
// - own fields only, of a fixed set, with fixed case, fault, gap and code registries;
// - exactly the planned runs of the declared selection (`plan.ts`), each with all its inputs;
// - each input outcome agrees with its code, latency and phases, and each run outcome, the
//   self-test, the timing groups and the report outcome equal a recomputation from the runs.
// A refusal names a field path built from fixed names and indexes, never an untrusted key.
//
// No ECMA-376 subclause applies: this file defines a report format.

import { CASE_IDS, RESPONSE_CASES } from './cases.ts';
import { ADAPTERS, PROFILES, VIEWPORT } from './names.ts';
import { FAULTS } from './page.ts';
import { heldPair, OVERLAP_GAPS, PHASE_GAPS, requiresAccepted } from './phases.ts';
import {
  caseHolds,
  CONTROL_DELAY_MS,
  DISPLAY_FAULTS,
  inputsOf,
  MAX_RUNS,
  MAX_SAMPLES,
  plannedRuns,
  runKey,
  type Selection,
} from './plan.ts';
import { INPUT_CODES, percentile, RESPONSE_LIMIT_MS, underLimit } from './timeline.ts';
import { FRAME_CODES, NOISE_PIXELS } from './verdict.ts';

/** The schema name and version. A reader refuses another version. */
export const RESPONSE_SCHEMA = 'xlsx-action-response';
export const RESPONSE_VERSION = 2;

export const RUN_OUTCOMES = ['pass', 'warn', 'fail', 'gap'] as const;
export type RunOutcome = (typeof RUN_OUTCOMES)[number];
export const RUN_GAPS = [
  'reference-editor',
  'reference-caret',
  'reference-state',
  'reference-shown',
  'reference-failed',
  'frames-lost',
  'page-errors',
  'state-mismatch',
  'overlap-unobserved',
  'overlap-incomplete',
  ...PHASE_GAPS,
] as const;
export type RunGap = (typeof RUN_GAPS)[number];
export const RUN_OVERLAP_GAPS = [...OVERLAP_GAPS, 'not-run'] as const;

const CODES: readonly string[] = [...new Set<string>([...FRAME_CODES, ...INPUT_CODES])];
const BREACH_CODES = ['blocked-input', 'delayed-repaint'];
const GAP_CODES = ['no-dispatch', 'no-frame'];

export interface InputReport {
  readonly index: number;
  readonly outcome: 'pass' | 'breach' | 'fail' | 'gap';
  readonly code: string;
  readonly latencyMs: number | null;
  readonly queueMs: number | null;
  readonly feedbackMs: number | null;
  readonly frames: number;
  /** Page clock phases of the instrumented profile, or null. */
  readonly pageQueueMs: number | null;
  readonly acceptedMs: number | null;
  readonly settledMs: number | null;
  readonly callbacks: number | null;
}

export interface RunReport {
  readonly adapter: (typeof ADAPTERS)[number];
  readonly profile: (typeof PROFILES)[number];
  readonly case: string;
  readonly sample: number;
  readonly fault: (typeof FAULTS)[number] | null;
  readonly injectedDelayMs: number;
  readonly inputs: readonly InputReport[];
  readonly state: 'match' | 'mismatch' | 'not-run';
  readonly overlap: {
    readonly required: boolean;
    readonly observed: boolean;
    readonly heldCallbacks: number;
    readonly attribution: 'ok' | 'misattributed' | 'unavailable';
    readonly gap: (typeof RUN_OVERLAP_GAPS)[number] | null;
  };
  readonly framesJudged: number;
  readonly framesLost: number;
  readonly observerLagMs: number;
  readonly pageErrors: number;
  readonly gaps: readonly RunGap[];
  readonly outcome: RunOutcome;
}

export interface SelfTestReport {
  readonly adapter: (typeof ADAPTERS)[number];
  readonly fault: (typeof FAULTS)[number] | 'delay-control';
  readonly expected: string;
  readonly actual: string;
  readonly detected: boolean;
}

export interface EquivalenceReport {
  readonly adapter: (typeof ADAPTERS)[number];
  readonly case: string;
  readonly view: number;
  /** Differing pixels between the fresh views of the two builds, or null when one is missing. */
  readonly pixels: number | null;
  readonly equal: boolean;
}

/** The timing of one input of one case in one adapter and profile: equivalent samples only. */
export interface TimingGroup {
  readonly profile: (typeof PROFILES)[number];
  readonly adapter: (typeof ADAPTERS)[number];
  readonly case: string;
  readonly input: number;
  readonly samples: number;
  readonly medianMs: number | null;
  /** Null below 20 samples. */
  readonly p95Ms: number | null;
  /** Null below 100 samples. */
  readonly p99Ms: number | null;
  readonly maxMs: number | null;
  /** The samples of the runs at or over the limit, by sample number. */
  readonly breaches: readonly number[];
}

/** The slowest next input of one case in one adapter and profile. */
export interface WorstPair {
  readonly profile: (typeof PROFILES)[number];
  readonly adapter: (typeof ADAPTERS)[number];
  readonly case: string;
  readonly sample: number;
  readonly input: number;
  readonly firstMs: number;
  readonly nextMs: number;
}

export interface ResponseReport {
  readonly schema: typeof RESPONSE_SCHEMA;
  readonly version: typeof RESPONSE_VERSION;
  readonly revision: string;
  readonly browser: string;
  readonly viewport: { readonly width: number; readonly height: number };
  readonly limitMs: number;
  /** True when a timing breach fails the run; false when timing is advisory. */
  readonly enforceTiming: boolean;
  readonly selection: Selection;
  readonly runs: readonly RunReport[];
  readonly selfTest: readonly SelfTestReport[];
  readonly equivalence: readonly EquivalenceReport[];
  readonly timing: {
    readonly groups: readonly TimingGroup[];
    readonly worstPairs: readonly WorstPair[];
  };
  readonly cleanup: {
    readonly failures: number;
    readonly portsFree: boolean;
    readonly foldersLeft: number;
  };
  readonly outcome: 'pass' | 'fail';
}

/** The outcome of a run from its inputs, gaps and overlap: fail, then gap, then warn. */
export function runOutcome(run: Omit<RunReport, 'outcome'>, enforceTiming: boolean): RunOutcome {
  if (run.state === 'not-run') return 'gap';
  if (run.inputs.some((i) => i.outcome === 'fail') || run.overlap.attribution === 'misattributed')
    return 'fail';
  if (run.inputs.some((i) => i.outcome === 'gap') || run.gaps.length > 0) return 'gap';
  if (run.inputs.some((i) => i.outcome === 'breach')) return enforceTiming ? 'fail' : 'warn';
  return 'pass';
}

const isMeasured = (r: Pick<RunReport, 'fault' | 'injectedDelayMs'>) =>
  r.fault === null && r.injectedDelayMs === 0;

/** A fault or control run with no lost frame, no page error and no gap. */
const runClean = (r: RunReport): boolean =>
  r.framesLost === 0 && r.pageErrors === 0 && r.gaps.length === 0;

/**
 * Whether a display fault run proves only its fault: no lost frame and no page error, the inputs
 * before the fault input correct, and no other gap. A fault that stops the run (`stops`) must
 * end with a state mismatch as its only gap and no dispatch after the fault input; any other
 * fault must end with the expected state and every other input correct or late.
 */
function faultRunClean(run: RunReport, input: number, stops: boolean): boolean {
  if (run.framesLost > 0 || run.pageErrors > 0 || run.state === 'not-run') return false;
  const correct = (i: InputReport) => i.outcome === 'pass' || i.outcome === 'breach';
  if (!run.inputs.slice(0, input).every(correct)) return false;
  const after = run.inputs.slice(input + 1);
  if (stops)
    return (
      run.state === 'mismatch' &&
      run.gaps.length === 1 &&
      run.gaps[0] === 'state-mismatch' &&
      after.every((i) => i.code === 'no-dispatch')
    );
  return run.state === 'match' && run.gaps.length === 0 && after.every(correct);
}

/** The self-test entries that the fault runs prove. A fault counts only with passing controls. */
export function selfTestOf(runs: readonly RunReport[], selection: Selection): SelfTestReport[] {
  if (!selection.selfTest) return [];
  const out: SelfTestReport[] = [];
  const ok = (r: RunReport) => r.outcome === 'pass' || r.outcome === 'warn';
  for (const adapter of selection.adapters) {
    const of = (r: RunReport) => r.adapter === adapter;
    const controls = runs.filter(
      (r) => of(r) && isMeasured(r) && r.profile === 'production' && r.case === 'input.suffix'
    );
    const controlOk = controls.length > 0 && controls.every(ok);
    for (const { fault, input, code, stops } of DISPLAY_FAULTS) {
      const run = runs.find((r) => of(r) && r.fault === fault);
      const actual = run?.inputs[input]?.code ?? 'no-frame';
      out.push({
        adapter,
        fault,
        expected: code,
        actual,
        detected:
          controlOk && run !== undefined && actual === code && faultRunClean(run, input, stops),
      });
    }
    const delayed = runs.find(
      (r) => of(r) && r.fault === null && r.injectedDelayMs === CONTROL_DELAY_MS
    );
    const measured =
      delayed !== undefined &&
      runClean(delayed) &&
      delayed.state === 'match' &&
      delayed.inputs.length === inputsOf('input.suffix') &&
      delayed.inputs.every(
        (i) =>
          (i.outcome === 'pass' || i.outcome === 'breach') &&
          i.latencyMs !== null &&
          i.latencyMs >= CONTROL_DELAY_MS
      );
    out.push({
      adapter,
      fault: 'delay-control',
      expected: 'measured-delay',
      actual: measured ? 'measured-delay' : 'missed-delay',
      detected: controlOk && measured,
    });
    if (selection.profiles.includes('instrumented')) {
      const overlapControls = runs.filter(
        (r) => of(r) && isMeasured(r) && r.profile === 'instrumented' && r.case === 'edit.overlap'
      );
      const ctlOk =
        overlapControls.length > 0 &&
        overlapControls.every(
          (r) =>
            ok(r) && r.overlap.observed && r.overlap.gap === null && r.overlap.attribution === 'ok'
        );
      const run = runs.find((r) => of(r) && r.fault === 'misattributed-continuation');
      const actual =
        run?.overlap.gap === null &&
        run.overlap.observed &&
        run.overlap.attribution === 'misattributed'
          ? 'misattributed'
          : run?.overlap.attribution === 'ok'
            ? 'ok-attribution'
            : 'unavailable';
      out.push({
        adapter,
        fault: 'misattributed-continuation',
        expected: 'misattributed',
        actual,
        detected:
          ctlOk &&
          actual === 'misattributed' &&
          runClean(run!) &&
          run!.state === 'match' &&
          run!.inputs.every((i) => i.outcome === 'pass' || i.outcome === 'breach'),
      });
    }
  }
  return out;
}

const round = (ms: number): number => Math.round(ms * 10) / 10;

/**
 * The timing of each input of each case in each adapter and profile, over the measured runs
 * that reached a correct frame. Inputs of different cases never pool. A percentile stays null
 * below its sample minimum.
 */
export function timingOf(
  runs: readonly RunReport[],
  selection: Selection,
  limitMs: number
): ResponseReport['timing'] {
  const groups: TimingGroup[] = [];
  const worstPairs: WorstPair[] = [];
  for (const profile of selection.profiles)
    for (const adapter of selection.adapters)
      for (const id of selection.cases) {
        const own = runs.filter(
          (r) => isMeasured(r) && r.profile === profile && r.adapter === adapter && r.case === id
        );
        const count = inputsOf(id) ?? 0;
        let worst: WorstPair | null = null;
        for (let input = 0; input < count; input += 1) {
          const samples = own.flatMap((r) => {
            const ms = r.inputs[input]?.latencyMs;
            return ms === null || ms === undefined ? [] : [{ sample: r.sample, ms }];
          });
          const values = samples.map((s) => s.ms).sort((a, b) => a - b);
          const p95 = percentile(values, 95);
          const p99 = percentile(values, 99);
          groups.push({
            profile,
            adapter,
            case: id,
            input,
            samples: values.length,
            medianMs: values.length ? round(values[Math.floor((values.length - 1) / 2)]!) : null,
            p95Ms: p95 === null ? null : round(p95),
            p99Ms: p99 === null ? null : round(p99),
            maxMs: values.length ? round(values[values.length - 1]!) : null,
            breaches: samples.filter((s) => !underLimit(s.ms, limitMs)).map((s) => s.sample),
          });
          if (input === 0) continue;
          for (const r of own) {
            const first = r.inputs[input - 1]?.latencyMs;
            const next = r.inputs[input]?.latencyMs;
            if (first == null || next == null) continue;
            if (worst === null || next > worst.nextMs)
              worst = {
                profile,
                adapter,
                case: id,
                sample: r.sample,
                input,
                firstMs: round(first),
                nextMs: round(next),
              };
          }
        }
        if (worst) worstPairs.push(worst);
      }
  return { groups, worstPairs };
}

/** The report outcome from its parts. */
export function reportOutcome(report: Omit<ResponseReport, 'outcome'>): 'pass' | 'fail' {
  const failed =
    report.runs.some((r) => isMeasured(r) && (r.outcome === 'fail' || r.outcome === 'gap')) ||
    report.selfTest.some((s) => !s.detected) ||
    report.equivalence.some((e) => !e.equal) ||
    report.cleanup.failures > 0 ||
    !report.cleanup.portsFree ||
    report.cleanup.foldersLeft > 0;
  return failed ? 'fail' : 'pass';
}

// ------------------------------------------------------------------ shape checks

type Check = (value: unknown, path: string) => void;

class ReportError extends Error {}

const fail = (path: string, why: string): never => {
  throw new ReportError(`${path}: ${why}`);
};

const isRecord = (v: unknown): v is Record<string, unknown> =>
  typeof v === 'object' &&
  v !== null &&
  !Array.isArray(v) &&
  Object.getPrototypeOf(v) === Object.prototype;

const num: Check = (v, p) => {
  if (typeof v !== 'number' || !Number.isFinite(v) || v < 0 || v > 1e9)
    fail(p, 'a finite number from 0');
};
const int: Check = (v, p) => {
  num(v, p);
  if (!Number.isInteger(v)) fail(p, 'a whole number');
};
const orNull =
  (c: Check): Check =>
  (v, p) =>
    v === null ? undefined : c(v, p);
const bool: Check = (v, p) => {
  if (typeof v !== 'boolean') fail(p, 'a boolean');
};
const oneOf =
  (values: readonly unknown[]): Check =>
  (v, p) => {
    if (!values.includes(v)) fail(p, 'a value outside the registry');
  };
const pattern =
  (re: RegExp): Check =>
  (v, p) => {
    if (typeof v !== 'string' || v.length > 64 || !re.test(v))
      fail(p, 'an identifier outside the allowlist');
  };
const list =
  (c: Check, max: number, min = 0): Check =>
  (v, p) => {
    if (!Array.isArray(v) || v.length > max || v.length < min)
      fail(p, `a list of ${min} to ${max} items`);
    (v as unknown[]).forEach((item, i) => c(item, `${p}[${i}]`));
  };
const unique =
  (c: Check, max: number): Check =>
  (v, p) => {
    list(c, max, 1)(v, p);
    if (new Set(v as unknown[]).size !== (v as unknown[]).length)
      fail(p, 'a list with a repeated item');
  };
const shape =
  (fields: Record<string, Check>): Check =>
  (v, p) => {
    if (!isRecord(v)) return fail(p, 'an object');
    for (const key of Object.keys(v))
      if (!Object.hasOwn(fields, key)) fail(p, 'an object with a field outside the contract');
    for (const [key, check] of Object.entries(fields)) {
      if (!Object.hasOwn(v, key)) fail(`${p}.${key}`, 'a missing field');
      check(v[key], `${p}.${key}`);
    }
  };

const REVISION = /^(?:[0-9a-f]{7,40}|worktree|unknown)$/;
const VERSION = /^[0-9][0-9.]{0,31}$/;

const inputCheck = shape({
  index: int,
  outcome: oneOf(['pass', 'breach', 'fail', 'gap']),
  code: oneOf(CODES),
  latencyMs: orNull(num),
  queueMs: orNull(num),
  feedbackMs: orNull(num),
  frames: int,
  pageQueueMs: orNull(num),
  acceptedMs: orNull(num),
  settledMs: orNull(num),
  callbacks: orNull(int),
});

const runCheck = shape({
  adapter: oneOf(ADAPTERS),
  profile: oneOf(PROFILES),
  case: oneOf(CASE_IDS),
  sample: int,
  fault: orNull(oneOf(FAULTS)),
  injectedDelayMs: oneOf([0, CONTROL_DELAY_MS]),
  inputs: list(inputCheck, 16),
  state: oneOf(['match', 'mismatch', 'not-run']),
  overlap: shape({
    required: bool,
    observed: bool,
    heldCallbacks: int,
    attribution: oneOf(['ok', 'misattributed', 'unavailable']),
    gap: orNull(oneOf(RUN_OVERLAP_GAPS)),
  }),
  framesJudged: int,
  framesLost: int,
  observerLagMs: num,
  pageErrors: int,
  gaps: list(oneOf(RUN_GAPS), RUN_GAPS.length),
  outcome: oneOf(RUN_OUTCOMES),
});

const reportCheck = shape({
  schema: oneOf([RESPONSE_SCHEMA]),
  version: oneOf([RESPONSE_VERSION]),
  revision: pattern(REVISION),
  browser: pattern(VERSION),
  viewport: shape({ width: int, height: int }),
  limitMs: num,
  enforceTiming: bool,
  selection: shape({
    adapters: unique(oneOf(ADAPTERS), ADAPTERS.length),
    profiles: unique(oneOf(PROFILES), PROFILES.length),
    cases: unique(oneOf(CASE_IDS), CASE_IDS.length),
    samples: int,
    selfTest: bool,
  }),
  runs: list(runCheck, MAX_RUNS, 1),
  selfTest: list(
    shape({
      adapter: oneOf(ADAPTERS),
      fault: oneOf([...FAULTS, 'delay-control']),
      expected: oneOf([...CODES, 'misattributed', 'measured-delay']),
      actual: oneOf([
        ...CODES,
        'misattributed',
        'ok-attribution',
        'unavailable',
        'measured-delay',
        'missed-delay',
      ]),
      detected: bool,
    }),
    64
  ),
  equivalence: list(
    shape({
      adapter: oneOf(ADAPTERS),
      case: oneOf(CASE_IDS),
      view: int,
      pixels: orNull(int),
      equal: bool,
    }),
    MAX_RUNS
  ),
  timing: shape({
    groups: list(
      shape({
        profile: oneOf(PROFILES),
        adapter: oneOf(ADAPTERS),
        case: oneOf(CASE_IDS),
        input: int,
        samples: int,
        medianMs: orNull(num),
        p95Ms: orNull(num),
        p99Ms: orNull(num),
        maxMs: orNull(num),
        breaches: list(int, MAX_SAMPLES),
      }),
      256
    ),
    worstPairs: list(
      shape({
        profile: oneOf(PROFILES),
        adapter: oneOf(ADAPTERS),
        case: oneOf(CASE_IDS),
        sample: int,
        input: int,
        firstMs: num,
        nextMs: num,
      }),
      256
    ),
  }),
  cleanup: shape({ failures: int, portsFree: bool, foldersLeft: int }),
  outcome: oneOf(['pass', 'fail']),
});

// ------------------------------------------------------------------ consistency checks

const same = (a: unknown, b: unknown): boolean => JSON.stringify(a) === JSON.stringify(b);

const caseOf = (id: string) => RESPONSE_CASES.find((c) => c.id === id)!;

function inputConsistency(
  input: InputReport,
  i: number,
  run: RunReport,
  limitMs: number,
  p: string
): void {
  if (input.index !== i) fail(`${p}.index`, 'an index out of order');
  switch (input.outcome) {
    case 'pass':
      if (
        input.code !== 'ok' ||
        input.latencyMs === null ||
        input.queueMs === null ||
        !underLimit(input.latencyMs, limitMs)
      )
        fail(p, 'a pass without a correct frame under the limit');
      break;
    case 'breach':
      if (
        !BREACH_CODES.includes(input.code) ||
        input.latencyMs === null ||
        input.queueMs === null ||
        underLimit(input.latencyMs, limitMs)
      )
        fail(p, 'a breach without a late correct frame');
      break;
    case 'fail':
      if (
        input.code === 'ok' ||
        GAP_CODES.includes(input.code) ||
        BREACH_CODES.includes(input.code)
      )
        fail(p, 'a failure with a passing, missing or timing code');
      break;
    case 'gap':
      if (!GAP_CODES.includes(input.code)) fail(p, 'a gap with a measured code');
      break;
  }
  // The frames and times that each result needs (`timeline.ts`, `analyzeInputs`).
  if (input.outcome === 'pass' || input.outcome === 'breach') {
    // The first correct frame is one of the frames after the dispatch, so the first feedback
    // comes no later than it, and the window of the input holds it.
    if (input.frames < 1 || input.feedbackMs === null || input.feedbackMs > input.latencyMs!)
      fail(p, 'a correct frame without a judged frame and an earlier feedback');
  } else if (input.code === 'no-dispatch' || input.code === 'no-ack') {
    if (
      input.frames !== 0 ||
      input.latencyMs !== null ||
      input.queueMs !== null ||
      input.feedbackMs !== null
    )
      fail(p, 'times for an input that the browser never took');
  } else if (input.code === 'no-frame') {
    if (input.frames !== 0 || input.latencyMs !== null || input.queueMs === null)
      fail(p, 'a missing frame with frames or no acknowledgement');
  } else {
    // A wrong frame: judged frames, and a latency only for a correct frame that a later one broke.
    if (input.frames < 1 || input.queueMs === null || input.feedbackMs === null)
      fail(p, 'a failure without a judged frame');
    if ((input.latencyMs !== null) !== (input.code === 'unstable'))
      fail(p, 'a latency for a frame that was never correct');
  }
  if (input.frames > run.framesJudged) fail(p, 'more frames than the run judged');
  const phases = [input.pageQueueMs, input.settledMs, input.callbacks];
  const phaseGap = run.gaps.some((g) => (PHASE_GAPS as readonly string[]).includes(g));
  if (run.profile === 'production' && (phases.some((v) => v !== null) || input.acceptedMs !== null))
    fail(p, 'page phases in a production run');
  if (run.profile === 'instrumented' && !phaseGap) {
    if (phases.some((v) => v === null)) fail(p, 'instrumented phases missing without a phase gap');
    if (requiresAccepted(caseOf(run.case), i) && input.acceptedMs === null)
      fail(p, 'a required acceptance missing without a phase gap');
    const queue = input.pageQueueMs!;
    if (input.acceptedMs !== null && input.acceptedMs < queue)
      fail(p, 'acceptance before the handler');
    if (input.settledMs! < Math.max(queue, input.acceptedMs ?? 0))
      fail(p, 'settlement before the handler or acceptance');
  }
  if (run.profile === 'instrumented' && phaseGap && phases.some((v) => v !== null))
    fail(p, 'phases with a phase gap');
}

function runConsistency(run: RunReport, enforceTiming: boolean, limitMs: number, p: string): void {
  const count = inputsOf(run.case)!;
  if (run.state === 'not-run') {
    if (run.inputs.length !== 0 || run.framesJudged !== 0)
      fail(p, 'inputs or frames in a run that did not run');
  } else if (run.inputs.length !== count) fail(`${p}.inputs`, 'not every input of the case');
  else if (
    run.framesJudged === 0 &&
    run.inputs.some((i) => !['no-dispatch', 'no-ack', 'no-frame'].includes(i.code))
  )
    fail(`${p}.framesJudged`, 'a run with taken inputs and no judged frame');
  run.inputs.forEach((input, i) => inputConsistency(input, i, run, limitMs, `${p}.inputs[${i}]`));
  const has = (g: RunGap) => run.gaps.includes(g);
  if (run.framesLost > 0 !== has('frames-lost'))
    fail(`${p}.gaps`, 'lost frames disagree with the gaps');
  if (run.pageErrors > 0 !== has('page-errors'))
    fail(`${p}.gaps`, 'page errors disagree with the gaps');
  if ((run.state === 'mismatch') !== has('state-mismatch'))
    fail(`${p}.gaps`, 'the state disagrees with the gaps');
  const holds = run.profile === 'instrumented' && caseHolds(run.case);
  const required = holds && run.state !== 'not-run';
  if (run.overlap.required !== holds)
    fail(`${p}.overlap.required`, 'a requirement that differs from the case');
  if (required) {
    const proven =
      run.overlap.observed && run.overlap.gap === null && run.overlap.attribution !== 'unavailable';
    if (proven && run.overlap.heldCallbacks === 0)
      fail(`${p}.overlap`, 'an overlap with no held callback');
    if (!proven && !has('overlap-unobserved') && !has('overlap-incomplete'))
      fail(`${p}.gaps`, 'an unproven overlap with no gap');
    if (run.overlap.gap !== null && run.overlap.attribution !== 'unavailable')
      fail(`${p}.overlap`, 'an attribution with an overlap gap');
    // The held callbacks are callbacks of the held input: never more than it scheduled.
    const callbacks = run.inputs[heldPair(caseOf(run.case))!.input]?.callbacks ?? null;
    if (
      run.overlap.heldCallbacks > 0 &&
      (callbacks === null || run.overlap.heldCallbacks > callbacks)
    )
      fail(`${p}.overlap`, 'more held callbacks than the held input scheduled');
  } else if (
    run.overlap.gap !== 'not-run' ||
    run.overlap.heldCallbacks !== 0 ||
    run.overlap.attribution !== 'unavailable'
  )
    fail(`${p}.overlap`, 'an overlap in a run with no hold');
  if (run.outcome !== runOutcome(run, enforceTiming))
    fail(`${p}.outcome`, 'an outcome that its inputs and gaps do not give');
}

function reportConsistency(report: ResponseReport): void {
  const s = report.selection;
  // The fixed viewport and limit: a report cannot loosen either.
  if (report.viewport.width !== VIEWPORT.width || report.viewport.height !== VIEWPORT.height)
    fail('report.viewport', 'a viewport other than the fixed one');
  if (report.limitMs !== RESPONSE_LIMIT_MS)
    fail('report.limitMs', 'a limit other than the fixed one');
  if (s.samples < 1 || s.samples > MAX_SAMPLES) fail('report.selection.samples', 'out of range');
  const planned = plannedRuns(s);
  if (planned.length > MAX_RUNS) fail('report.selection', 'more runs than the report bound');
  const keys = report.runs.map(runKey);
  if (new Set(keys).size !== keys.length) fail('report.runs', 'a repeated run');
  if (!same([...keys].sort(), planned.map(runKey).sort()))
    fail('report.runs', 'runs that differ from the planned runs');
  report.runs.forEach((run, i) =>
    runConsistency(run, report.enforceTiming, report.limitMs, `report.runs[${i}]`)
  );
  if (!same(report.selfTest, selfTestOf(report.runs, s)))
    fail('report.selfTest', 'entries that the fault runs do not give');
  const views =
    s.profiles.length === 2
      ? s.adapters.flatMap((a) =>
          s.cases.flatMap((c) => Array.from({ length: inputsOf(c)! }, (_, v) => `${a}|${c}|${v}`))
        )
      : [];
  if (!same(report.equivalence.map((e) => `${e.adapter}|${e.case}|${e.view}`).sort(), views.sort()))
    fail('report.equivalence', 'entries that differ from the selected views');
  report.equivalence.forEach((e, i) => {
    if (e.equal !== (e.pixels !== null && e.pixels <= NOISE_PIXELS))
      fail(`report.equivalence[${i}]`, 'an equality that its pixels do not give');
  });
  if (!same(report.timing, timingOf(report.runs, s, report.limitMs)))
    fail('report.timing', 'groups that the runs do not give');
  if (report.outcome !== reportOutcome(report))
    fail('report.outcome', 'an outcome that the report does not give');
}

/** Checks `value` as a response report. Returns the reason of the first refusal, or null. */
export function validateResponseReport(value: unknown): string | null {
  try {
    reportCheck(value, 'report');
    reportConsistency(value as ResponseReport);
    return null;
  } catch (error) {
    if (error instanceof ReportError) return error.message;
    throw error;
  }
}
