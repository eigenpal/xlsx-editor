// Tests of the response report contract: a report built from the real outcome functions passes,
// and each corruption that a writer or a hostile file could make is refused. No browser.

import { describe, expect, test } from 'bun:test';
import { RESPONSE_CASES } from './cases.ts';
import type { CaseRun } from './observer.ts';
import { DISPLAY_FAULTS, plannedRuns, type Selection } from './plan.ts';
import {
  reportOutcome,
  RESPONSE_SCHEMA,
  RESPONSE_VERSION,
  selfTestOf,
  timingOf,
  validateResponseReport,
  type ResponseReport,
} from './report.ts';
import { checkedReport, runReport } from './response.ts';

const caseOf = (id: string) => RESPONSE_CASES.find((c) => c.id === id)!;

/** A clean measured run of `id`: every input correct at `ms`, with phases when instrumented. */
function cleanRun(id: string, instrumented: boolean, ms = 40): CaseRun {
  const def = caseOf(id);
  return {
    inputs: def.inputs.map((_, index) => ({
      index,
      outcome: 'pass',
      code: 'ok',
      latencyMs: ms + index,
      queueMs: 2,
      feedbackMs: ms,
      frames: 2,
      firstCorrectAt: 100 + ms,
    })),
    state: 'match',
    framesJudged: def.inputs.length * 2,
    framesLost: 0,
    observerLagMs: 3,
    phases: instrumented
      ? def.inputs.map(() => ({ queueMs: 1, acceptedMs: 2, settledMs: 5, callbacks: 1 }))
      : null,
    phaseGap: null,
    overlap:
      instrumented && def.hold !== null
        ? { observed: true, heldCallbacks: 1, attribution: 'ok', gap: null }
        : null,
    pageErrors: 0,
    evidence: def.inputs.map(() => null),
  };
}

/** A complete, valid report of `selection`, built only from the exported outcome functions. */
function reportOf(selection: Selection): ResponseReport {
  const runs = plannedRuns(selection).map((p) =>
    runReport(p, cleanRun(p.case, p.profile === 'instrumented'), null, false)
  );
  const equivalence =
    selection.profiles.length === 2
      ? selection.adapters.flatMap((adapter) =>
          selection.cases.flatMap((id) =>
            caseOf(id).inputs.map((_, view) => ({
              adapter,
              case: id,
              view,
              pixels: 0,
              equal: true,
            }))
          )
        )
      : [];
  const partial: Omit<ResponseReport, 'outcome'> = {
    schema: RESPONSE_SCHEMA,
    version: RESPONSE_VERSION,
    revision: 'worktree',
    browser: '140.0.7339.16',
    viewport: { width: 900, height: 600 },
    limitMs: 200,
    enforceTiming: false,
    selection,
    runs,
    selfTest: selfTestOf(runs, selection),
    equivalence,
    timing: timingOf(runs, selection, 200),
    cleanup: { failures: 0, portsFree: true, foldersLeft: 0 },
  };
  return { ...partial, outcome: reportOutcome(partial) };
}

const SMALL: Selection = {
  adapters: ['react'],
  profiles: ['production'],
  cases: ['input.suffix'],
  samples: 1,
  selfTest: false,
};
const BOTH: Selection = {
  adapters: ['react'],
  profiles: ['production', 'instrumented'],
  cases: ['input.suffix', 'edit.overlap'],
  samples: 2,
  selfTest: false,
};

type Mutable = Record<string, any>;
const copyOf = (r: ResponseReport): Mutable => structuredClone(r) as Mutable;

describe('response report', () => {
  test('reports built from the outcome functions pass, also through JSON', () => {
    for (const s of [SMALL, BOTH]) {
      const r = reportOf(s);
      expect(validateResponseReport(structuredClone(r))).toBeNull();
      expect(validateResponseReport(JSON.parse(JSON.stringify(r)))).toBeNull();
      expect(r.outcome).toBe('pass');
    }
  });

  test('an injected field is refused, also a constructor or a prototype key, and the key is not echoed', () => {
    const extra = copyOf(reportOf(SMALL));
    extra.runs[0].text = 'alpha';
    const ctor = copyOf(reportOf(SMALL));
    ctor.runs[0].constructor = { private: 'path' };
    const proto = JSON.parse(
      JSON.stringify(reportOf(SMALL)).replace('{"schema"', '{"__proto__":{"x":1},"schema"')
    );
    for (const bad of [extra, ctor, proto]) {
      const why = validateResponseReport(bad);
      expect(why).not.toBeNull();
      expect(why).not.toContain('alpha');
      expect(why).not.toContain('path');
    }
    expect(validateResponseReport(Object.assign(Object.create(null), reportOf(SMALL)))).toContain(
      'an object'
    );
  });

  test('an unknown case, fault, code, version or a missing field is refused', () => {
    const edits: ((r: Mutable) => void)[] = [
      (r) => (r.runs[0].case = 'input.other'),
      (r) => (r.runs[0].fault = 'made-up'),
      (r) => (r.runs[0].inputs[0].code = 'alpha-omega'),
      (r) => (r.version = 9999),
      (r) => (r.version = 1),
      (r) => delete r.cleanup,
      (r) => (r.selection.cases = ['input.other']),
      (r) => (r.runs[0].injectedDelayMs = 7),
    ];
    for (const edit of edits) {
      const r = copyOf(reportOf(SMALL));
      edit(r);
      expect(validateResponseReport(r)).not.toBeNull();
    }
  });

  test('a missing, extra or repeated run is refused', () => {
    const missing = copyOf(reportOf(BOTH));
    missing.runs.pop();
    const extra = copyOf(reportOf(SMALL));
    extra.runs.push({ ...extra.runs[0], sample: 1 });
    const repeated = copyOf(reportOf(BOTH));
    repeated.runs[1] = repeated.runs[0];
    for (const bad of [missing, extra, repeated])
      expect(validateResponseReport(bad)).toContain('report.runs');
  });

  test('an outcome that its values do not give is refused', () => {
    const edits: ((r: Mutable) => void)[] = [
      // A pass with no latency.
      (r) => (r.runs[0].inputs[0].latencyMs = null),
      // A failed input under a passing run.
      (r) => {
        r.runs[0].inputs[0].outcome = 'fail';
        r.runs[0].inputs[0].code = 'caret-hidden';
      },
      // A passing input with a failing code.
      (r) => (r.runs[0].inputs[0].code = 'caret-hidden'),
      // A pass over the limit.
      (r) => (r.runs[0].inputs[0].latencyMs = 200),
      // Lost frames with no gap.
      (r) => (r.runs[0].framesLost = 1),
      // A run marked failed in a passing report.
      (r) => (r.runs[0].outcome = 'fail'),
      // A failed report outcome with clean runs, and a pass with a cleanup failure.
      (r) => (r.outcome = 'fail'),
      (r) => (r.cleanup.failures = 1),
      // Phases in a production run.
      (r) => (r.runs[0].inputs[0].pageQueueMs = 1),
    ];
    for (const edit of edits) {
      const r = copyOf(reportOf(SMALL));
      edit(r);
      expect(validateResponseReport(r)).not.toBeNull();
    }
  });

  test('instrumented phases must be complete and ordered, and a held pair must be proven', () => {
    const at = (r: Mutable, profile: string, id: string) =>
      r.runs.find((x: Mutable) => x.profile === profile && x.case === id && x.sample === 0);
    const edits: ((r: Mutable) => void)[] = [
      (r) => (at(r, 'instrumented', 'input.suffix').inputs[0].settledMs = null),
      (r) => (at(r, 'instrumented', 'input.suffix').inputs[0].settledMs = 0.5),
      (r) => (at(r, 'instrumented', 'input.suffix').inputs[0].acceptedMs = 0.5),
      (r) => (at(r, 'instrumented', 'edit.overlap').overlap.heldCallbacks = 0),
      (r) => {
        const run = at(r, 'instrumented', 'edit.overlap');
        run.overlap = { ...run.overlap, observed: false };
      },
      (r) => (at(r, 'instrumented', 'edit.overlap').overlap.required = false),
      (r) => (at(r, 'production', 'edit.overlap').overlap.required = true),
    ];
    for (const edit of edits) {
      const r = copyOf(reportOf(BOTH));
      edit(r);
      expect(validateResponseReport(r)).not.toBeNull();
    }
  });

  test('a pass needs judged frames and an earlier feedback, and the fixed viewport and limit', () => {
    const edits: ((r: Mutable) => void)[] = [
      (r) => (r.runs[0].framesJudged = 0),
      (r) => (r.runs[0].inputs[0].frames = 0),
      (r) => (r.runs[0].inputs[0].frames = r.runs[0].framesJudged + 1),
      (r) => (r.runs[0].inputs[0].feedbackMs = null),
      (r) => (r.runs[0].inputs[0].feedbackMs = 10_000),
      (r) => (r.viewport.width = 0),
      (r) => (r.viewport.height = 6000),
      (r) => (r.limitMs = 500_000),
      (r) => (r.limitMs = 199),
    ];
    for (const edit of edits) {
      const r = copyOf(reportOf(SMALL));
      edit(r);
      expect(validateResponseReport(r)).not.toBeNull();
    }
  });

  test('an input the browser never took has no times, and a wrong frame has no latency', () => {
    const noAck = copyOf(reportOf(SMALL));
    Object.assign(noAck.runs[0].inputs[1], {
      outcome: 'fail',
      code: 'no-ack',
      latencyMs: null,
      queueMs: null,
      feedbackMs: null,
      frames: 0,
    });
    noAck.runs[0].outcome = 'fail';
    noAck.timing = timingOf(noAck.runs, SMALL, 200);
    noAck.outcome = 'fail';
    expect(validateResponseReport(structuredClone(noAck))).toBeNull();
    const timed = structuredClone(noAck);
    timed.runs[0].inputs[1].queueMs = 3;
    expect(validateResponseReport(timed)).not.toBeNull();
    const wrong = copyOf(reportOf(SMALL));
    Object.assign(wrong.runs[0].inputs[0], { outcome: 'fail', code: 'caret-hidden' });
    wrong.runs[0].outcome = 'fail';
    wrong.timing = timingOf(wrong.runs, SMALL, 200);
    wrong.outcome = 'fail';
    // A wrong frame keeps the latency of a correct frame: refused.
    expect(validateResponseReport(structuredClone(wrong))).toContain('never correct');
  });

  test('a required acceptance and the held callbacks agree with the instrumented phases', () => {
    const at = (r: Mutable, id: string) =>
      r.runs.find((x: Mutable) => x.profile === 'instrumented' && x.case === id && x.sample === 0);
    const accepted = copyOf(reportOf(BOTH));
    // input.suffix types into an open editor: each input needs an acceptance.
    at(accepted, 'input.suffix').inputs[0].acceptedMs = null;
    expect(validateResponseReport(accepted)).toContain('required acceptance');
    const held = copyOf(reportOf(BOTH));
    at(held, 'edit.overlap').overlap.heldCallbacks = 1_000_000;
    expect(validateResponseReport(held)).toContain('held callbacks');
    const none = copyOf(reportOf(BOTH));
    at(none, 'edit.overlap').inputs[0].callbacks = 0;
    expect(validateResponseReport(none)).toContain('held callbacks');
  });

  test('timing groups never pool inputs, and a claimed percentile needs its samples', () => {
    const r = reportOf(BOTH);
    // One group for each profile, adapter, case and input.
    expect(r.timing.groups).toHaveLength(
      2 * (caseOf('input.suffix').inputs.length + caseOf('edit.overlap').inputs.length)
    );
    expect(
      r.timing.groups.every((g) => g.samples === 2 && g.p95Ms === null && g.p99Ms === null)
    ).toBe(true);
    const claimed = copyOf(r);
    claimed.timing.groups[0].p95Ms = 41;
    expect(validateResponseReport(claimed)).toContain('report.timing');
    const pooled = copyOf(r);
    pooled.timing.groups[0].samples = 4;
    expect(validateResponseReport(pooled)).toContain('report.timing');
  });

  test('100 samples of one case give a p95 and a p99 of that input only', () => {
    const many: Selection = { ...SMALL, samples: 100 };
    const r = reportOf(many);
    expect(r.runs).toHaveLength(100);
    expect(validateResponseReport(structuredClone(r))).toBeNull();
    expect(
      r.timing.groups.map((g) => [g.input, g.samples, g.p95Ms !== null, g.p99Ms !== null])
    ).toEqual([
      [0, 100, true, true],
      [1, 100, true, true],
    ]);
  });

  test('a number that is not finite is refused before serialization', () => {
    const r = copyOf(reportOf(SMALL));
    r.runs[0].observerLagMs = Number.NaN;
    expect(checkedReport(r as ResponseReport).problem).toContain('finite number');
    const inf = copyOf(reportOf(SMALL));
    inf.runs[0].inputs[0].queueMs = Number.POSITIVE_INFINITY;
    expect(checkedReport(inf as ResponseReport).problem).toContain('finite number');
  });

  test('equivalence must cover every view of both builds and agree with its pixels', () => {
    const missing = copyOf(reportOf(BOTH));
    missing.equivalence.pop();
    expect(validateResponseReport(missing)).toContain('report.equivalence');
    const wrong = copyOf(reportOf(BOTH));
    wrong.equivalence[0].pixels = 500;
    expect(validateResponseReport(wrong)).toContain('report.equivalence');
  });

  test('a fault counts only from a clean fault run, with the narrow exception for stopping faults', () => {
    const s: Selection = { ...SMALL, selfTest: true };
    const base = reportOf(s);
    /** The runs with each fault run as the observer gives it for a detected fault. */
    const detected = base.runs.map((r) => {
      const d = DISPLAY_FAULTS.find((f) => f.fault === r.fault);
      if (!d) return r;
      const inputs = r.inputs.map((i, k) => {
        if (k === d.input)
          return d.code === 'delayed-repaint' || d.code === 'blocked-input'
            ? {
                ...i,
                outcome: 'breach' as const,
                code: d.code,
                latencyMs: 300,
                feedbackMs: 290,
                queueMs: d.code === 'blocked-input' ? 290 : 2,
              }
            : { ...i, outcome: 'fail' as const, code: d.code, latencyMs: null };
        if (k > d.input && d.stops)
          return {
            ...i,
            outcome: 'gap' as const,
            code: 'no-dispatch',
            latencyMs: null,
            queueMs: null,
            feedbackMs: null,
            frames: 0,
          };
        return i;
      });
      const state = d.stops ? ('mismatch' as const) : r.state;
      const gaps = d.stops ? (['state-mismatch'] as const) : [];
      return { ...r, inputs, state, gaps: [...gaps] };
    });
    const entries = (runs: typeof base.runs) =>
      selfTestOf(runs, s).filter((e) => DISPLAY_FAULTS.some((f) => f.fault === e.fault));
    expect(entries(detected).every((e) => e.detected)).toBe(true);
    const spoil = (fault: string, change: Record<string, unknown>) =>
      entries(detected.map((r) => (r.fault === fault ? { ...r, ...change } : r))).find(
        (e) => e.fault === fault
      )!.detected;
    expect(spoil('caret-hidden', { framesLost: 1, gaps: ['state-mismatch', 'frames-lost'] })).toBe(
      false
    );
    expect(spoil('blocked-input', { pageErrors: 1, gaps: ['page-errors'] })).toBe(false);
    // A fault that does not stop the run may not end in a state mismatch.
    expect(spoil('delayed-repaint', { state: 'mismatch', gaps: ['state-mismatch'] })).toBe(false);
    // A stopping fault must leave the later input undispatched.
    const sent = detected.map((r) =>
      r.fault === 'stale-suffix'
        ? {
            ...r,
            inputs: [
              r.inputs[0]!,
              { ...r.inputs[1]!, code: 'stale-suffix', outcome: 'fail' as const },
            ],
          }
        : r
    );
    expect(entries(sent).find((e) => e.fault === 'stale-suffix')!.detected).toBe(false);
  });

  test('a delay control with a state mismatch or a page error proves no delay', () => {
    const s: Selection = { ...SMALL, selfTest: true };
    const delayed = (change: Record<string, unknown>) =>
      reportOf(s).runs.map((r) =>
        r.injectedDelayMs > 0
          ? {
              ...r,
              inputs: r.inputs.map((i) => ({ ...i, latencyMs: 130, feedbackMs: 125 })),
              ...change,
            }
          : r
      );
    const entry = (runs: ReturnType<typeof delayed>) =>
      selfTestOf(runs, s).find((e) => e.fault === 'delay-control')!;
    expect(entry(delayed({})).actual).toBe('measured-delay');
    expect(entry(delayed({ state: 'mismatch', gaps: ['state-mismatch'] })).actual).toBe(
      'missed-delay'
    );
    expect(entry(delayed({ pageErrors: 1, gaps: ['page-errors'] })).actual).toBe('missed-delay');
  });

  test('the self-test entries must equal a recomputation from the fault runs', () => {
    const s: Selection = { ...SMALL, selfTest: true };
    const r = copyOf(reportOf(s));
    // The clean fault runs give no fault codes, so no fault counts as detected.
    expect(r.selfTest.every((e: Mutable) => e.detected === false)).toBe(true);
    expect(r.outcome).toBe('fail');
    expect(validateResponseReport(structuredClone(r))).toBeNull();
    r.selfTest[0].detected = true;
    expect(validateResponseReport(r)).toContain('report.selfTest');
  });
});
