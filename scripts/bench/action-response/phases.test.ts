// Tests of the instrumented phases and the overlap verdict: each tracer defect gives its gap,
// never a pass. No browser: each verdict comes from a fixed trace.

import { describe, expect, test } from 'bun:test';
import { RESPONSE_CASES } from './cases.ts';
import type { TracedAction, TracedCallback, TraceState } from './page.ts';
import {
  acceptedKinds,
  callbackValid,
  heldPair,
  overlapOf,
  phasesOf,
  requiresAccepted,
} from './phases.ts';

const caseOf = (id: string) => RESPONSE_CASES.find((c) => c.id === id)!;

const action = (over: Partial<TracedAction>): TracedAction => ({
  id: 1,
  kind: 'key',
  eventAt: 0,
  handlerAt: 1,
  acceptedAt: null,
  settledAt: 60,
  outstanding: 0,
  overlapping: {},
  ...over,
});

const callback = (over: Partial<TracedCallback>): TracedCallback => ({
  api: 'timeout',
  cause: 1,
  ranAs: 1,
  scheduledAt: 2,
  ranAt: 50,
  held: true,
  cancelled: false,
  ...over,
});

const trace = (callbacks: TracedCallback[], lost = 0, heldNow = 0): TraceState => ({
  actions: [],
  callbacks,
  lost,
  unattributed: 0,
  heldNow,
});

describe('phases', () => {
  const suffix = caseOf('input.suffix');
  // Two typed characters into an open editor: each must reach the draft through an input event.
  const pair = (over: [Partial<TracedAction>, Partial<TracedAction>] = [{}, {}]) => [
    action({ id: 1, eventAt: 0, handlerAt: 1, acceptedAt: 2, settledAt: 5, ...over[0] }),
    action({ id: 2, eventAt: 10, handlerAt: 11, acceptedAt: 12, settledAt: 15, ...over[1] }),
  ];

  test('complete, ordered and settled actions give one phase set for each input', () => {
    expect(requiresAccepted(suffix, 0)).toBe(true);
    const out = phasesOf(suffix, pair(), trace([callback({ cause: 1, ranAt: 4, held: false })]));
    expect(out.gap).toBeNull();
    expect(out.phases).toEqual([
      { queueMs: 1, acceptedMs: 2, settledMs: 5, callbacks: 1 },
      { queueMs: 1, acceptedMs: 2, settledMs: 5, callbacks: 0 },
    ]);
  });

  test('a missing, extra, reordered or wrong-kind action is unpaired', () => {
    const [a, b] = pair();
    for (const actions of [[a!], [a!, b!, b!], [b!, a!], [a!, { ...b!, kind: 'zoom' }]])
      expect(phasesOf(suffix, actions as TracedAction[], trace([])).gap).toBe('unpaired-actions');
  });

  test('a text input during a composition is traced as a composition', () => {
    const compose = caseOf('input.compose');
    const kinds = compose.inputs.map((_, i) => acceptedKinds(compose, i));
    const text = compose.inputs.findIndex((input) => input.step.kind === 'text');
    expect(text).toBeGreaterThan(0);
    expect(kinds[text]).toEqual(['composition']);
    expect(kinds[0]).toEqual(['composition']);
    expect(requiresAccepted(compose, text)).toBe(true);
  });

  test('settlement before acceptance, or acceptance before the handler, is invalid', () => {
    expect(phasesOf(suffix, pair([{ settledAt: 1.5 }, {}]), trace([])).gap).toBe('phases-invalid');
    expect(phasesOf(suffix, pair([{ acceptedAt: 0.5 }, {}]), trace([])).gap).toBe('phases-invalid');
    expect(phasesOf(suffix, pair([{ handlerAt: -1 }, {}]), trace([])).gap).toBe('phases-invalid');
    expect(phasesOf(suffix, pair([{ settledAt: Number.NaN }, {}]), trace([])).gap).toBe(
      'phases-invalid'
    );
  });

  test('a required acceptance that never came is invalid', () => {
    expect(phasesOf(suffix, pair([{ acceptedAt: null }, {}]), trace([])).gap).toBe(
      'phases-invalid'
    );
  });

  test('an unsettled action, open work, or work after the settlement is unsettled', () => {
    expect(phasesOf(suffix, pair([{ settledAt: null }, {}]), trace([])).gap).toBe(
      'phases-unsettled'
    );
    expect(phasesOf(suffix, pair([{ outstanding: 1 }, {}]), trace([])).gap).toBe(
      'phases-unsettled'
    );
    const notRun = callback({ cause: 1, ranAt: null, ranAs: null, held: false });
    expect(phasesOf(suffix, pair(), trace([notRun])).gap).toBe('phases-unsettled');
    const late = callback({ cause: 1, ranAt: 9, held: false });
    expect(phasesOf(suffix, pair(), trace([late])).gap).toBe('phases-unsettled');
    // A cancelled callback that never ran is closed.
    expect(phasesOf(suffix, pair(), trace([{ ...notRun, cancelled: true }])).gap).toBeNull();
  });

  test('a callback that ran with no owner, ran before it was scheduled, or ran and was cancelled is invalid', () => {
    const bad = [
      callback({ cause: 1, ranAt: 4, ranAs: null, held: false }),
      callback({ cause: 1, scheduledAt: 4, ranAt: 3, held: false }),
      callback({ cause: 1, ranAt: 4, cancelled: true, held: false }),
      callback({ cause: 1, ranAt: null, ranAs: 1, held: false }),
    ];
    for (const c of bad) {
      expect(callbackValid(c)).toBe(false);
      expect(phasesOf(suffix, pair(), trace([c])).gap).toBe('phases-invalid');
    }
    expect(callbackValid(callback({ ranAt: 4 }))).toBe(true);
  });

  test('lost records are a gap before anything else', () => {
    expect(phasesOf(suffix, pair(), trace([], 1)).gap).toBe('lost-records');
  });
});

describe('overlap verdict', () => {
  const first = action({ id: 1, settledAt: 60 });
  const second = action({ id: 2, handlerAt: 30, overlapping: { '1': 2 } });

  test('a held callback that runs after the second input under its cause is a correct overlap', () => {
    expect(
      overlapOf(first, second, trace([callback({}), callback({ held: false, ranAt: 5 })]))
    ).toEqual({
      observed: true,
      heldCallbacks: 1,
      attribution: 'ok',
      gap: null,
    });
  });

  test('a callback charged to the newer input is misattributed', () => {
    expect(overlapOf(first, second, trace([callback({ ranAs: 2 })])).attribution).toBe(
      'misattributed'
    );
  });

  test('no deferred work, no held work and lost records are gaps', () => {
    expect(overlapOf(first, second, trace([])).gap).toBe('no-deferred-work');
    expect(overlapOf(first, second, trace([callback({ held: false, ranAt: 5 })])).gap).toBe(
      'no-held-work'
    );
    expect(overlapOf(first, second, trace([callback({})], 1)).gap).toBe('lost-records');
  });

  test('a held callback that never ran, or a hold still open, is unclosed', () => {
    expect(overlapOf(first, second, trace([callback({ ranAt: null, ranAs: null })])).gap).toBe(
      'held-unclosed'
    );
    expect(overlapOf(first, second, trace([callback({})], 0, 1)).gap).toBe('held-unclosed');
  });

  test('a held callback that ran before the second input was released early', () => {
    expect(overlapOf(first, second, trace([callback({ ranAt: 20 })])).gap).toBe('released-early');
  });

  test('a first input that settled before its last held callback is unsettled', () => {
    expect(overlapOf({ ...first, settledAt: 40 }, second, trace([callback({})])).gap).toBe(
      'unsettled'
    );
    expect(overlapOf({ ...first, settledAt: null }, second, trace([callback({})])).gap).toBe(
      'unsettled'
    );
  });

  test('a held callback that ran with no owner or ran although cancelled is invalid, never ok', () => {
    expect(overlapOf(first, second, trace([callback({ ranAs: null })])).gap).toBe(
      'callbacks-invalid'
    );
    expect(overlapOf(first, second, trace([callback({ cancelled: true })])).gap).toBe(
      'callbacks-invalid'
    );
  });

  test('held callbacks that were all cancelled prove no overlap', () => {
    const cancelled = callback({ ranAt: null, ranAs: null, cancelled: true });
    expect(overlapOf(first, second, trace([cancelled])).gap).toBe('no-held-work');
  });

  test('a commit whose held work ran during the draft before the second commit is released early', () => {
    // edit.supersede: the pair is the first commit and the second commit, not the draft between.
    const def = RESPONSE_CASES.find((c) => c.id === 'edit.supersede')!;
    expect(heldPair(def)).toEqual({ input: 0, until: 2 });
    const commit = action({ id: 1, settledAt: 60 });
    const draft = action({ id: 2, eventAt: 20, handlerAt: 21, overlapping: { '1': 1 } });
    const second = action({ id: 3, eventAt: 40, handlerAt: 41, overlapping: { '1': 1 } });
    const actions = [commit, draft, second];
    const pairOf = (t: TraceState) =>
      overlapOf(actions[def.hold!.input]!, actions[def.hold!.until]!, t);
    expect(pairOf(trace([callback({ ranAt: 30 })])).gap).toBe('released-early');
    expect(pairOf(trace([callback({ ranAt: 50 })]))).toEqual({
      observed: true,
      heldCallbacks: 1,
      attribution: 'ok',
      gap: null,
    });
    // The second commit started when the hold had closed: no overlap is observed.
    const late = overlapOf(
      commit,
      { ...second, overlapping: {} },
      trace([callback({ ranAt: 50 })])
    );
    expect(late.observed).toBe(false);
  });

  test('every held pair is two measured inputs in order', () => {
    for (const def of RESPONSE_CASES) {
      const pair = heldPair(def);
      if (pair) expect(pair.input).toBeLessThan(pair.until);
    }
    const base = RESPONSE_CASES.find((c) => c.id === 'edit.overlap')!;
    expect(() => heldPair({ ...base, hold: { input: 1, until: 1 } })).toThrow(RangeError);
    expect(() => heldPair({ ...base, hold: { input: 0, until: 2 } })).toThrow(RangeError);
  });

  test('every gap leaves the attribution unavailable', () => {
    for (const t of [
      trace([]),
      trace([callback({ ranAt: 20 })]),
      trace([callback({ ranAt: null })]),
    ])
      expect(overlapOf(first, second, t).attribution).toBe('unavailable');
  });
});
