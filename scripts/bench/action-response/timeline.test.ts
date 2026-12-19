// Tests of the input timing on an injected clock: exact boundaries, queue and repaint breaches,
// missing frames, instability and the percentile minima.

import { describe, expect, test } from 'bun:test';
import {
  analyzeInputs,
  percentile,
  summarize,
  underLimit,
  type FrameTimes,
  type InputTimes,
} from './timeline.ts';
import type { FrameVerdict } from './verdict.ts';

const OK: FrameVerdict = { code: 'ok', correct: true, blinkOnly: false, pixels: 0 };
const BLINK: FrameVerdict = { code: 'caret-hidden', correct: false, blinkOnly: true, pixels: 3 };
const STALE: FrameVerdict = { code: 'stale-suffix', correct: false, blinkOnly: false, pixels: 40 };

const at = (receivedAt: number, verdicts: Record<number, FrameVerdict>): FrameTimes => ({
  receivedAt,
  verdicts: new Map(Object.entries(verdicts).map(([k, v]) => [Number(k), v])),
});

const input = (
  scheduledAt: number,
  dispatchedAt: number | null = scheduledAt,
  ackedAt: number | null = dispatchedAt
): InputTimes => ({
  scheduledAt,
  dispatchedAt,
  ackedAt,
});

describe('the 200 ms limit on an injected clock', () => {
  test('199 ms passes, 200 ms and 201 ms breach', () => {
    for (const [ms, outcome] of [
      [199, 'pass'],
      [200, 'breach'],
      [201, 'breach'],
    ] as const) {
      const [r] = analyzeInputs([input(1000, 1000, 1002)], [at(1000 + ms, { 0: OK })]);
      expect(r!.outcome).toBe(outcome);
      expect(r!.latencyMs).toBe(ms);
    }
    expect(underLimit(199.999)).toBe(true);
    expect(underLimit(200)).toBe(false);
    expect(underLimit(Number.NaN)).toBe(false);
  });

  test('a late acknowledgement is blocked-input, a prompt one with a late frame is delayed-repaint', () => {
    const blocked = analyzeInputs([input(0, 0, 290)], [at(300, { 0: OK })]);
    expect(blocked[0]!.code).toBe('blocked-input');
    expect(blocked[0]!.queueMs).toBe(290);
    const late = analyzeInputs([input(0, 0, 3)], [at(310, { 0: OK })]);
    expect(late[0]!.code).toBe('delayed-repaint');
  });

  test('a dispatched input that the browser never acknowledged fails, even with a correct frame', () => {
    const [r] = analyzeInputs([input(0, 0, null)], [at(20, { 0: OK })]);
    expect(r).toMatchObject({ outcome: 'fail', code: 'no-ack', latencyMs: null, queueMs: null });
  });

  test('the queue counts from the scheduled arrival, not from the dispatch', () => {
    const [r] = analyzeInputs([input(0, 250, 252)], [at(260, { 0: OK })]);
    expect(r!.latencyMs).toBe(260);
    expect(r!.code).toBe('blocked-input');
  });
});

describe('frames of each input', () => {
  test('a frame before the dispatch never counts', () => {
    const [r] = analyzeInputs([input(100)], [at(90, { 0: OK })]);
    expect(r).toMatchObject({ outcome: 'gap', code: 'no-frame' });
  });

  test('an input with no correct frame fails with the code of its last frame', () => {
    const [r] = analyzeInputs([input(0)], [at(10, { 0: STALE }), at(30, { 0: BLINK })]);
    expect(r).toMatchObject({ outcome: 'fail', code: 'caret-hidden', frames: 2 });
  });

  test('a blink after the first correct frame keeps the input stable, a stale frame does not', () => {
    expect(analyzeInputs([input(0)], [at(10, { 0: OK }), at(510, { 0: BLINK })])[0]!.code).toBe(
      'ok'
    );
    expect(analyzeInputs([input(0)], [at(10, { 0: OK }), at(40, { 0: STALE })])[0]!.code).toBe(
      'unstable'
    );
  });

  test('the next input measures its own queue behind the first', () => {
    const results = analyzeInputs(
      [input(0, 0, 2), input(20, 20, 330)],
      [at(15, { 0: OK, 1: STALE }), at(340, { 0: STALE, 1: OK })]
    );
    expect(results[0]).toMatchObject({ outcome: 'pass', latencyMs: 15 });
    expect(results[1]).toMatchObject({ outcome: 'breach', code: 'blocked-input', latencyMs: 320 });
  });

  test('an input that was never sent is a gap', () => {
    expect(analyzeInputs([input(0, null, null)], [])[0]).toMatchObject({
      outcome: 'gap',
      code: 'no-dispatch',
    });
  });
});

describe('summary', () => {
  test('percentiles need their sample minima', () => {
    expect(
      percentile(
        Array.from({ length: 19 }, (_, i) => i),
        95
      )
    ).toBeNull();
    expect(
      percentile(
        Array.from({ length: 20 }, (_, i) => i),
        95
      )
    ).toBe(18);
    expect(
      percentile(
        Array.from({ length: 99 }, (_, i) => i),
        99
      )
    ).toBeNull();
  });

  test('every breach is listed, and the worst pair names the slowest next input', () => {
    const s = summarize([
      { key: 'a', index: 0, latencyMs: 20 },
      { key: 'a', index: 1, latencyMs: 250 },
      { key: 'b', index: 0, latencyMs: 210 },
      { key: 'b', index: 1, latencyMs: 30 },
    ]);
    expect(s.breaches.map((b) => `${b.key}${b.index}`)).toEqual(['a1', 'b0']);
    expect(s.worstPair).toEqual({ key: 'a', firstMs: 20, nextMs: 250 });
    expect(s.medianMs).toBe(30);
    expect(s.p95Ms).toBeNull();
  });
});
