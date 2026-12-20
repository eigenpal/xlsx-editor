import { test, expect } from 'bun:test';
import { serverTrials, stopInQueued } from './server.ts';

test('views and watches release reads, timers, credit and stale results', async () => {
  const out = await serverTrials();
  expect(out.controls.filter((c) => !c.detected)).toEqual([]);
  expect(
    out.observations.filter((o) => o.differences.length && o.check.includes('.release.'))
  ).toEqual([]);
});
test('a queued status callback can dispose before the calculation port runs', async () => {
  expect(await stopInQueued(true)).toEqual({ sent: [], calls: [] });
  expect(await stopInQueued(false)).toEqual({ sent: ['queued'], calls: [] });
});
