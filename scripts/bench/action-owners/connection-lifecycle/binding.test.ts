import { expect, test } from 'bun:test';
import { bindingTrials, revisionExpected, revisionRun } from './binding.ts';

test('abort listeners and timers follow the binding', async () => {
  const result = await bindingTrials();
  expect(result.controls.filter((c) => !c.detected)).toEqual([]);
  expect(
    result.observations.filter((o) => o.differences.length && !o.check.includes('.recycled.'))
  ).toEqual([]);
  expect(await revisionRun(false)).toEqual(revisionExpected);
});
test('a late callback cannot cancel the replacement retry', async () => {
  expect(await revisionRun(true)).toEqual(revisionExpected);
});
