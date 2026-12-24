/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The pattern extensions of ECMA-376 Part 1, 18.17.2.4 are bounded
// before any value can reach the workbook. See writer-patterns.test.ts.
import { expect, test } from 'bun:test';
import { CapReached, resolveEngineLimits, RunCounter } from '../../../engine-limits';
import { compile, find } from '../machine';
import { UnsupportedPattern } from '../parse';

function visits(source: string, text: string, maxRunSteps = 200000) {
  const counter = new RunCounter(resolveEngineLimits({ maxRunSteps }));
  const program = compile(source, counter);
  const hit = find(program, Array.from(text), 0, false, counter);
  return { hit, steps: counter.steps };
}
test('overlapping alternatives have bounded work on a missing suffix', () => {
  const source = '^(?:a|aa)+b$';
  const a = visits(source, 'a'.repeat(2048));
  const b = visits(source, 'a'.repeat(4096));
  expect(a.hit).toBeUndefined();
  expect(b.hit).toBeUndefined();
  expect(b.steps).toBeLessThanOrEqual(a.steps * 2);
  expect(b.steps).toBeLessThan(100000);
  expect(visits(source, 'a'.repeat(4096) + 'b').hit?.end).toBe(4097);
});
test('an empty loop and a nested repetition cannot expand unbounded work', () => {
  const hit = visits('^(?:a?)*b', 'ba');
  expect(hit.hit?.end).toBe(1);
  expect(hit.steps).toBeLessThan(100);
  for (const pattern of [
    '(?:a{128}){128}',
    '(?:(?:){128}){128}',
    'a{1000000000000}',
    'a'.repeat(513),
  ])
    expect(() => visits(pattern, 'b')).toThrow(UnsupportedPattern);
});
test('the instruction budget still applies to a partial match and capture copies', () => {
  const source = '((a|ab)+)z';
  const text = 'ab'.repeat(100) + 'z';
  const { hit, steps } = visits(source, text);
  expect(hit?.start).toBe(0);
  expect(hit?.end).toBe(201);
  expect(visits(source, text, steps).hit).toEqual(hit);
  try {
    visits(source, text, steps - 1);
    throw Error('Expected a step cap');
  } catch (e) {
    expect(e).toBeInstanceOf(CapReached);
    expect(e).toMatchObject({ cap: 'run-steps' });
  }
});
