/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// XMATCH modes through the lookup family alone. The connected writer tests cover persistence.
import { describe, expect, test } from 'bun:test';
import { column, evalExt, GRID, value } from './extended-eval';

const NOT = 'function-not-calculated XMATCH';

describe('XMATCH modes', () => {
  test('exact, forward and reverse', () => {
    expect(value('XMATCH(30,A1:A6)', GRID)).toBe('2');
    expect(value('XMATCH(30,A1:A6,0,1)', GRID)).toBe('2');
    expect(value('XMATCH(30,A1:A6,0,-1)', GRID)).toBe('4');
    expect(value('XMATCH(99,A1:A6)', GRID)).toBe('#N/A');
    expect(value('XMATCH(40,A8:F8)', GRID)).toBe('5');
    expect(value('XMATCH("APPLE",K1:K4)', GRID)).toBe('1');
    expect(value('_xlfn.XMATCH("banana",K1:K4)', GRID)).toBe('3');
    // A wildcard is literal in the exact mode.
    expect(value('XMATCH("ap*",K1:K4)', GRID)).toBe('#N/A');
    expect(value('XMATCH(TRUE,{FALSE,TRUE})')).toBe('2');
    expect(value('XMATCH(2,{1;2;3})')).toBe('2');
    expect(value('XMATCH(5,5)')).toBe('1');
    // A key of another type does not match, and an error key is skipped.
    expect(value('XMATCH(1,{"1",TRUE,1})')).toBe('3');
    expect(value('XMATCH(3,A1:A3)', { ...column([{ error: '#REF!' }, 'x', 3]) })).toBe('3');
  });

  test('nearest smaller and nearest larger, with no order required', () => {
    expect(value('XMATCH(25,A1:A6,-1)', GRID)).toBe('3');
    expect(value('XMATCH(25,A1:A6,1)', GRID)).toBe('2');
    expect(value('XMATCH(25,A1:A6,1,-1)', GRID)).toBe('4');
    expect(value('XMATCH(30,A1:A6,-1,-1)', GRID)).toBe('4');
    expect(value('XMATCH(5,A1:A6,-1)', GRID)).toBe('#N/A');
    expect(value('XMATCH(60,A1:A6,1)', GRID)).toBe('#N/A');
    expect(value('XMATCH(60,A1:A6,-1)', GRID)).toBe('6');
    expect(value('XMATCH("b",{"c","a","B"},-1)')).toBe('3');
    expect(value('XMATCH("bb",{"c","a","b"},1)')).toBe('1');
  });

  test('patterns through the criteria matcher', () => {
    expect(value('XMATCH("ap*",K1:K4,2)', GRID)).toBe('1');
    expect(value('XMATCH("ap*",K1:K4,2,-1)', GRID)).toBe('4');
    expect(value('XMATCH("?pricot",K1:K4,2)', GRID)).toBe('2');
    expect(value('XMATCH("*e",K1:K4,2)', GRID)).toBe('1');
    expect(value('XMATCH("x*",K1:K4,2)', GRID)).toBe('#N/A');
    expect(value('XMATCH("a~*",{"ab","a*"},2)')).toBe('2');
    // A pattern matches text keys only.
    expect(value('XMATCH("*",{1,TRUE,"t"},2)')).toBe('3');
  });

  test('unsupported forms are refused with the name', () => {
    for (const text of [
      'XMATCH(1,A1:C6)',
      'XMATCH(30,A1:A6,3)',
      'XMATCH(30,A1:A6,0.5)',
      'XMATCH(30,A1:A6,"0")',
      'XMATCH(30,A1:A6,TRUE)',
      'XMATCH(30,A1:A6,0,3)',
      'XMATCH(30,A1:A6,0,-3)',
      'XMATCH(30,,0,1)',
      // An empty lookup value.
      'XMATCH(Z20,A1:A6)',
      // Nearest modes need one type of key and a number or text lookup value.
      'XMATCH(25,{10,"x"},-1)',
      'XMATCH(TRUE,{FALSE,TRUE},1)',
      'XMATCH("a~b",K1:K4,2)',
      'XMATCH(1,K1:K4,2)',
    ])
      expect([text, value(text, GRID)]).toEqual([text, NOT]);
  });

  test('errors and inputs stop the call', () => {
    expect(value('XMATCH(1/0,A1:A6)', GRID)).toBe('#DIV/0!');
    expect(value('XMATCH(30,A1:A6,Z1)', { ...GRID, Z1: { error: '#REF!' } })).toBe('#REF!');
    // The leftmost error first.
    expect(value('XMATCH(1/0,A1:A6,Z1)', { ...GRID, Z1: { error: '#REF!' } })).toBe('#DIV/0!');
    expect(value('XMATCH("é",K1:K4)', GRID)).toBe('text-locale');
    expect(value('XMATCH("a",{"é","a"})')).toBe('text-locale');
    expect(value('XMATCH("b",{"a","é"},1)')).toBe('text-locale');
    expect(value('XMATCH(3,A1:A3)', column([1, 'unknown', 3]))).toBe('unknown-input A2');
  });
});

describe('XMATCH work', () => {
  test('a reference reads its existing cells only, and a forward match stops early', () => {
    const cells = column([1, 2, 3, 4, 5]);
    const forward = evalExt('XMATCH(2,A:A)', cells);
    expect(forward.value).toBe('2');
    // A forward match reports only the part of the line that it read.
    expect(forward.reads).toEqual(['A1:A2']);
    const reverse = evalExt('XMATCH(2,A:A,0,-1)', cells);
    expect(reverse.value).toBe('2');
    expect(reverse.reads).toEqual(['A1:A1048576']);
    expect(reverse.calls.positions).toBe(5);
    expect(forward.steps).toBeLessThan(reverse.steps);
  });

  test('each text code unit counts before the comparison, up to the cap', () => {
    const cells = column(['a'.repeat(3000), 'b'.repeat(3000)]);
    expect(evalExt('XMATCH("b",A1:A2,-1)', cells).value).toBe('1');
    expect(evalExt('XMATCH("b",A1:A2,-1)', cells, { maxRunSteps: 3000 }).value).toBe('limit');
    const pattern = column(['x'.repeat(4000) + 'y']);
    expect(evalExt('XMATCH("*y",A1:A1,2)', pattern).value).toBe('1');
    expect(evalExt('XMATCH("*y",A1:A1,2)', pattern, { maxRunSteps: 2000 }).value).toBe('limit');
  });
});

test('ascending search reads at most 21 keys in a full column', () => {
  // Only the keys on the search path are present. No empty interval needs a scan.
  const cells: Record<string, number> = {};
  let start = 1;
  for (let i = 0; i < 21; i++) {
    const mid = Math.floor((start + 1048576) / 2);
    cells['A' + mid] = mid;
    start = mid + 1;
  }
  const formula = 'XMATCH(1048576,A1:A1048576,,2)';
  const hit = evalExt(formula, cells);
  expect(hit.value).toBe('1048576');
  expect(hit.reads.length).toBe(21);
  expect(hit.reads[0]).toBe('A524288');
  expect(hit.reads.at(-1)).toBe('A1048576');
  expect(evalExt(formula, cells, { maxRunSteps: 18 }).value).toBe('limit');
});

test('binary modes decline patterns, empty probes, mixed keys and observed order reversals', () => {
  for (const text of [
    'XMATCH("a*",{"a","b"},2,2)',
    'XMATCH(2,A1:A5,0,2)',
    'XMATCH(2,{1,"two",3},0,2)',
    'XMATCH(5,{0,3,2,6},0,2)',
    'XMATCH(0,{5,2,3,1},0,-2)',
  ])
    expect([text, value(text)]).toEqual([text, NOT]);
});
