/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// XLOOKUP modes through the lookup family alone. The connected writer tests cover persistence.
import { describe, expect, test } from 'bun:test';
import { evalAt } from '../../../__tests__/function-eval';
import { column, evalExt, GRID, value } from './extended-eval';

const NOT = 'function-not-calculated XLOOKUP';

describe('XLOOKUP modes', () => {
  test('exact, forward and reverse, down a column and across a row', () => {
    expect(value('XLOOKUP(30,A1:A6,B1:B6)', GRID)).toBe('"b"');
    expect(value('XLOOKUP(30,A1:A6,B1:B6,"none",0,-1)', GRID)).toBe('"d"');
    expect(value('XLOOKUP(40,A8:F8,A9:F9)', GRID)).toBe('"y"');
    expect(value('_xlfn.XLOOKUP("APRICOT",K1:K4,C1:C4)', GRID)).toBe('2');
    expect(value('XLOOKUP(2,{1,2,3},{"x","y","z"})')).toBe('"y"');
    expect(value('XLOOKUP(5,5,7)')).toBe('7');
  });

  test('nearest and pattern modes', () => {
    expect(value('XLOOKUP(25,A1:A6,B1:B6,"none",-1)', GRID)).toBe('"c"');
    expect(value('XLOOKUP(25,A1:A6,B1:B6,"none",1)', GRID)).toBe('"b"');
    expect(value('XLOOKUP(25,A1:A6,B1:B6,"none",1,-1)', GRID)).toBe('"d"');
    expect(value('XLOOKUP("ap*",K1:K4,C1:C4,"none",2)', GRID)).toBe('1');
    expect(value('XLOOKUP("ap*",K1:K4,C1:C4,"none",2,-1)', GRID)).toBe('4');
  });

  test('no match gives #N/A, or the value for no match, evaluated only then', () => {
    expect(value('XLOOKUP(99,A1:A6,B1:B6)', GRID)).toBe('#N/A');
    expect(value('XLOOKUP(99,A1:A6,B1:B6,"none")', GRID)).toBe('"none"');
    expect(value('XLOOKUP(99,A1:A6,B1:B6,C6)', GRID)).toBe('6');
    expect(value('XLOOKUP(30,A1:A6,B1:B6,1/0)', GRID)).toBe('"b"');
    expect(value('XLOOKUP(99,A1:A6,B1:B6,1/0)', GRID)).toBe('#DIV/0!');
    const found = evalExt('XLOOKUP(30,A1:A6,B1:B6,Z9)', GRID);
    expect(found.reads).not.toContain('Z9');
    expect(evalExt('XLOOKUP(99,A1:A6,B1:B6,Z9)', GRID).reads).toContain('Z9');
  });

  test('the result is the aligned part of the return table', () => {
    // A row of a reference, read by the parameter kind of the formula around it.
    expect(value('SUM(XLOOKUP(30,A1:A6,B1:C6))', GRID)).toBe('2');
    expect(value('SUM(XLOOKUP(20,A8:F8,A8:F9))', GRID)).toBe('20');
    // A row of an array: its items, or the first item where one value is expected.
    expect(value('SUM(XLOOKUP(2,{1;2;3},{1,2;3,4;5,6}))')).toBe('7');
    expect(value('XLOOKUP(2,{1;2;3},{"a","b";"c","d";"e","f"})')).toBe('"c"');
    // An empty result cell is 0.
    expect(value('XLOOKUP(50,A1:A6,D1:D6)', GRID)).toBe('0');
  });

  test('unsupported forms are refused with the name', () => {
    for (const text of [
      'XLOOKUP(30,A1:A6,B1:B5)',
      'XLOOKUP(30,A1:A6,A8:F8)',
      'XLOOKUP(30,A1:B6,C1:C6)',
      'XLOOKUP(5,5,B1:B2)',
      'XLOOKUP(30,A1:A6,B1:B6,"none",3)',
      'XLOOKUP(30,A1:A6,B1:B6,"none",0,3)',
      'XLOOKUP(30,A1:A6,B1:B6,,-1,-3)',
      'XLOOKUP(Z20,A1:A6,B1:B6)',
      'XLOOKUP("a~b",K1:K4,C1:C4,"none",2)',
    ])
      expect([text, value(text, GRID)]).toEqual([text, NOT]);
  });

  test('errors and inputs stop the call, and an unsupported argument comes first', () => {
    const cells = { ...GRID, Z1: { error: '#REF!' } as const, Z2: 'unknown' as const };
    expect(value('XLOOKUP(Z1,A1:A6,B1:B6)', cells)).toBe('#REF!');
    expect(value('XLOOKUP(30,A1:A6,B1:B6,"none",Z1)', cells)).toBe('#REF!');
    expect(value('XLOOKUP(Z1,A1:A6,B1:B6,"none",Z2)', cells)).toBe('unknown-input Z2');
    expect(value('XLOOKUP("é",K1:K4,C1:C4)', GRID)).toBe('text-locale');
  });

  test('work: sparse reads, a lazy fallback and the step cap', () => {
    const cells = { ...column([1, 2, 3]), ...column(['a', 'b', 'c'], 'B') };
    const r = evalExt('XLOOKUP(2,A:A,B:B)', cells);
    expect(r.value).toBe('"b"');
    expect(r.reads).toEqual(['A1:A2', 'B2']);
    const long = column(['a'.repeat(3000), 'b'.repeat(3000)]);
    expect(evalExt('XLOOKUP("b",A1:A2,A1:A2,"none",1)', long).value).toBe(`"${'b'.repeat(3000)}"`);
    expect(evalExt('XLOOKUP("b",A1:A2,A1:A2,"none",1)', long, { maxRunSteps: 3000 }).value).toBe(
      'limit'
    );
  });
});

describe('controls', () => {
  test('the base table alone declines both extension names', () => {
    expect(evalAt('XLOOKUP(1,A1:A2,B1:B2)', { ...GRID }).value).toBe(NOT);
    expect(evalAt('_xlfn.XMATCH(1,A1:A2)', { ...GRID }).value).toBe(
      'function-not-calculated XMATCH'
    );
  });
});
