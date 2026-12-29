/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// AGGREGATE of the explicit profile (`aggregate.ts`). Each expected value is a literal, counted by
// hand from the grid of `aggregate-eval.ts` and the subclause of the function that the call names.
// The row and total facts come from a test profile with fixed answers that records its calls.
import { describe, expect, test } from 'bun:test';
import { AGGREGATE_FUNCTIONS, entries, type AggregateProfile } from '../index';
import { profileOf, run, value } from './aggregate-eval';

const NOT = 'function-not-calculated AGGREGATE';
const ROW4 = { hidden: { S: [4] } };

describe('AGGREGATE without a profile', () => {
  test('is not calculated, and reads no argument after the function number', () => {
    for (const text of ['AGGREGATE(9,4,A1:A5)', 'AGGREGATE(14,6,{1,2},1)'])
      expect(run(text).value).toBe(NOT);
    const withProfile = profileOf();
    // A refused function number stops the call at the same point.
    expect(run('AGGREGATE(9,4,A1:A5)').steps).toBe(
      run('AGGREGATE(0,4,A1:A5)', { profile: withProfile.profile }).steps
    );
    expect(withProfile.calls.rows).toEqual([]);
  });
});

describe('the reference form', () => {
  test('gives SUM, PRODUCT, COUNT, COUNTA, MAX, MIN and MEDIAN by their subclauses', () => {
    expect(value('AGGREGATE(9,4,A1:A5)')).toBe('25');
    expect(value('AGGREGATE(6,4,A1:A5)')).toBe('945');
    expect(value('AGGREGATE(2,4,A1:A5)')).toBe('5');
    expect(value('AGGREGATE(3,4,B1:B5)')).toBe('5');
    expect(value('AGGREGATE(4,4,A1:A5)')).toBe('9');
    expect(value('AGGREGATE(5,4,A1:A5)')).toBe('1');
    expect(value('AGGREGATE(12,4,A1:A5)')).toBe('5');
    expect(value('AGGREGATE(12,4,A1:A4)')).toBe('4');
    // Several references, in order.
    expect(value('AGGREGATE(9,4,A1:A2,A4:A5,T!A1:A3)')).toBe('80');
  });

  test('counts only numbers inside a reference; no number gives 0 or a refusal', () => {
    expect(value('AGGREGATE(9,4,B1:B5)')).toBe('0');
    expect(value('AGGREGATE(2,4,B1:B5)')).toBe('0');
    expect(value('AGGREGATE(4,4,B1:B5)')).toBe('0');
    expect(value('AGGREGATE(5,4,B1:B5)')).toBe('0');
    expect(value('AGGREGATE(6,4,B1:B5)')).toBe(NOT);
    expect(value('AGGREGATE(12,4,B1:B5)')).toBe(NOT);
  });

  test('leaves out the cells of a hidden row only for options 1, 3, 5 and 7', () => {
    for (const [option, sum] of [
      [0, '25'],
      [1, '18'],
      [2, '25'],
      [3, '18'],
      [4, '25'],
      [5, '18'],
      [6, '25'],
      [7, '18'],
    ] as const)
      expect([option, value(`AGGREGATE(9,${option},A1:A5)`, ROW4)]).toEqual([option, sum]);
    expect(value('AGGREGATE(4,5,A1:A5)', { hidden: { S: [5] } })).toBe('7');
    expect(value('AGGREGATE(2,1,A1:A5)', { hidden: { S: [1, 2] } })).toBe('3');
  });

  test('leaves out a filtered row with a hidden-row option, else as the profile decides', () => {
    const facts = { hidden: { S: [4] }, filtered: { S: [2] } };
    expect(value('AGGREGATE(9,5,A1:A5)', facts)).toBe('15');
    // No choice: a filtered cell with an option that keeps hidden rows is not calculated.
    expect(value('AGGREGATE(9,4,A1:A5)', facts)).toBe(NOT);
    expect(value('AGGREGATE(9,4,A1:A5)', { ...facts, filteredRows: 'excluded' })).toBe('22');
    expect(value('AGGREGATE(9,4,A1:A5)', { ...facts, filteredRows: 'counted' })).toBe('25');
    // A range with no filtered cell needs no choice.
    expect(value('AGGREGATE(9,4,A3:A5)', facts)).toBe('21');
  });

  test('leaves out nested totals for options 0 to 3 only', () => {
    for (const kind of ['subtotal', 'aggregate'] as const) {
      const totals = { totals: { 'S!A3': kind } };
      expect(value('AGGREGATE(9,0,A1:A5)', totals)).toBe('20');
      expect(value('AGGREGATE(9,3,A1:A5)', totals)).toBe('20');
      expect(value('AGGREGATE(9,4,A1:A5)', totals)).toBe('25');
      expect(value('AGGREGATE(9,7,A1:A5)', totals)).toBe('25');
      expect(value('AGGREGATE(9,1,A1:A5)', { ...totals, ...ROW4 })).toBe('13');
    }
  });

  test('stops at the first error, unless the option leaves errors out; COUNT and COUNTA differ', () => {
    expect(value('AGGREGATE(9,4,C1:C4)')).toBe('#N/A');
    expect(value('AGGREGATE(9,6,C1:C4)')).toBe('3');
    expect(value('AGGREGATE(9,2,C1:C4)')).toBe('3');
    expect(value('AGGREGATE(4,4,C1:C4)')).toBe('#N/A');
    expect(value('AGGREGATE(4,7,C1:C4)')).toBe('2');
    expect(value('AGGREGATE(6,6,C1:C4)')).toBe('2');
    expect(value('AGGREGATE(12,6,C1:C4)')).toBe('1.5');
    // COUNT skips errors (18.17.7.52); COUNTA counts each value that is not empty (18.17.7.53).
    expect(value('AGGREGATE(2,4,C1:C4)')).toBe('2');
    expect(value('AGGREGATE(3,4,C1:C4)')).toBe('4');
    expect(value('AGGREGATE(3,6,C1:C4)')).toBe('2');
    // A hidden error is left out by the row; the next error stops the call.
    expect(value('AGGREGATE(9,5,C1:C4)', { hidden: { S: [2] } })).toBe('#DIV/0!');
  });

  test('reads the facts of the sheet of each reference', () => {
    const { profile, calls } = profileOf({ hidden: { T: [2], S: [1] } });
    expect(run('AGGREGATE(9,5,T!A1:A3)', { profile }).value).toBe('40');
    expect(calls.rows).toEqual(['T!1', 'T!2', 'T!3']);
    expect(calls.totals).toEqual([]);
  });
});

describe('the array form', () => {
  test('gives LARGE, SMALL, PERCENTILE and QUARTILE by their subclauses', () => {
    expect(value('AGGREGATE(14,4,A1:A5,2)')).toBe('7');
    expect(value('AGGREGATE(15,4,A1:A5,2)')).toBe('3');
    expect(value('AGGREGATE(14,4,A1:A5,1.5)')).toBe('7');
    expect(value('AGGREGATE(16,4,A1:A5,0.25)')).toBe('3');
    expect(value('AGGREGATE(16,4,A1:A5,0.375)')).toBe('4');
    expect(value('AGGREGATE(17,4,A1:A5,1)')).toBe('3');
    expect(value('AGGREGATE(17,4,A1:A5,3.9)')).toBe('7');
    expect(value('AGGREGATE(17,4,A1:A5,4)')).toBe('9');
    expect(value('AGGREGATE(14,5,A1:A5,2)', ROW4)).toBe('5');
  });

  test('checks k as its function does', () => {
    expect(value('AGGREGATE(14,4,A1:A5,0)')).toBe('#NUM!');
    expect(value('AGGREGATE(14,4,A1:A5,6)')).toBe('#NUM!');
    expect(value('AGGREGATE(16,4,A1:A5,1.5)')).toBe('#NUM!');
    expect(value('AGGREGATE(16,4,A1:A5,-0.1)')).toBe('#NUM!');
    expect(value('AGGREGATE(17,4,A1:A5,5)')).toBe('#NUM!');
    // k in a cell: a number or a logical value; an empty cell or text is #VALUE!.
    expect(value('AGGREGATE(14,4,A1:A5,Z6)')).toBe('7');
    expect(value('AGGREGATE(14,4,A1:A5,Z2)')).toBe('9');
    expect(value('AGGREGATE(14,4,A1:A5,Z1)')).toBe('#VALUE!');
    expect(value('AGGREGATE(14,4,A1:A5,Z4)')).toBe('#VALUE!');
    expect(value('AGGREGATE(14,4,A1:A5,Z5)')).toBe('#N/A');
    // k written in the list converts by design D3.
    expect(value('AGGREGATE(14,4,A1:A5,"2")')).toBe('7');
    // k of several values would give several results: not calculated.
    expect(value('AGGREGATE(14,4,A1:A5,Y1:Y3)')).toBe('outside-subset array-operation');
  });

  test('reads an array without row facts, with the error option', () => {
    const throwing: AggregateProfile = {
      rowState: () => {
        throw new Error('no row facts for an array');
      },
      totalCall: () => {
        throw new Error('no total facts for an array');
      },
    };
    expect(run('AGGREGATE(14,6,{1,#N/A,3},1)', { profile: throwing }).value).toBe('3');
    expect(run('AGGREGATE(14,4,{1,#N/A,3},1)', { profile: throwing }).value).toBe('#N/A');
    expect(run('AGGREGATE(15,4,{4,"x",TRUE,2},1)', { profile: throwing }).value).toBe('2');
    expect(value('AGGREGATE(14,4,B1:B5,1)')).toBe(NOT);
  });
});

describe('modes and arguments outside the profile', () => {
  test('refuses each function number without evidence, and each unknown option', () => {
    for (const fn of ['0', '20', '-1', '9.5'])
      expect([fn, value(`AGGREGATE(${fn},4,A1:A5)`)]).toEqual([fn, NOT]);
    for (const option of ['8', '-1', '2.5'])
      expect([option, value(`AGGREGATE(9,${option},A1:A5)`)]).toEqual([option, NOT]);
    expect([...AGGREGATE_FUNCTIONS.keys()]).toEqual(Array.from({ length: 19 }, (_, j) => j + 1));
  });

  test('refuses another form of arguments', () => {
    for (const text of [
      'AGGREGATE(14,4,A1:A5)',
      'AGGREGATE(14,4,A1:A5,1,2)',
      'AGGREGATE(9,4,A1:A5,2)',
      'AGGREGATE(9,4,{1,2})',
      'AGGREGATE(14,4,5,1)',
      'AGGREGATE(9,4)',
      'AGGREGATE(,4,A1:A5)',
      'AGGREGATE(9,,A1:A5)',
    ])
      expect([text, value(text)]).toEqual([text, NOT]);
  });

  test('reads the function number and the option as one value each', () => {
    expect(value('AGGREGATE(Z5,4,A1:A5)')).toBe('#N/A');
    expect(value('AGGREGATE(9,Z5,A1:A5)')).toBe('#N/A');
    expect(value('AGGREGATE(Z4,4,A1:A5)')).toBe('#VALUE!');
    // The text "2" selects COUNT. TRUE selects AVERAGE.
    expect(value('AGGREGATE(Z3,4,A1:A5)')).toBe('5');
    expect(value('AGGREGATE(Z2,4,A1:A5)')).toBe('5');
  });

  test('refuses a fact that the profile cannot give, and checks the profile', () => {
    const bad = (rowState: AggregateProfile['rowState']) =>
      run('AGGREGATE(9,4,A1:A5)', { profile: { rowState, totalCall: () => 'none' } }).value;
    expect(bad(() => undefined)).toBe(NOT);
    expect(bad(() => 'folded' as never)).toBe(NOT);
    expect(
      bad(() => {
        throw new Error('no facts');
      })
    ).toBe(NOT);
    const noTotals: AggregateProfile = { rowState: () => 'visible', totalCall: () => undefined };
    expect(run('AGGREGATE(9,0,A1:A5)', { profile: noTotals }).value).toBe(NOT);
    // An option that keeps nested totals never asks for them.
    expect(run('AGGREGATE(9,4,A1:A5)', { profile: noTotals }).value).toBe('25');
    expect(() => entries({ profile: { rowState: 1 } as never })).toThrow(TypeError);
    expect(() =>
      entries({
        profile: { rowState: () => 'visible', totalCall: () => 'none', filteredRows: 'x' as never },
      })
    ).toThrow(TypeError);
  });
});

describe('work and size', () => {
  test('calls each callback once for each existing cell, never for the size of the area', () => {
    const small = profileOf();
    const large = profileOf();
    const a = run('AGGREGATE(9,0,A1:A5)', { profile: small.profile });
    const b = run('AGGREGATE(9,0,A1:A1048576)', { profile: large.profile });
    expect(b.value).toBe('25');
    expect(b.steps).toBe(a.steps);
    expect(large.calls.rows).toHaveLength(5);
    expect(large.calls.totals).toHaveLength(5);
    // Option 4 keeps nested totals: no total call is asked for.
    const keep = profileOf();
    run('AGGREGATE(9,4,A1:A5)', { profile: keep.profile });
    expect(keep.calls.totals).toEqual([]);
  });

  test('counts each kept number and the comparisons of the sort', () => {
    const { profile } = profileOf();
    const sum = run('AGGREGATE(9,4,A1:A5)', { profile }).steps;
    const large = run('AGGREGATE(14,4,A1:A5,1)', { profile }).steps;
    // One node for k, five kept numbers, and 5 * ceil(log2 5) = 15 comparisons.
    expect(large - sum).toBe(1 + 5 + 15);
    const at = run('AGGREGATE(14,4,A1:A5,1)', { profile, limits: { maxRunSteps: large } });
    expect(at.value).toBe('9');
    expect(
      run('AGGREGATE(14,4,A1:A5,1)', { profile, limits: { maxRunSteps: large - 1 } }).value
    ).toBe('limit');
  });

  test('stops at the first stop, and reads no later argument', () => {
    const { profile, calls } = profileOf();
    expect(run('AGGREGATE(9,4,C1:C4,A1:A5)', { profile }).value).toBe('#N/A');
    // C1 and C2 only: the call stops at C2, before C3, C4 and A1:A5.
    expect(calls.rows).toEqual(['S!1', 'S!2']);
  });
});
