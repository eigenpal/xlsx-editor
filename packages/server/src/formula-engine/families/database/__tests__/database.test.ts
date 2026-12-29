/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The database family against the examples of its subclauses (ECMA-376 Part 1, 18.17.7.77 to
// 18.17.7.103) and on a small grid. Each expected value comes from the subclause example or from
// counting the stated cells by hand. Where no subclause and no committed evidence gives a result,
// the call refuses, and the test names the gap. A non-integer expectation is the exact decimal result rounded once to a
// double; the engine computes in doubles, with a mean and a sum of squares over at most six
// small values, so the test allows four units of the last place.
import { describe, expect, test } from 'bun:test';
import type { MemoryCell } from '../../../__tests__/memory-source';
import { db, evalDb, numberOf } from './database-eval';

/** Whether `text` gives `expected` within four units of the last place. */
function near(text: string, cells: Record<string, MemoryCell>, expected: number) {
  const value = numberOf(evalDb(text, cells));
  expect(Math.abs(value - expected)).toBeLessThanOrEqual(4 * Number.EPSILON * Math.abs(expected));
}

/** The example of 18.17.7.77: criteria in A1:F3 and the database in A4:E10. */
const ORCHARD: Record<string, MemoryCell> = {
  A1: 'Tree',
  B1: 'Height',
  C1: 'Age',
  D1: 'Yield',
  E1: 'Profit',
  F1: 'Height',
  A2: '=Apple',
  B2: '>10',
  F2: '<16',
  A3: '=Pear',
  A4: 'Tree',
  B4: 'Height',
  C4: 'Age',
  D4: 'Yield',
  E4: 'Profit',
  A5: 'Apple',
  B5: 18,
  C5: 20,
  D5: 14,
  E5: 105,
  A6: 'Pear',
  B6: 12,
  C6: 12,
  D6: 10,
  E6: 96,
  A7: 'Cherry',
  B7: 13,
  C7: 14,
  D7: 9,
  E7: 105,
  A8: 'Apple',
  B8: 14,
  C8: 15,
  D8: 10,
  E8: 75,
  A9: 'Pear',
  B9: 9,
  C9: 8,
  D9: 8,
  E9: 76.8,
  A10: 'Apple',
  B10: 8,
  C10: 9,
  D10: 6,
  E10: 45,
};

describe('the subclause examples', () => {
  test('DAVERAGE uses separate criteria and refuses overlap (18.17.7.77)', () => {
    expect(db('DAVERAGE(A4:E10,"Yield",A1:B2)', ORCHARD)).toBe('12');
    // The example conflicts with the explicit requirement for disjoint ranges.
    expect(db('DAVERAGE(A4:E10,3,A4:E10)', ORCHARD)).toBe(open('DAVERAGE', 'criteria-overlap'));
  });

  test('DCOUNT and DCOUNTA (18.17.7.81, 18.17.7.82): a label twice in the criteria', () => {
    expect(db('DCOUNT(A4:E10,"Age",A1:F2)', ORCHARD)).toBe('1');
    expect(db('DCOUNTA(A4:E10,"Profit",A1:F2)', ORCHARD)).toBe('1');
  });

  test('DGET (18.17.7.90)', () => {
    expect(db('DGET(A4:E7,"Yield",A1:A2)', ORCHARD)).toBe('14');
  });

  test('DMAX, DMIN, DPRODUCT, and DSUM (18.17.7.92, 18.17.7.93, 18.17.7.97, 18.17.7.100)', () => {
    // Apple and pear profits: 105, 96, 75, 76.8, and 45.
    expect(db('DMAX(A4:E10,"Profit",A1:A3)', ORCHARD)).toBe('105');
    expect(db('DMIN(A4:E10,"Profit",A1:B2)', ORCHARD)).toBe('75');
    expect(db('DPRODUCT(A4:E10,"Yield",A1:B2)', ORCHARD)).toBe('140');
    expect(db('DSUM(A4:E10,"Profit",A1:A2)', ORCHARD)).toBe('225');
    expect(db('DSUM(A4:E10,"Profit",A1:F2)', ORCHARD)).toBe('75');
  });

  test('DVAR, DVARP, DSTDEV, and DSTDEVP (18.17.7.102, 18.17.7.103, 18.17.7.98, 18.17.7.99)', () => {
    // Apple and pear yields: 14, 10, 10, 8, and 6; mean 9.6, sum of squares 35.2.
    near('DVAR(A4:E10,"Yield",A1:A3)', ORCHARD, 8.8);
    near('DVARP(A4:E10,"Yield",A1:A3)', ORCHARD, 7.04);
    // The examples print 2.97 and 2.65: the roots of 8.8 and 7.04.
    near('DSTDEV(A4:E10,"Yield",A1:A3)', ORCHARD, 2.9664793948382653);
    near('DSTDEVP(A4:E10,"Yield",A1:A3)', ORCHARD, 2.6532998322843198);
  });
});

/** A database in A1:D6, with its criteria and probe cells. */
const GRID: Record<string, MemoryCell> = {
  A1: 'Tree',
  B1: 'Height',
  C1: 'Age',
  D1: 'Yield',
  A2: 'Apple',
  B2: 18,
  C2: 20,
  D2: 14,
  A3: 'Pear',
  B3: 12,
  C3: 12,
  D3: 10,
  A4: 'Cherry',
  B4: 13,
  C4: 14,
  D4: 9,
  A5: 'Apple',
  B5: 10,
  C5: 15,
  D5: 10,
  A6: 'Pear',
  B6: 9,
  C6: 8,
  D6: 8,
  R1: 'Tree',
  R2: 'Apple',
  R3: 'Pear',
  S1: 'Height',
  S2: '>13',
  // T2 has no cell: the row selects every record.
  T1: 'Tree',
  U1: 'Tree',
  U2: 'P*',
  V1: 'Tree',
  V2: 'Plum',
  Y1: 1,
  Y2: 2,
  Y3: 3,
  // Z1 has no cell.
  Z2: true,
  Z3: '2',
  Z4: 'x',
  Z5: { error: '#N/A' },
};

/** The fields and criteria of each case, after the database argument A1:D6. */
const CASES = [
  '"Yield",R1:R2',
  'Z2,R1:R2',
  'Z5,R1:R2',
  '4,R1:R2',
  '"yield",R1:R2',
  '"Yield",R1:S2',
  '"Yield",R1:R3',
  '"Yield",T1:T2',
  '"Yield",U1:U2',
  '"Yield",V1:V2',
  '"Tree",R1:R2',
] as const;

/** A field that names no single column, and the gap of the refusal. */
const OPEN_FIELDS = [
  ['Z1', 'field-shape'],
  ['Z3', 'field-label'],
  ['Z4', 'field-label'],
  ['Y1:Y3', 'field-shape'],
  ['"Nope"', 'field-label'],
  ['5', 'field-number'],
  ['0', 'field-number'],
] as const;

const open = (name: string, gap: string) => `function-not-calculated ${name} (${name} ${gap})`;
/** No subclause gives the result of too few numbers. */
const FEW = 'too few numbers';

/**
 * The result of each case in `CASES` order, as text, or a number for a non-integer. TRUE as a
 * field is column 1, which holds text only. DGET uses 18.17.7.90 for no match and several.
 */
const RESULTS: Record<string, readonly (string | number)[]> = {
  DAVERAGE: ['12', FEW, '#N/A', '12', '12', '14', '10.5', '10.2', '9', FEW, FEW],
  DCOUNT: ['2', '0', '#N/A', '2', '2', '1', '4', '5', '2', '0', '0'],
  DCOUNTA: ['2', '2', '#N/A', '2', '2', '1', '4', '5', '2', '0', '2'],
  DMAX: ['14', FEW, '#N/A', '14', '14', '14', '14', '14', '10', FEW, FEW],
  DMIN: ['10', FEW, '#N/A', '10', '10', '14', '8', '8', '8', FEW, FEW],
  DPRODUCT: ['140', FEW, '#N/A', '140', '140', '14', '11200', '100800', '80', FEW, FEW],
  DSUM: ['24', '0', '#N/A', '24', '24', '14', '42', '51', '18', '0', '0'],
  DVAR: ['8', FEW, '#N/A', '8', '8', FEW, 19 / 3, 5.2, '2', FEW, FEW],
  DVARP: ['4', FEW, '#N/A', '4', '4', '0', '4.75', 4.16, '1', FEW, FEW],
  DSTDEV: [
    2.8284271247461903,
    FEW,
    '#N/A',
    2.8284271247461903,
    2.8284271247461903,
    FEW,
    2.516611478423583,
    2.280350850198276,
    1.4142135623730951,
    FEW,
    FEW,
  ],
  DSTDEVP: ['2', FEW, '#N/A', '2', '2', '0', 2.179449471770337, 2.039607805437114, '1', FEW, FEW],
  DGET: [
    '#NUM!',
    '#NUM!',
    '#N/A',
    '#NUM!',
    '#NUM!',
    '14',
    '#NUM!',
    '#NUM!',
    '#NUM!',
    '#VALUE!',
    '#NUM!',
  ],
};

describe('the database grid', () => {
  for (const [name, expected] of Object.entries(RESULTS)) {
    test(name, () => {
      expect(expected).toHaveLength(CASES.length);
      CASES.forEach((args, i) => {
        const text = `${name}(A1:D6,${args})`;
        const want = expected[i]!;
        if (typeof want === 'number') near(text, GRID, want);
        else
          expect([text, db(text, GRID)]).toEqual([
            text,
            want === FEW ? open(name, 'empty-sample') : want,
          ]);
      });
    });

    test(`${name} refuses a field that names no single column`, () => {
      for (const [field, gap] of OPEN_FIELDS)
        expect([field, db(`${name}(A1:D6,${field},R1:R2)`, GRID)]).toEqual([
          field,
          open(name, gap),
        ]);
      // 18.17.7.77: the field is a required argument.
      expect(db(`${name}(A1:D6,,R1:R2)`, GRID)).toBe(`function-not-calculated ${name}`);
    });
  }
});
