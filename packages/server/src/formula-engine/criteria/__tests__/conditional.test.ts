/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The conditional group against the examples of its subclauses (ECMA-376 Part 1, 18.17.7.20,
// 18.17.7.55, 18.17.7.56, 18.17.7.307, 18.17.7.308), and each function on one shared grid. Each
// expected value comes from the subclause example, or from counting the stated cells by hand where
// the subclause decides the match. Where it does not, the call refuses, and the test names the gap.
import { describe, expect, test } from 'bun:test';
import type { MemoryCell } from '../../__tests__/memory-source';
import { FUNCTIONS } from '../../functions';
import { valueOf } from './criteria-eval';

/** The shared grid: numbers, letters, a row, and probe cells. */
const GRID: Record<string, MemoryCell> = {
  A1: 1,
  A2: 3,
  A3: 5,
  A4: 7,
  A5: 9,
  B1: 'a',
  B2: 'b',
  B3: 'a',
  B4: 'b',
  B5: 'c',
  A8: 1,
  B8: 3,
  C8: 5,
  D8: 7,
  E8: 9,
  Y1: 1,
  Y2: 2,
  Y3: 3,
  // Z1 has no cell.
  Z2: true,
  Z3: '2',
  Z4: 'x',
  Z5: { error: '#N/A' },
};

const refused = (name: string, gap: string) => `function-not-calculated ${name} (${name} ${gap})`;
const grid = (text: string, wide = false) =>
  valueOf(text, GRID, wide ? { readsBeyondReference: true } : {});

describe('the subclause examples', () => {
  test('COUNTIF (18.17.7.55)', () => {
    const cells = {
      A1: 3,
      B1: 10,
      C1: 7,
      D1: 10,
      A2: 'apples',
      B2: 'oranges',
      C2: 'grapes',
      D2: 'melons',
    };
    expect(valueOf('COUNTIF(A1:D1,"=10")', cells)).toBe('2');
    // The example prints 30. Three of the four stated values, 10, 7, and 10, are above 5.
    expect(valueOf('COUNTIF(A1:D1,">5")', cells)).toBe('3');
    expect(valueOf('COUNTIF(A1:D1,"<>10")', cells)).toBe('2');
    expect(valueOf('COUNTIF(A2:D2,"*es")', cells)).toBe('3');
    expect(valueOf('COUNTIF(A2:D2,"??a*")', cells)).toBe('2');
    expect(valueOf('COUNTIF(A2:D2,"*l*")', cells)).toBe('2');
  });

  test('SUMIF (18.17.7.307)', () => {
    const cells = { A1: 3, B1: 10, C1: 7, D1: 10, A2: 'apples', B2: 'melons', C2: 10, D2: 15 };
    expect(valueOf('SUMIF(A1:D1,"=10")', cells)).toBe('20');
    expect(valueOf('SUMIF(A1:D1,">5")', cells)).toBe('27');
    expect(valueOf('SUMIF(A1:D1,"<>10")', cells)).toBe('10');
    expect(valueOf('SUMIF(A2:B2,"*es",C2:D2)', cells)).toBe('10');
  });

  // A1:D5 of the example of 18.17.7.56: Yes and No by person and quota.
  const QUOTAS: Record<string, MemoryCell> = {
    B2: 'Yes',
    C2: 'No',
    D2: 'No',
    B3: 'Yes',
    C3: 'Yes',
    D3: 'No',
    B4: 'Yes',
    C4: 'Yes',
    D4: 'Yes',
    B5: 'No',
    C5: 'Yes',
    D5: 'Yes',
  };

  test('COUNTIFS (18.17.7.56): pairs from the first argument, as the examples call it', () => {
    expect(valueOf('COUNTIFS(B2:D2,"=Yes")', QUOTAS)).toBe('1');
    expect(valueOf('COUNTIFS(B2:B5,"=Yes",C2:C5,"=Yes")', QUOTAS)).toBe('2');
    expect(valueOf('COUNTIFS(B5:D5,"=Yes",B3:D3,"=Yes")', QUOTAS)).toBe('1');
  });

  // A1:D5 of the example of 18.17.7.308: sales by person.
  const SALES: Record<string, MemoryCell> = {
    A2: 'Emilio',
    B2: 34,
    C2: 85,
    D2: 97,
    A3: 'Julie',
    B3: 353,
    C3: 23,
    D3: 18,
    A4: 'Hans',
    B4: 13,
    C4: 67,
    D4: 14,
    A5: 'Frederique',
    B5: 0,
    C5: 98,
    D5: 0,
  };

  test('SUMIFS (18.17.7.308): same shapes calculate, a resized target refuses', () => {
    expect(valueOf('SUMIFS(B2:B5,A2:A5,"=Julie",A2:A5,"=Hans")', SALES)).toBe('0');
    expect(valueOf('SUMIFS(B2:B5,A2:A5,"=Julie")', SALES)).toBe('353');
    // The text of the subclause resizes the target from its top-left cell. Its last example,
    // SUMIFS(B2:D5,A2:A5,"<>Emilio"), prints 768. The resized B2:B5 gives 366, and B2:D5 gives 586.
    // The case stays open.
    expect(valueOf('SUMIFS(B2:D5,A2:A5,"<>Emilio")', SALES)).toBe(
      'function-not-calculated SUMIFS (SUMIFS target-shape)'
    );
    expect(valueOf('SUMIFS(B2:B5,A2:A5,"<>Emilio")', SALES)).toBe('366');
    expect(valueOf('SUMIFS(B2:C5,A2:A5,"=Julie")', SALES)).toBe(
      'function-not-calculated SUMIFS (SUMIFS target-shape)'
    );
    expect(valueOf('SUMIFS(B2:B5,A3,"=Julie",A4,"=Hans")', SALES)).toBe(
      'function-not-calculated SUMIFS (SUMIFS target-shape)'
    );
  });

  test('AVERAGEIF (18.17.7.20)', () => {
    expect(valueOf('AVERAGEIF(A2:A4,">15")', { A2: 10, A3: 20, A4: 30 })).toBe('25');
  });
});

describe('each function on the shared grid', () => {
  test('COUNTIF', () => {
    expect(grid('COUNTIF(A1:A5,">3")')).toBe('3');
    expect(grid('COUNTIF(A1:A5,Z1)')).toBe('0');
    // A logical criterion can match the number 1: no subclause decides it.
    expect(grid('COUNTIF(A1:A5,Z2)')).toBe(refused('COUNTIF', 'mixed-types'));
    expect(grid('COUNTIF(A2:A5,Z2)')).toBe('0');
    expect(grid('COUNTIF(A1:A5,Z3)')).toBe('0');
    expect(grid('COUNTIF(A1:A5,Z4)')).toBe('0');
    expect(grid('COUNTIF(A1:A5,Z5)')).toBe(refused('COUNTIF', 'criterion-error'));
    // The implicit intersection of Y1:Y3 in row 2 is Y2, which holds 2.
    expect(grid('COUNTIF(A1:A5,Y1:Y3)')).toBe('0');
    expect(grid('COUNTIF(B1:B5,"a")')).toBe('2');
    expect(grid('COUNTIF(B1:B5,"?")')).toBe('5');
    expect(grid('COUNTIF(A1:A5,"3")')).toBe('1');
    // No subclause says whether "" matches the empty Z1. It matches no logical value or text.
    expect(grid('COUNTIF(Z1:Z4,"")')).toBe(refused('COUNTIF', 'empty-cell'));
    expect(grid('COUNTIF(Z2:Z4,"")')).toBe('0');
  });

  test('COUNTIFS', () => {
    expect(grid('COUNTIFS(A1:A5,">1")')).toBe('4');
    expect(grid('COUNTIFS(A1:A5,Z1)')).toBe('0');
    expect(grid('COUNTIFS(A1:A5,Z2)')).toBe(refused('COUNTIFS', 'mixed-types'));
    expect(grid('COUNTIFS(A1:A5,Z3)')).toBe('0');
    expect(grid('COUNTIFS(A1:A5,Z4)')).toBe('0');
    expect(grid('COUNTIFS(A1:A5,Z5)')).toBe(refused('COUNTIFS', 'criterion-error'));
    expect(grid('COUNTIFS(A1:A5,Y1:Y3)')).toBe('0');
    expect(grid('COUNTIFS(A1:A5,">1",B1:B5,"a")')).toBe('1');
    expect(grid('COUNTIFS(A1:A5,">1",B1:B4,"a")')).toBe(refused('COUNTIFS', 'range-shape'));
  });

  test('SUMIF', () => {
    expect(grid('SUMIF(A1:A5,">3")')).toBe('21');
    expect(grid('SUMIF(A1:A5,">3",)')).toBe('function-not-calculated SUMIF');
    expect(grid('SUMIF(B1:B5,"a",A1:A5)')).toBe('6');
    expect(grid('SUMIF(B1:B5,"A",A1:A5)')).toBe('6');
    expect(grid('SUMIF(B1:B5,"?",A1:A5)')).toBe('25');
    expect(grid('SUMIF(A1:A5,3)')).toBe('3');
    expect(grid('SUMIF(A1:A5,"<>3")')).toBe('22');
    expect(grid('SUMIF(B1:B5,"",A1:A5)')).toBe('0');
    expect(grid('SUMIF(A1:A5,"3")')).toBe('3');
    expect(grid('SUMIF(B1:B5,"~?",A1:A5)')).toBe('0');
    expect(grid('SUMIF(A1:A5,">=5")')).toBe('21');
    // TRUE matches the logical Z2, and not the empty Z1, the text "2", or the text "x".
    expect(grid('SUMIF(Z1:Z4,TRUE,Y1:Y4)')).toBe('2');
    expect(grid('SUMIF(A1:A5,Z5,A8:E8)')).toBe(refused('SUMIF', 'criterion-error'));
  });

  test('SUMIF resizes the target past the written reference only when the graph allows it', () => {
    const wide = [
      ['SUMIF(A1:A5,">3",A8:E8)', '0'],
      ['SUMIF(A1:A5,Z1,A8:E8)', '0'],
      ['SUMIF(A2:A5,Z2,A8:E8)', '0'],
      ['SUMIF(A1:A5,Z3,A8:E8)', '0'],
      ['SUMIF(A1:A5,Z4,A8:E8)', '0'],
      ['SUMIF(A1:A5,Y1:Y3,A8:E8)', '0'],
      ['SUMIF(B1:B5,"a",A1:A2)', '6'],
    ] as const;
    for (const [text, value] of wide) {
      expect(grid(text, true)).toBe(value);
      expect(grid(text)).toBe('function-not-calculated SUMIF (SUMIF resized-target)');
    }
  });

  test('SUMIFS', () => {
    expect(grid('SUMIFS(A1:A5,B1:B5,"a")')).toBe('6');
    expect(grid('SUMIFS(A1:A5,B1:B5,Z1)')).toBe('0');
    expect(grid('SUMIFS(A1:A5,B1:B5,Z2)')).toBe('0');
    expect(grid('SUMIFS(A1:A5,B1:B5,Z3)')).toBe('0');
    expect(grid('SUMIFS(A1:A5,B1:B5,Z4)')).toBe('0');
    expect(grid('SUMIFS(A1:A5,B1:B5,Z5)')).toBe(refused('SUMIFS', 'criterion-error'));
    expect(grid('SUMIFS(A1:A5,B1:B5,Y1:Y3)')).toBe('0');
    expect(grid('SUMIFS(A1:A5,B1:B5,"a",A1:A5,">1")')).toBe('5');
    expect(grid('SUMIFS(A1:A5,A1:A5,">3",A1:A5,"<9")')).toBe('12');
    expect(grid('SUMIFS(A1:A5,B1:B5,"*")')).toBe('25');
    expect(grid('SUMIFS(A1:A5,B1:B4,"a")')).toBe(
      'function-not-calculated SUMIFS (SUMIFS target-shape)'
    );
  });

  test('AVERAGEIF', () => {
    expect(grid('AVERAGEIF(A1:A5,">3",A1:A5)')).toBe('7');
    expect(grid('AVERAGEIF(A1:A5,">3")')).toBe('7');
    expect(grid('AVERAGEIF(A1:A5,">3",)')).toBe('function-not-calculated AVERAGEIF');
    expect(grid('AVERAGEIF(A1:A5,Z1,A1:A5)')).toBe('#DIV/0!');
    expect(grid('AVERAGEIF(A1:A5,Z2,A1:A5)')).toBe(refused('AVERAGEIF', 'mixed-types'));
    expect(grid('AVERAGEIF(A1:A5,Z3,A1:A5)')).toBe('#DIV/0!');
    expect(grid('AVERAGEIF(A1:A5,Z4,A1:A5)')).toBe('#DIV/0!');
    expect(grid('AVERAGEIF(A1:A5,Z5,A1:A5)')).toBe(refused('AVERAGEIF', 'criterion-error'));
    expect(grid('AVERAGEIF(A1:A5,Y1:Y3,A1:A5)')).toBe('#DIV/0!');
    expect(grid('AVERAGEIF(B1:B5,"a",A1:A5)')).toBe('3');
    expect(grid('AVERAGEIF(A1:A5,">100")')).toBe('#DIV/0!');
    expect(grid('AVERAGEIF(B1:B5,"A",A1:A5)')).toBe('3');
  });

  test('AVERAGEIFS', () => {
    expect(grid('AVERAGEIFS(A1:A5,A1:A5,">1")')).toBe('6');
    expect(grid('AVERAGEIFS(A1:A5,A1:A5,Z1)')).toBe('#DIV/0!');
    expect(grid('AVERAGEIFS(A1:A5,A1:A5,Z2)')).toBe(refused('AVERAGEIFS', 'mixed-types'));
    expect(grid('AVERAGEIFS(A1:A5,A1:A5,Z3)')).toBe('#DIV/0!');
    expect(grid('AVERAGEIFS(A1:A5,A1:A5,Z4)')).toBe('#DIV/0!');
    expect(grid('AVERAGEIFS(A1:A5,A1:A5,Z5)')).toBe(refused('AVERAGEIFS', 'criterion-error'));
    expect(grid('AVERAGEIFS(A1:A5,A1:A5,Y1:Y3)')).toBe('#DIV/0!');
    expect(grid('AVERAGEIFS(A1:A5,A1:A5,">3",A1:A5,"<9")')).toBe('6');
    expect(grid('AVERAGEIFS(A1:A5,A1:A5,">100")')).toBe('#DIV/0!');
    expect(grid('AVERAGEIFS(A1:A5,A1:A4,">1")')).toBe(
      'function-not-calculated AVERAGEIFS (AVERAGEIFS target-shape)'
    );
  });
});

test('the helper restores the function table after each evaluation', () => {
  const names = [
    'COUNTIF',
    'COUNTIFS',
    'SUMIF',
    'SUMIFS',
    'AVERAGEIF',
    'AVERAGEIFS',
    'MAXIFS',
    'MINIFS',
  ];
  const before = names.map((name) => FUNCTIONS.get(name));
  expect(valueOf('COUNTIF(A1:A5,">3")', GRID)).toBe('3');
  expect(names.map((name) => FUNCTIONS.get(name))).toEqual(before);
});
