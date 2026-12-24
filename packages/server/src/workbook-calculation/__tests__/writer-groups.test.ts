/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ECMA-376 Part 1, 18.17.2.4 and 18.17.2.7. Inspect the scalar
// consumer and its saved x:v (18.3.1.96, ST_Xstring) after a rebuild.
import { expect, test } from 'bun:test';
import { c, check, refuse, row, session, workbook } from './writer-functions';

const shifts = [
  {
    name: 'Log',
    rows:
      row(1, [c('A1', 'Early'), c('B1', 1.25)]) +
      row(2, [c('A2', 'Early')]) +
      row(3, [c('A3', 'Late')]) +
      row(4, [c('A4', 'Night'), c('B4', 2)]),
  },
];

test('The GROUPBY function sums recorded amounts and includes a later entry', () => {
  // SUM ignores empty inputs in a reference (18.17.7.306).
  const formula = 'INDEX(GROUPBY(Log!A1:A4,Log!B1:B4,SUM,0,1),4,2)';
  check(formula, 3.25, shifts);
  const book = session(workbook(formula, shifts));
  try {
    book.run();
    book.edit('B2', { type: 'number', value: 0.75 }, 'Log');
    expect(book.run().counts.evaluations).toBe(1);
    expect(book.read()).toEqual({ kind: 'number', value: 4 });
    book.undo();
    book.run();
    expect(book.read()).toEqual({ kind: 'number', value: 3.25 });
  } finally {
    book.dispose();
  }
});

test('The PIVOTBY function sums an existing group with no recorded amounts to zero', () => {
  check('INDEX(PIVOTBY(Log!A1:A4,{1;1;1;1},Log!B1:B4,SUM,0,0,,0),3,2)', 0, shifts);
});

test('The GROUPBY function keeps missing amounts distinct from zero for other callbacks', () => {
  for (const fn of ['AVERAGE', 'LAMBDA(block,COUNT(block))']) {
    refuse(
      'INDEX(GROUPBY(Log!A1:A4,Log!B1:B4,' + fn + ',0,0),1,2)',
      'function-not-calculated',
      shifts
    );
  }
});

test('The GROUPBY function sorts the text keys in ascending order', () => {
  check('INDEX(GROUPBY({"B";"A";"B";"A"},{8;2;4;6},SUM,0,0),1,1)', 'A');
});

test('The GROUPBY function groups nonadjacent values', () => {
  check('INDEX(GROUPBY({"B";"A";"B";"A"},{8;2;4;6},SUM,0,0),2,2)', 12);
});

test('The GROUPBY function preserves the first spelling of each case independent label', () => {
  check('INDEX(GROUPBY({"Blue";"red";"BLUE";"Red"},{8;2;4;6},SUM,0,0),1,1)', 'Blue');
});

test('The GROUPBY function sorts by decreasing aggregate before the grand total', () => {
  check('INDEX(GROUPBY({"B";"A";"B";"A"},{8;2;4;6},SUM,0,1,-2),1,1)', 'B');
});

test('The GROUPBY function counts just the chosen records', () => {
  check('INDEX(GROUPBY({"B";"A";"B";"A"},{8;2;4;6},COUNT,0,0,,{TRUE;TRUE;FALSE;TRUE}),2,2)', 1);
});

test('The GROUPBY function places a grand total first', () => {
  check('INDEX(GROUPBY({"B";"A";"B";"A"},{8;2;4;6},SUM,0,-1),1,2)', 20);
});

test('The GROUPBY function calculates the total from source rows before averaging', () => {
  check('INDEX(GROUPBY({"B";"A";"B";"B"},{8;2;4;6},AVERAGE,0,1),3,2)', 5);
});

test('The GROUPBY function uses the median of the current group', () => {
  check('INDEX(GROUPBY({"B";"A";"B";"A"},{8;2;4;6},MEDIAN,0,0),1,2)', 4);
});

test('The GROUPBY function selects minimum amounts', () => {
  check('INDEX(GROUPBY({"B";"A";"B";"A"},{8;2;4;6},MIN,0,0),2,2)', 4);
});

test('The GROUPBY function selects maximum amounts', () => {
  check('INDEX(GROUPBY({"B";"A";"B";"A"},{8;2;4;6},MAX,0,0),1,2)', 6);
});

test('The GROUPBY function counts text amounts', () => {
  check('INDEX(GROUPBY({"B";"A";"B";"A"},{"t";"t";"x";"y"},COUNTA,0,0),1,2)', 2);
});

test('The GROUPBY function multiplies input numbers', () => {
  check('INDEX(GROUPBY({"B";"A";"B";"A"},{8;2;4;6},PRODUCT,0,0),2,2)', 32);
});

test('The GROUPBY function sums squares of the selected group', () => {
  check('INDEX(GROUPBY({"B";"A";"B";"A"},{8;2;4;6},SUMSQ,0,0),1,2)', 40);
});

test('The GROUPBY function uses a one argument function for the spread', () => {
  check(
    'INDEX(GROUPBY({"B";"A";"B";"A"},{8;2;4;6},LAMBDA(block,MAX(block)-MIN(block)),0,0),2,2)',
    4
  );
});

test('The GROUPBY function passes all amounts to a second parameter', () => {
  check(
    'INDEX(GROUPBY({"B";"A";"B";"A"},{8;2;4;6},LAMBDA(part,whole,SUM(part)/SUM(whole)),0,0),1,2)',
    0.4
  );
});

test('The GROUPBY function uses an explicit percentage denominator', () => {
  check('INDEX(GROUPBY({"B";"A";"B";"A"},{8;2;4;6},PERCENTOF,0,0),2,2)', 0.6);
});

test('The GROUPBY function uses the first amount to recognize a label row', () => {
  check('INDEX(GROUPBY({"Code";"B";"A"},{"Qty";7;1},SUM),3,2)', 8);
});

test('The GROUPBY function returns field labels when requested', () => {
  check('INDEX(GROUPBY({"Code";"B";"A"},{"Qty";7;1},SUM,3,0),1,2)', 'Qty');
});

test('The GROUPBY function accumulates multiple amount columns independently', () => {
  check('INDEX(GROUPBY({"B";"A";"B";"A"},{2,4;3,6;4,8;5,10},SUM,0,0),1,3)', 16);
});

test('The GROUPBY function keeps a two field group distinct from another with the same first key', () => {
  check('INDEX(GROUPBY({1,2;1,1;1,2},{3;5;6},SUM,0,0),2,3)', 9);
});

test('The GROUPBY function retains different types for numeric and text keys', () => {
  check('INDEX(GROUPBY({1;"1";1;"1"},{8;2;4;6},SUM,0,0),1,2)', 12);
});

test('The GROUPBY function retains cell errors in an affected group', () => {
  check('INDEX(GROUPBY({"B";"A";"B";"A"},{1;#N/A;3;5},SUM,0,0),1,2)', {
    kind: 'error',
    code: '#N/A',
  });
});

test('The GROUPBY function rejects a mismatched row count', () => {
  check('SUM(GROUPBY({1;2},{1;2;3},SUM,0,0))', { kind: 'error', code: '#VALUE!' });
});

test('The GROUPBY function rejects a short mask', () => {
  check('SUM(GROUPBY({"B";"A";"B";"A"},{8;2;4;6},SUM,0,0,,{TRUE;FALSE}))', {
    kind: 'error',
    code: '#VALUE!',
  });
});

test('The GROUPBY function rejects an invalid sorting key', () => {
  check('SUM(GROUPBY({"B";"A";"B";"A"},{8;2;4;6},SUM,0,0,4))', { kind: 'error', code: '#VALUE!' });
});

test('The GROUPBY function uses source cell values in a typed callback', () => {
  check('INDEX(GROUPBY({1;1;1;1;1},TRANSPOSE(Rates!A6:E6),LAMBDA(v,SUM(v)),0,0),1,2)', 101);
});

test('The PIVOTBY function puts the sorted column fields in the first row', () => {
  check('INDEX(PIVOTBY({"B";"A";"B";"A"},{2;2;1;1},{8;2;4;6},SUM,0,0,,0),1,2)', 1);
});

test('The PIVOTBY function orders text row labels', () => {
  check('INDEX(PIVOTBY({"B";"A";"B";"A"},{2;2;1;1},{8;2;4;6},SUM,0,0,,0),2,1)', 'A');
});

test('The PIVOTBY function selects one row and column intersection', () => {
  check('INDEX(PIVOTBY({"B";"A";"B";"A"},{2;2;1;1},{8;2;4;6},SUM,0,0,,0),3,3)', 8);
});

test('The PIVOTBY function aggregates repeated intersections', () => {
  check('INDEX(PIVOTBY({"B";"A";"B";"A"},{1;1;1;1},{8;2;4;6},SUM,0,0,,0),2,2)', 8);
});

test('The PIVOTBY function keeps empty intersections as empty text', () => {
  check('INDEX(PIVOTBY({"B";"A";"B";"A"},{1;2;1;2},{8;2;4;6},SUM,0,0,,0),2,2)', '');
});

test('The PIVOTBY function puts the grand total below the final groups', () => {
  check('INDEX(PIVOTBY({"B";"A";"B";"A"},{2;2;1;1},{8;2;4;6},SUM,0,1,,1),4,4)', 20);
});

test('The PIVOTBY function allows a total before the first column group', () => {
  check('INDEX(PIVOTBY({"B";"A";"B";"A"},{2;2;1;1},{8;2;4;6},SUM,0,0,,-1),3,2)', 12);
});

test('The PIVOTBY function returns a column aggregate when row totals come first', () => {
  check('INDEX(PIVOTBY({"B";"A";"B";"A"},{2;2;1;1},{8;2;4;6},SUM,0,-1,,0),2,2)', 10);
});

test('The PIVOTBY function orders groups by decreasing row amounts', () => {
  check('INDEX(PIVOTBY({"B";"A";"B";"A"},{2;2;1;1},{8;2;4;6},SUM,0,0,-2,0),2,1)', 'B');
});

test('The PIVOTBY function orders column labels in reverse', () => {
  check('INDEX(PIVOTBY({"B";"A";"B";"A"},{2;2;1;1},{8;2;4;6},SUM,0,0,,0,-1),1,2)', 2);
});

test('The PIVOTBY function uses the filtered rows for all totals', () => {
  check(
    'INDEX(PIVOTBY({"B";"A";"B";"A"},{2;2;1;1},{8;2;4;6},SUM,0,1,,1,,{TRUE;TRUE;FALSE;TRUE}),4,4)',
    16
  );
});

test('The PIVOTBY function uses the column denominator by default', () => {
  check('INDEX(PIVOTBY({"B";"A";"B";"A"},{2;2;1;1},{8;2;4;6},PERCENTOF,0,0,,0),2,2)', 0.6);
});

test('The PIVOTBY function uses the row denominator when requested', () => {
  check('INDEX(PIVOTBY({"B";"A";"B";"A"},{2;2;1;1},{8;2;4;6},PERCENTOF,0,0,,0,,,1),2,2)', 0.75);
});

test('The PIVOTBY function uses a grand denominator when requested', () => {
  check(
    'INDEX(PIVOTBY({"B";"A";"B";"A"},{2;2;1;1},{8;2;4;6},LAMBDA(part,whole,SUM(part)/SUM(whole)),0,0,,0,,,2),2,2)',
    0.3
  );
});

test('The PIVOTBY function applies an inline callback to an intersection', () => {
  check(
    'INDEX(PIVOTBY({"B";"A";"B";"A"},{2;2;1;1},{8;2;4;6},LAMBDA(item,SUM(item)+1),0,0,,0),2,2)',
    7
  );
});

test('The PIVOTBY function propagates a filter error', () => {
  check('SUM(PIVOTBY({"B";"A";"B";"A"},{2;2;1;1},{8;2;4;6},SUM,0,0,,0,,{TRUE;FALSE;#N/A;TRUE}))', {
    kind: 'error',
    code: '#N/A',
  });
});

test('The PIVOTBY function rejects a column field of another length', () => {
  check('SUM(PIVOTBY({1;2},{1;1;1},{3;2},COUNT,0,0,,0))', { kind: 'error', code: '#VALUE!' });
});

test('The PIVOTBY function rejects a column sort beyond the table', () => {
  check('SUM(PIVOTBY({"B";"A";"B";"A"},{2;2;1;1},{8;2;4;6},SUM,0,0,,0,4))', {
    kind: 'error',
    code: '#VALUE!',
  });
});
