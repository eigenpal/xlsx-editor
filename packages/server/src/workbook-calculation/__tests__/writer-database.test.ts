/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual calculation, save and reopen of x:c, x:f and x:v.
// ECMA-376 Part 1, 18.3.1.4 (CT_Cell), 18.3.1.40 (CT_CellFormula) and 18.3.1.96 (ST_Xstring).
import { expect, test } from 'bun:test';
import type { FixtureSheet } from '../../../../../scripts/fixtures/builder.ts';
import {
  c,
  check as calculate,
  error,
  f,
  manual,
  refuse,
  row,
  session,
  type Expected,
} from './writer-functions';

const inputs: FixtureSheet = {
  name: 'Inputs',
  rows:
    row(1, [
      c('A1', 'Code'),
      c('B1', 'Qty'),
      c('C1', 'Weight'),
      c('D1', 'Remark'),
      c('E1', 'Code'),
      c('F1', 'Qty'),
      c('G1', 'Qty'),
      c('H1', 'Code'),
      c('I1', 'Code'),
      c('J1', 'Qty'),
      c('K1', 'Qty'),
      c('L1', 'Qty'),
      c('M1', 'Code'),
    ]) +
    row(2, [
      c('A2', 'Al'),
      c('B2', -2),
      c('C2', 5),
      c('E2', 'Al'),
      c('F2', '>=0'),
      c('G2', '<=4'),
      c('H2', '=Al~*'),
      c('I2', '=Missing'),
      c('K2', '>=0'),
      c('L2', '>4'),
      c('M2', '=Al'),
    ]) +
    row(3, [
      c('A3', 'Alpha'),
      c('B3', 0),
      c('C3', 7),
      c('D3', ''),
      c('E3', '=Beta'),
      c('H3', '=Al~?'),
      c('K3', '<=2'),
    ]) +
    row(4, [c('A4', 'Al*'), c('B4', 2), c('C4', 9), c('D4', false), c('H4', '=Al~~')]) +
    row(5, [c('A5', 'Al?'), c('B5', 4), c('C5', 11), c('D5', true)]) +
    row(6, [c('A6', 'Al~'), c('B6', 6), c('C6', 13), c('D6', '#N/A', { t: 'e' })]) +
    row(7, [c('A7', 'Beta'), c('B7', 8), c('C7', 15), c('D7', '003')]),
};

const NAMES = [
  'DAVERAGE',
  'DCOUNT',
  'DCOUNTA',
  'DGET',
  'DMAX',
  'DMIN',
  'DPRODUCT',
  'DSTDEV',
  'DSTDEVP',
  'DSUM',
  'DVAR',
  'DVARP',
];

function check(formula: string, value: Expected) {
  calculate(formula, value, [inputs]);
}

// ECMA-376 Part 1, 18.17.7.77.
test('DAVERAGE uses repeated field headings in a single criteria row', () => {
  check('DAVERAGE(Inputs!A1:D7,2,Inputs!E1:G2)', 2);
});

// ECMA-376 Part 1, 18.17.7.81.
test('DCOUNT uses repeated field headings in a single criteria row', () => {
  check('DCOUNT(Inputs!A1:D7,2,Inputs!E1:G2)', 3);
});

// ECMA-376 Part 1, 18.17.7.82.
test('DCOUNTA uses repeated field headings in a single criteria row', () => {
  check('DCOUNTA(Inputs!A1:D7,2,Inputs!E1:G2)', 3);
});

// ECMA-376 Part 1, 18.17.7.92.
test('DMAX uses repeated field headings in a single criteria row', () => {
  check('DMAX(Inputs!A1:D7,2,Inputs!E1:G2)', 4);
});

// ECMA-376 Part 1, 18.17.7.93.
test('DMIN uses repeated field headings in a single criteria row', () => {
  check('DMIN(Inputs!A1:D7,2,Inputs!E1:G2)', 0);
});

// ECMA-376 Part 1, 18.17.7.97.
test('DPRODUCT uses repeated field headings in a single criteria row', () => {
  check('DPRODUCT(Inputs!A1:D7,2,Inputs!E1:G2)', 0);
});

// ECMA-376 Part 1, 18.17.7.98.
test('DSTDEV uses repeated field headings in a single criteria row', () => {
  check('DSTDEV(Inputs!A1:D7,2,Inputs!E1:G2)', 2);
});

// ECMA-376 Part 1, 18.17.7.99.
test('DSTDEVP uses repeated field headings in a single criteria row', () => {
  check('DSTDEVP(Inputs!A1:D7,2,Inputs!E1:G2)', Math.sqrt(8 / 3));
});

// ECMA-376 Part 1, 18.17.7.100.
test('DSUM uses repeated field headings in a single criteria row', () => {
  check('DSUM(Inputs!A1:D7,2,Inputs!E1:G2)', 6);
});

// ECMA-376 Part 1, 18.17.7.102.
test('DVAR uses repeated field headings in a single criteria row', () => {
  check('DVAR(Inputs!A1:D7,2,Inputs!E1:G2)', 4);
});

// ECMA-376 Part 1, 18.17.7.103.
test('DVARP uses repeated field headings in a single criteria row', () => {
  check('DVARP(Inputs!A1:D7,2,Inputs!E1:G2)', 8 / 3);
});

// ECMA-376 Part 1, 18.17.7.77.
test('DAVERAGE resolves the field name from a reference', () => {
  check('DAVERAGE(Inputs!A1:D7,Inputs!B1,Inputs!L1:L2)', 7);
});

// ECMA-376 Part 1, 18.17.7.81.
test('DCOUNT resolves the field name from a reference', () => {
  check('DCOUNT(Inputs!A1:D7,Inputs!B1,Inputs!L1:L2)', 2);
});

// ECMA-376 Part 1, 18.17.7.82.
test('DCOUNTA resolves the field name from a reference', () => {
  check('DCOUNTA(Inputs!A1:D7,Inputs!B1,Inputs!L1:L2)', 2);
});

// ECMA-376 Part 1, 18.17.7.92.
test('DMAX resolves the field name from a reference', () => {
  check('DMAX(Inputs!A1:D7,Inputs!B1,Inputs!L1:L2)', 8);
});

// ECMA-376 Part 1, 18.17.7.93.
test('DMIN resolves the field name from a reference', () => {
  check('DMIN(Inputs!A1:D7,Inputs!B1,Inputs!L1:L2)', 6);
});

// ECMA-376 Part 1, 18.17.7.97.
test('DPRODUCT resolves the field name from a reference', () => {
  check('DPRODUCT(Inputs!A1:D7,Inputs!B1,Inputs!L1:L2)', 48);
});

// ECMA-376 Part 1, 18.17.7.98.
test('DSTDEV resolves the field name from a reference', () => {
  check('DSTDEV(Inputs!A1:D7,Inputs!B1,Inputs!L1:L2)', Math.SQRT2);
});

// ECMA-376 Part 1, 18.17.7.99.
test('DSTDEVP resolves the field name from a reference', () => {
  check('DSTDEVP(Inputs!A1:D7,Inputs!B1,Inputs!L1:L2)', 1);
});

// ECMA-376 Part 1, 18.17.7.100.
test('DSUM resolves the field name from a reference', () => {
  check('DSUM(Inputs!A1:D7,Inputs!B1,Inputs!L1:L2)', 14);
});

// ECMA-376 Part 1, 18.17.7.102.
test('DVAR resolves the field name from a reference', () => {
  check('DVAR(Inputs!A1:D7,Inputs!B1,Inputs!L1:L2)', 2);
});

// ECMA-376 Part 1, 18.17.7.103.
test('DVARP resolves the field name from a reference', () => {
  check('DVARP(Inputs!A1:D7,Inputs!B1,Inputs!L1:L2)', 1);
});

// ECMA-376 Part 1, 18.17.7.77.
test('DAVERAGE preserves the first of two argument errors', () => {
  check('DAVERAGE(Inputs!A1:D7,#REF!,#N/A)', error('#REF!'));
});

// ECMA-376 Part 1, 18.17.7.81.
test('DCOUNT preserves the first of two argument errors', () => {
  check('DCOUNT(Inputs!A1:D7,#REF!,#N/A)', error('#REF!'));
});

// ECMA-376 Part 1, 18.17.7.82.
test('DCOUNTA preserves the first of two argument errors', () => {
  check('DCOUNTA(Inputs!A1:D7,#REF!,#N/A)', error('#REF!'));
});

// ECMA-376 Part 1, 18.17.7.90.
test('DGET preserves the first of two argument errors', () => {
  check('DGET(Inputs!A1:D7,#REF!,#N/A)', error('#REF!'));
});

// ECMA-376 Part 1, 18.17.7.92.
test('DMAX preserves the first of two argument errors', () => {
  check('DMAX(Inputs!A1:D7,#REF!,#N/A)', error('#REF!'));
});

// ECMA-376 Part 1, 18.17.7.93.
test('DMIN preserves the first of two argument errors', () => {
  check('DMIN(Inputs!A1:D7,#REF!,#N/A)', error('#REF!'));
});

// ECMA-376 Part 1, 18.17.7.97.
test('DPRODUCT preserves the first of two argument errors', () => {
  check('DPRODUCT(Inputs!A1:D7,#REF!,#N/A)', error('#REF!'));
});

// ECMA-376 Part 1, 18.17.7.98.
test('DSTDEV preserves the first of two argument errors', () => {
  check('DSTDEV(Inputs!A1:D7,#REF!,#N/A)', error('#REF!'));
});

// ECMA-376 Part 1, 18.17.7.99.
test('DSTDEVP preserves the first of two argument errors', () => {
  check('DSTDEVP(Inputs!A1:D7,#REF!,#N/A)', error('#REF!'));
});

// ECMA-376 Part 1, 18.17.7.100.
test('DSUM preserves the first of two argument errors', () => {
  check('DSUM(Inputs!A1:D7,#REF!,#N/A)', error('#REF!'));
});

// ECMA-376 Part 1, 18.17.7.102.
test('DVAR preserves the first of two argument errors', () => {
  check('DVAR(Inputs!A1:D7,#REF!,#N/A)', error('#REF!'));
});

// ECMA-376 Part 1, 18.17.7.103.
test('DVARP preserves the first of two argument errors', () => {
  check('DVARP(Inputs!A1:D7,#REF!,#N/A)', error('#REF!'));
});

// ECMA-376 Part 1, 18.17.7.90.
test('DGET matches the literal asterisk and no longer prefix', () => {
  check('DGET(Inputs!A1:D7,"Qty",Inputs!H1:H2)', 2);
});

// ECMA-376 Part 1, 18.17.7.90.
test('DGET reads a number from the last field selected by index', () => {
  check('DGET(Inputs!A1:C7,3,Inputs!M1:M2)', 5);
});

// ECMA-376 Part 1, 18.17.7.90.
test('DGET matches a negative result by exact equality', () => {
  check('DGET(Inputs!A1:D7,2,Inputs!M1:M2)', -2);
});

// ECMA-376 Part 1, 18.17.7.90.
test('DGET reports a missing record after an exact condition', () => {
  check('DGET(Inputs!A1:D7,2,Inputs!I1:I2)', error('#VALUE!'));
});

// ECMA-376 Part 1, 18.17.7.90.
test('DGET returns a numeric error for several matches', () => {
  check('DGET(Inputs!A1:D7,2,Inputs!E1:E2)', error('#NUM!'));
});

// ECMA-376 Part 1, 18.17.7.100.
test('DSUM matches a text prefix without the equality operator', () => {
  check('DSUM(Inputs!A1:D7,2,Inputs!E1:E2)', 10);
});

// ECMA-376 Part 1, 18.17.7.100.
test('DSUM selects the whole numeric column for a blank criterion row', () => {
  check('DSUM(Inputs!A1:D7,2,Inputs!J1:J2)', 18);
});

// ECMA-376 Part 1, 18.17.7.100.
test('DSUM combines alternatives without counting either record twice', () => {
  check('DSUM(Inputs!A1:D7,2,Inputs!K1:K3)', 18);
});

// ECMA-376 Part 1, 18.17.7.100.
test('DSUM combines repeated field conditions with an alternate row', () => {
  check('DSUM(Inputs!A1:D7,2,Inputs!E1:G3)', 14);
});

// ECMA-376 Part 1, 18.17.7.100.
test('DSUM unescapes three different literal wildcard characters', () => {
  check('DSUM(Inputs!A1:D7,2,Inputs!H1:H4)', 12);
});

// ECMA-376 Part 1, 18.17.7.81.
test('DCOUNT excludes empty cells and nonnumeric field values', () => {
  check('DCOUNT(Inputs!A1:D7,4,Inputs!J1:J2)', 0);
});

// ECMA-376 Part 1, 18.17.7.82.
test('DCOUNTA counts an empty string but excludes an absent cell', () => {
  check('DCOUNTA(Inputs!A1:D7,4,Inputs!J1:J2)', 5);
});

// ECMA-376 Part 1, 18.17.7.92.
test('DMAX returns a negative maximum for one record', () => {
  check('DMAX(Inputs!A1:D7,2,Inputs!M1:M2)', -2);
});

// ECMA-376 Part 1, 18.17.7.93.
test('DMIN returns a negative minimum across a text prefix', () => {
  check('DMIN(Inputs!A1:D7,2,Inputs!E1:E2)', -2);
});

// ECMA-376 Part 1, 18.17.7.97.
test('DPRODUCT keeps the sign of a negative selection', () => {
  check('DPRODUCT(Inputs!A1:D7,2,Inputs!M1:M2)', -2);
});

// ECMA-376 Part 1, 18.17.7.99.
test('DSTDEVP gives zero for one selected negative number', () => {
  check('DSTDEVP(Inputs!A1:D7,2,Inputs!M1:M2)', 0);
});

// ECMA-376 Part 1, 18.17.7.103.
test('DVARP gives zero for one matching record', () => {
  check('DVARP(Inputs!A1:D7,2,Inputs!M1:M2)', 0);
});

// ECMA-376 Part 1, 18.17.7.77.
test('DAVERAGE averages the full field including zero', () => {
  check('DAVERAGE(Inputs!A1:D7,2,Inputs!J1:J2)', 3);
});

// ECMA-376 Part 1, 18.17.7.81.
test('DCOUNT returns zero when no record matches the condition', () => {
  check('DCOUNT(Inputs!A1:D7,2,Inputs!I1:I2)', 0);
});

// ECMA-376 Part 1, 18.17.7.82.
test('DCOUNTA counts all six nonempty text keys', () => {
  check('DCOUNTA(Inputs!A1:D7,1,Inputs!J1:J2)', 6);
});

// ECMA-376 Part 1, 18.17.7.90.
test('DGET uses the true field selector for one matching numeric record', () => {
  check('DGET(Inputs!B1:D3,Inputs!D5,Inputs!K1:K2)', 0);
});

// ECMA-376 Part 1, 18.17.7.98.
test('DSTDEV uses the minimum two records for a sample deviation', () => {
  check('DSTDEV(Inputs!A1:D3,2,Inputs!J1:J2)', Math.SQRT2);
});

// ECMA-376 Part 1, 18.17.7.102.
test('DVAR uses the minimum two records for a sample variance', () => {
  check('DVAR(Inputs!A1:D3,2,Inputs!J1:J2)', 2);
});

// ECMA-376 Part 1, 18.17.7.77.
test('DAVERAGE uses a logical true field selector for the first numeric column', () => {
  check('DAVERAGE(Inputs!B1:D7,Inputs!D5,Inputs!L1:L2)', 7);
});

// ECMA-376 Part 1, 18.17.7.92.
test('DMAX uses a logical true field selector for the first numeric column', () => {
  check('DMAX(Inputs!B1:D7,Inputs!D5,Inputs!L1:L2)', 8);
});

// ECMA-376 Part 1, 18.17.7.93.
test('DMIN uses a logical true field selector for the first numeric column', () => {
  check('DMIN(Inputs!B1:D7,Inputs!D5,Inputs!L1:L2)', 6);
});

// ECMA-376 Part 1, 18.17.7.97.
test('DPRODUCT uses a logical true field selector for the first numeric column', () => {
  check('DPRODUCT(Inputs!B1:D7,Inputs!D5,Inputs!L1:L2)', 48);
});

// ECMA-376 Part 1, 18.17.7.98.
test('DSTDEV uses a logical true field selector for the first numeric column', () => {
  check('DSTDEV(Inputs!B1:D7,Inputs!D5,Inputs!L1:L2)', Math.SQRT2);
});

// ECMA-376 Part 1, 18.17.7.99.
test('DSTDEVP uses a logical true field selector for the first numeric column', () => {
  check('DSTDEVP(Inputs!B1:D7,Inputs!D5,Inputs!L1:L2)', 1);
});

// ECMA-376 Part 1, 18.17.7.100.
test('DSUM uses a logical true field selector for the first numeric column', () => {
  check('DSUM(Inputs!B1:D7,Inputs!D5,Inputs!L1:L2)', 14);
});

// ECMA-376 Part 1, 18.17.7.102.
test('DVAR uses a logical true field selector for the first numeric column', () => {
  check('DVAR(Inputs!B1:D7,Inputs!D5,Inputs!L1:L2)', 2);
});

// ECMA-376 Part 1, 18.17.7.103.
test('DVARP uses a logical true field selector for the first numeric column', () => {
  check('DVARP(Inputs!B1:D7,Inputs!D5,Inputs!L1:L2)', 1);
});

// ECMA-376 Part 1, 18.17.7.77. The ranges may share row numbers across different worksheets.
test('DSUM permits the criteria at the same address on another worksheet', () => {
  calculate('DSUM(Inputs!A1:D7,2,Test!A1:A2)', 8, [
    inputs,
    {
      name: 'Test',
      rows: row(1, [c('A1', 'Code')]) + row(2, [c('A2', '=Beta')]),
    },
  ]);
});

test('a database refuses criteria that touch a record on its own worksheet', () => {
  for (const fn of NAMES) {
    refuse(fn + '(Inputs!A1:D7,2,Inputs!A1:A2)', 'function-not-calculated', [inputs]);
    refuse(fn + '(Inputs!A1:D7,2,inputs!A1:A2)', 'function-not-calculated', [inputs]);
  }
});

// ECMA-376 Part 1, 18.17.7.77: "The range shall include at least one column label".
test('a database keeps the stored value when the criteria name no column', () => {
  for (const fn of NAMES) {
    // N1:N2 is blank. The label of the second call has an error in its spelling, over a blank.
    refuse(fn + '(Inputs!A1:D7,2,Inputs!N1:N2)', 'function-not-calculated', [inputs]);
    refuse(fn + '(Inputs!A1:D7,2,Test!A1:A2)', 'function-not-calculated', [
      inputs,
      { name: 'Test', rows: row(1, [c('A1', 'Cdoe')]) },
    ]);
  }
});

// ECMA-376 Part 1, 18.17.7.77. No subclause gives a result for these fields or for no number.
test('a database keeps the stored value for an unknown field or too few numbers', () => {
  for (const fn of NAMES)
    for (const field of ['"Missing"', '0', '5', 'Inputs!A1:B1', 'Inputs!N1'])
      refuse(fn + '(Inputs!A1:D7,' + field + ',Inputs!L1:L2)', 'function-not-calculated', [inputs]);
  for (const fn of ['DAVERAGE', 'DMAX', 'DMIN', 'DPRODUCT', 'DSTDEV', 'DSTDEVP', 'DVAR', 'DVARP'])
    refuse(fn + '(Inputs!A1:D7,2,Inputs!I1:I2)', 'function-not-calculated', [inputs]);
  for (const fn of ['DSTDEV', 'DVAR'])
    refuse(fn + '(Inputs!A1:D7,2,Inputs!M1:M2)', 'function-not-calculated', [inputs]);
});

// ECMA-376 Part 1, 18.17.7.77. Only the labels, the field and the condition columns are inputs.
test('DSUM calculates beside a column of refused formulas', () => {
  const book = session(
    manual([
      {
        name: 'Inputs',
        rows:
          row(1, [
            c('A1', 'Key'),
            c('B1', 'Amt'),
            c('C1', 'Note'),
            c('F1', 'Key'),
            f('G1', 'DSUM(A1:C4,"Amt",F1:F2)'),
          ]) +
          row(2, [c('A2', 'x'), c('B2', 1), f('C2', 'UNKNOWN()'), c('F2', '=x')]) +
          row(3, [c('A3', 'y'), c('B3', 7), f('C3', 'UNKNOWN()')]) +
          row(4, [c('A4', 'x'), c('B4', 3), f('C4', 'UNKNOWN()')]),
      },
    ])
  );
  try {
    book.run();
    expect(book.read('C2', 'Inputs')).toMatchObject({ kind: 'unsupported' });
    expect(book.read('G1', 'Inputs')).toEqual({ kind: 'number', value: 4 });
    // A change of a condition cell still reaches the total.
    book.edit('A3', { type: 'string', value: 'x' });
    book.run();
    expect(book.read('G1', 'Inputs')).toEqual({ kind: 'number', value: 11 });
  } finally {
    book.dispose();
  }
});
