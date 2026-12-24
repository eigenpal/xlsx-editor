/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ECMA-376 Part 1, 18.3.1.4 (x:c, CT_Cell), 18.3.1.40 (x:f, CT_CellFormula),
// 18.3.1.96 (x:v, ST_Xstring), 18.17.7.10, 18.17.7.42, 18.17.7.43, 18.17.7.185,
// 18.17.7.281 and 18.17.7.282. The address and area of a reference need no cell values.
import { expect, test } from 'bun:test';
import { c, check, expected, f, manual, refuse, row, session } from './writer-functions';

for (const [formula, answer] of [
  ['COLUMNS(A:XFD)', 16384],
  ['ROWS(A:A)', 1048576],
  ['COLUMN(A1)', 1],
  ['ROW(A1)', 1],
  ['ISREF(A1)', true],
  ['AREAS(A1)', 1],
  ['COLUMN()', 1],
  ['ROW()', 1],
] as const) {
  test(formula + ' inspects the formula cell without reading its value', () => {
    check(formula, answer);
  });
}

// ECMA-376 Part 1, 18.17.7.147 and 18.17.7.306. An active value read still forms a cycle.
for (const formula of ['ROW(A1)+A1', 'COLUMNS(A:A)+SUM(A1:A2)', 'IF(ISREF(A1),A1,1)']) {
  test(formula + ' refuses an actual self read', () => {
    refuse(formula, 'circular-reference');
  });
}

// ECMA-376 Part 1, 18.17.7.39. The selector value is an input. The referenced values are not.
test('a change to the selected row depends on the selector alone', () => {
  const book = session(
    manual([
      { name: 'Inputs', rows: row(1, [c('A1', 1), c('B1', 8)]) + row(2, [c('B2', 16)]) },
      { name: 'Result', rows: row(1, [f('A1', 'ROW(CHOOSE(Inputs!A1,Inputs!B1,Inputs!B2))')]) },
    ])
  );
  book.run();
  expect(book.read()).toEqual(expected(1));
  book.edit('B1', { type: 'number', value: 99 });
  expect(book.run().counts.evaluations).toBe(0);
  book.edit('A1', { type: 'number', value: 2 });
  book.run();
  expect(book.read()).toEqual(expected(2));
  book.dispose();
});

// ECMA-376 Part 1, 18.17.7.20 and 18.17.7.307. The formula lies outside the effective rectangle.
for (const [name, expectedValue] of [
  ['SUMIF', 10],
  ['AVERAGEIF', 5],
] as const) {
  test(name + ' excludes the surplus end of a larger written target', () => {
    const formula = name + '(Inputs!A1:A2,1,B1:B4)';
    const book = session(
      manual([
        { name: 'Inputs', rows: row(1, [c('A1', 1)]) + row(2, [c('A2', 1)]) },
        {
          name: 'Result',
          rows: row(1, [c('B1', 4)]) + row(2, [c('B2', 6)]) + row(4, [f('B4', formula)]),
        },
      ])
    );
    expect(book.run().diagnostic).toBeNull();
    expect(book.read('B4')).toEqual(expected(expectedValue));
    book.edit('B3', { type: 'number', value: 99 }, 'Result');
    expect(book.run().counts.evaluations).toBe(0);
    expect(book.read('B4')).toEqual(expected(expectedValue));
    book.dispose();
  });
}
