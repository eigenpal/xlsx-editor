/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ECMA-376 Part 1, 18.17.7.20 and 18.17.7.307. The target starts at its first
// cell and takes the shape of the criteria range. Track the empty positions too.
// See also 18.2.2 (x:calcPr, CT_CalcPr), 18.3.1.4 (x:c, CT_Cell),
// 18.3.1.40 (x:f, CT_CellFormula) and 18.3.1.96 (x:v, ST_Xstring).
import { expect, test } from 'bun:test';
import { c, check, expected, f, manual, refuse, row, session, workbook } from './writer-functions';

const data = (last?: string) => [
  {
    name: 'Inputs',
    rows:
      row(1, [c('A1', 1), c('B1', 4)]) +
      row(2, [c('A2', 1), c('B2', 6)]) +
      row(3, [c('A3', 1), ...(last ? [last] : [])]),
  },
];

for (const [name, initial, changed] of [
  ['SUMIF', 10, 24],
  ['AVERAGEIF', 5, 8],
] as const) {
  const formula = name + '(Inputs!A1:A3,1,Inputs!B1)';
  test(name + ' updates a saved result after insertion beyond the written target', () => {
    const book = session(workbook(formula, data()));
    book.run();
    expect(book.read()).toEqual(expected(initial));
    book.edit('B3', { type: 'number', value: 14 });
    expect(book.ledger.cell('Result', 0, 0)).toMatchObject({
      state: 'stale',
      previous: expected(initial),
    });
    const recalculated = book.run();
    const saved = book.save();
    const fresh = session(saved.bytes);
    fresh.run({ kind: 'rebuild' });
    expect(fresh.read()).toEqual(expected(changed));
    expect(fresh.stored()).toMatchObject({
      kind: 'formula',
      text: formula,
      stored: expected(changed),
    });
    expect(saved).toMatchObject({ incomplete: false, caches: 'current' });
    expect(fresh.live().calc).toEqual({ fullCalcOnLoad: false, calcCompleted: true });
    expect(recalculated.counts.invalidated).toBe(1);
    expect(book.read()).toEqual(expected(changed));
    book.undo();
    book.run();
    expect(book.read()).toEqual(expected(initial));
    book.redo();
    book.run();
    expect(book.read()).toEqual(expected(changed));
    book.dispose();
    fresh.dispose();
  });

  test(name + ' follows a formula in the enlarged range under a cell request', () => {
    const book = session(workbook(formula, data(f('B3', '7*2'))));
    book.run({ kind: 'cell', sheet: 1, row: 0, col: 0 });
    expect(book.read()).toEqual(expected(changed));
    expect(book.read('B3', 'Inputs')).toEqual(expected(14));
    book.dispose();
  });

  test(name + ' reports a cycle inside the enlarged target', () => {
    const book = session(
      manual([
        ...data(),
        {
          name: 'Result',
          rows:
            row(1, [c('B1', 4)]) +
            row(2, [c('B2', 6)]) +
            row(3, [f('B3', name + '(Inputs!A1:A3,1,B1)')]),
        },
      ])
    );
    expect(book.run().diagnostic).toBe('circular-reference');
    expect(book.read('B3')).toMatchObject({ kind: 'unsupported', reason: 'circular-reference' });
    expect(book.save().incomplete).toBe(true);
    book.dispose();
  });

  const grid = [
    { name: 'Inputs', rows: row(1, [c('A1', 1), c('B1', 1)]) + row(2, [c('A2', 0), c('B2', 1)]) },
    {
      name: 'Rates',
      rows:
        row(1048575, [c('XFC1048575', 4), c('XFD1048575', 6)]) +
        row(1048576, [c('XFD1048576', 14)]),
    },
  ];
  test(name + ' tracks the last cell of an enlarged rectangular target', () => {
    check(name + '(Inputs!A1:B2,1,Rates!XFC1048575)', changed, grid);
  });
  test(name + ' refuses a target beyond the last row or column', () => {
    for (const ref of ['XFC1048576', 'XFD1048575']) {
      refuse(name + '(Inputs!A1:B2,1,Rates!' + ref + ')', 'function-not-calculated', grid);
    }
  });
}
