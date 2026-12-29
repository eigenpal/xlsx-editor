/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// A record function and SUMIF select the same records for one condition. ECMA-376 Part 1,
// 18.17.7.77 and 18.17.7.307 do not say how a condition reads an empty cell, so a condition that
// depends on it stays unresolved in both and keeps the stored value.
import { expect, test } from 'bun:test';
import type { CellInput } from '@xlsx-editor.dev/core/store';
import type { FixtureSheet } from '../../../../../scripts/fixtures/builder.ts';
import { c, check, expected, f, manual, refuse, row, session } from './writer-functions';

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

/** Records in A1:B5 with one empty `Qty` cell, A3, and a condition on `Qty` in D1:D2. */
const records = (condition: string | number): FixtureSheet[] => [
  {
    name: 'Inputs',
    rows:
      row(1, [c('A1', 'Qty'), c('B1', 'Amt'), c('D1', 'Qty')]) +
      row(2, [c('A2', 2), c('B2', 10), c('D2', condition)]) +
      row(3, [c('B3', 100)]) +
      row(4, [c('A4', 0), c('B4', 1000)]) +
      row(5, [c('A5', 5), c('B5', 20)]),
  },
];

const dsum = 'DSUM(Inputs!A1:B5,"Amt",Inputs!D1:D2)';
const sumif = 'SUMIF(Inputs!A2:A5,Inputs!D2,Inputs!B2:B5)';
const sumifs = 'SUMIFS(Inputs!B2:B5,Inputs!A2:A5,Inputs!D2)';

test('each record function refuses a not-equal condition on an empty cell', () => {
  for (const name of NAMES)
    refuse(name + '(Inputs!A1:B5,"Amt",Inputs!D1:D2)', 'function-not-calculated', records('<>0'));
});

test('DSUM, SUMIF and SUMIFS refuse the same conditions on an empty cell', () => {
  for (const condition of ['<>0', '<>2', '=0', '<=0', '>=0', '<1', 0])
    for (const formula of [dsum, sumif, sumifs])
      refuse(formula, 'function-not-calculated', records(condition));
});

test('DSUM, SUMIF and SUMIFS give one total where every reading of an empty cell agrees', () => {
  const totals: [string | number, number][] = [
    ['>0', 30],
    ['>2', 20],
    ['>=2', 30],
    ['<0', 0],
    ['=5', 20],
    [2, 10],
  ];
  for (const [condition, total] of totals)
    for (const formula of [dsum, sumif, sumifs]) check(formula, total, records(condition));
});

test('a total appears when the empty cell gets a value, and goes when undo empties it', () => {
  const inputs = records('<>0')[0]!;
  const formulas = [dsum, sumif, sumifs, 'DCOUNT(Inputs!A1:B5,"Amt",Inputs!D1:D2)'];
  const at = ['A1', 'B1', 'C1', 'D1'];
  const book = session(
    manual([
      inputs,
      {
        name: 'Result',
        rows: row(
          1,
          formulas.map((text, i) => f(at[i]!, text))
        ),
      },
    ])
  );
  const values = () => {
    book.run();
    return at.map((ref) => book.read(ref));
  };
  const unresolved = at.map(() => expect.objectContaining({ kind: 'unsupported' }));
  const set = (value: CellInput) => book.edit('A3', value);
  try {
    expect(values()).toEqual(unresolved);
    set({ type: 'number', value: 7 });
    expect(values()).toEqual([130, 130, 130, 3].map(expected));
    set({ type: 'number', value: 0 });
    expect(values()).toEqual([30, 30, 30, 2].map(expected));
    book.undo();
    book.undo();
    expect(values()).toEqual(unresolved);
    book.redo();
    expect(values()).toEqual([130, 130, 130, 3].map(expected));
  } finally {
    book.dispose();
  }
});
