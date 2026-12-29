/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ECMA-376 Part 1, 18.2.28 (x:workbookPr, CT_WorkbookPr), 18.17.7.74 (DATE),
// 18.17.7.322 (TEXT), 18.3.1.4 (x:c, CT_Cell), 18.3.1.40 (x:f, CT_CellFormula)
// and 18.3.1.96 (x:v, ST_Xstring). Part 4, 15.3.4 defines the date bases.
import { expect, test } from 'bun:test';
import { pointRegion } from './regional-inputs';
import { c, expected, f, manual, row, session } from './writer-functions';
import { writerProfiles } from '../writer-functions';

function sample(date1904: boolean) {
  return manual(
    [
      { name: 'Inputs', rows: row(1, [c('A1', 1)]) },
      {
        name: 'Result',
        rows: row(1, [
          f('A1', 'DATE(2024,1,Inputs!A1)'),
          f('B1', 'TEXT(1234.5*Inputs!A1,"#,##0.00")'),
          f('C1', '_xlfn.ARRAYTOTEXT({1,2})'),
        ]),
      },
    ],
    date1904
  );
}

test('Writers keep separate date bases and capture their own separators before calculation', () => {
  const locale = { ...pointRegion.locale };
  const arrayText = { ...pointRegion.arrayText };
  const first = session(sample(false), { locale, arrayText });
  locale.decimal = ',';
  locale.group = '.';
  arrayText.concise = ' / ';
  const second = session(sample(true), { locale, arrayText });
  locale.decimal = '!';
  locale.group = '!';
  arrayText.concise = '';
  try {
    const verify = (
      book: ReturnType<typeof session>,
      day: number,
      formatted: string,
      array: string
    ) => {
      expect(book.run().result.complete).toBe(true);
      expect(book.read('A1')).toEqual(expected(day));
      expect(book.read('B1')).toEqual(expected(formatted));
      expect(book.read('C1')).toEqual(expected(array));
    };
    verify(second, 43830, '1.234,50', '1 / 2');
    verify(first, 45292, '1,234.50', '1, 2');
    first.edit('A1', { type: 'number', value: 2 });
    verify(first, 45293, '2,469.00', '1, 2');
    verify(second, 43830, '1.234,50', '1 / 2');
    first.undo();
    verify(first, 45292, '1,234.50', '1, 2');
    for (const [book, day, formatted] of [
      [first, 45292, '1,234.50'],
      [second, 43830, '1.234,50'],
    ] as const) {
      const restored = session(book.save().bytes);
      try {
        expect(restored.stored('A1')).toMatchObject({ stored: expected(day) });
        expect(restored.stored('B1')).toMatchObject({ stored: expected(formatted) });
        expect(restored.ledger.published()).toBeNull();
        expect(restored.run().result.complete).toBe(false);
        expect(restored.read('A1')).toEqual(expected(day));
        expect(restored.read('B1')).toMatchObject({ kind: 'unsupported', reason: 'text-locale' });
      } finally {
        restored.dispose();
      }
    }
  } finally {
    first.dispose();
    second.dispose();
  }
});

test('Conflicting decimal conventions stop the writer before it can publish results', () => {
  expect(() => writerProfiles({ ...pointRegion, decimal: ',' })).toThrow(TypeError);
});
