/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ECMA-376 Part 1, 18.2.28 (x:workbookPr, CT_WorkbookPr), 18.3.1.40
// (x:f, CT_CellFormula), 18.3.1.96 (x:v, ST_Xstring), 18.17.7.74 (DATE),
// 18.17.7.107 (EOMONTH), 18.17.7.226 (NETWORKDAYS) and 18.17.7.309 (SUMPRODUCT).
// The Transitional date bases follow Part 4, 15.3.4.
import { expect, test } from 'bun:test';
import { c, expected, f, manual, row, session } from './writer-functions';

for (const date1904 of [false, true]) {
  test(`pay period uses the ${date1904 ? 1904 : 1900} date system across edits and a saved copy`, () => {
    const bytes = manual(
      [
        {
          name: 'Inputs',
          rows:
            row(1, [c('A1', 6), f('B1', 'DATE(2026,A1,1)'), f('C1', 'EOMONTH(B1,0)')]) +
            row(2, [f('B2', 'DATE(2026,6,19)')]),
        },
        {
          name: 'Result',
          rows:
            row(1, [
              f('A1', 'NETWORKDAYS(Inputs!B1,Inputs!C1,Inputs!B2)'),
              f('B1', 'A1*8'),
              c('C1', 25),
            ]) +
            row(2, [c('B2', 6), c('C2', 37.5)]) +
            row(3, [f('A3', 'SUMPRODUCT(B1:B2,C1:C2)')]),
        },
      ],
      date1904
    );
    // June has 22 weekdays and one holiday. July has 23 weekdays.
    // Both periods include six hours of overtime at 37.50.
    const book = session(bytes);
    try {
      const verify = (july: boolean) => {
        expect(book.run().diagnostic).toBeNull();
        const lastDay = (july ? 46234 : 46203) - (date1904 ? 1462 : 0);
        const pay = july ? 4825 : 4425;
        expect(book.read('C1', 'Inputs')).toEqual(expected(lastDay));
        expect(book.read('A1')).toEqual(expected(july ? 23 : 21));
        expect(book.read('A3')).toEqual(expected(pay));
        const saved = book.save();
        expect(saved.incomplete).toBe(false);
        const copy = session(saved.bytes);
        try {
          expect(copy.ledger.published()).toBeNull();
          expect(copy.stored('C1', 'Inputs')).toMatchObject({ stored: expected(lastDay) });
          expect(copy.stored('A3')).toMatchObject({
            text: 'SUMPRODUCT(B1:B2,C1:C2)',
            stored: expected(pay),
          });
          expect(copy.run({ kind: 'rebuild' }).diagnostic).toBeNull();
          expect(copy.read('A3')).toEqual(expected(pay));
        } finally {
          copy.dispose();
        }
      };
      verify(false);
      book.edit('A1', { type: 'number', value: 7 });
      verify(true);
      book.undo();
      verify(false);
      book.redo();
      verify(true);
    } finally {
      book.dispose();
    }
  });
}
