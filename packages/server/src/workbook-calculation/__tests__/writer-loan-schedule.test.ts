/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ECMA-376 Part 1, 18.3.1.40 (x:f, CT_CellFormula), 18.3.1.96 (x:v, ST_Xstring),
// 18.17.7.72 (CUMIPMT), 18.17.7.73 (CUMPRINC), 18.17.7.172 (IPMT), 18.17.7.173
// (IRR), 18.17.7.236 (NPV), 18.17.7.253 (PMT), 18.17.7.256 (PPMT), 18.17.7.278
// (ROUND) and 18.17.7.306 (SUM).
import { expect, test } from 'bun:test';
import { c, expected, f, manual, row, session } from './writer-functions';

const months = Array.from({ length: 12 }, (_, i) => i + 1);

function loan() {
  const rows = months.map((month) => {
    const r = month + 5;
    return row(r, [
      c('A' + r, month),
      f('B' + r, '$E$2'),
      f('C' + r, `-IPMT($D$2,A${r},$C$2,$A$2)`),
      f('D' + r, `-PPMT($D$2,A${r},$C$2,$A$2)`),
      f('E' + r, `ROUND(E${r - 1}-D${r},10)`),
    ]);
  });
  return manual([
    {
      name: 'Result',
      rows: [
        row(2, [
          c('A2', 12000),
          c('B2', 0.06),
          c('C2', 12),
          f('D2', 'B2/12'),
          f('E2', '-PMT(D2,C2,A2)'),
        ]),
        row(5, [f('B5', '-A2'), f('E5', 'A2')]),
        ...rows,
        row(18, [
          f('B18', 'SUM(B6:B17)'),
          f('C18', 'SUM(C6:C17)'),
          f('D18', 'SUM(D6:D17)'),
          f('E18', 'ROUND(E17,2)'),
        ]),
        row(19, [f('C19', '-CUMIPMT(D2,C2,A2,1,C2,0)'), f('D19', '-CUMPRINC(D2,C2,A2,1,C2,0)')]),
        row(20, [f('B20', 'IRR(B5:B17)'), f('D20', 'NPV(D2,B6:B17)'), f('E20', 'ROUND(D20-A2,2)')]),
      ].join(''),
    },
  ]);
}

// Discount each payment to the opening date, then work forward from the
// initial balance. Compare both calculations to the individual payments.
function schedule(amount: number, annualRate: number) {
  const rate = annualRate / 12;
  const discount = months.reduce((total, month) => total + 1 / (1 + rate) ** month, 0);
  const payment = amount / discount;
  const interest = payment * 12 - amount;
  const values: Record<string, number> = {
    D2: rate,
    E2: payment,
    B5: -amount,
    E5: amount,
    B18: payment * 12,
    C18: interest,
    D18: amount,
    E18: 0,
    C19: interest,
    D19: amount,
    B20: rate,
    D20: amount,
    E20: 0,
  };
  let balance = amount;
  for (const month of months) {
    const part = balance * rate;
    const r = month + 5;
    values['B' + r] = payment;
    values['C' + r] = part;
    values['D' + r] = payment - part;
    balance -= payment - part;
    values['E' + r] = balance;
  }
  return values;
}

test('a loan keeps its monthly payments, interest and principal across edits and saved copies', () => {
  const book = session(loan());
  try {
    const verify = (amount: number, rate: number) => {
      expect(book.run().diagnostic).toBeNull();
      const saved = book.save();
      expect(saved.incomplete).toBe(false);
      const copy = session(saved.bytes);
      try {
        expect(copy.ledger.published()).toBeNull();
        expect(copy.stored('A2')).toEqual(expected(amount));
        expect(copy.stored('B2')).toEqual(expected(rate));
        for (const [ref, want] of Object.entries(schedule(amount, rate))) {
          const result = book.read(ref);
          if (result.kind !== 'number') throw Error(ref + ' returned ' + result.kind);
          expect(result.value).toBeCloseTo(want, 8);
          const origin = book.stored(ref);
          if (origin.kind !== 'formula') throw Error('Missing formula in ' + ref);
          expect(copy.stored(ref)).toMatchObject({
            kind: 'formula',
            text: origin.text,
            stored: result,
          });
        }
        expect(copy.run({ kind: 'rebuild' }).diagnostic).toBeNull();
        expect(copy.read('E18')).toEqual(expected(0));
        expect(copy.read('E20')).toEqual(expected(0));
      } finally {
        copy.dispose();
      }
    };
    verify(12000, 0.06);
    book.edit('B2', { type: 'number', value: 0.075 }, 'Result');
    verify(12000, 0.075);
    book.edit('A2', { type: 'number', value: 15000 }, 'Result');
    verify(15000, 0.075);
    book.undo();
    verify(12000, 0.075);
    book.undo();
    verify(12000, 0.06);
    book.redo();
    verify(12000, 0.075);
    book.redo();
    verify(15000, 0.075);
  } finally {
    book.dispose();
  }
});
