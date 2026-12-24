/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ECMA-376 Part 1, 18.17.2.4 and 18.17.2.7. The local calls here are
// extensions. Each feeds a scalar formula. Check x:f (CT_CellFormula,
// 18.3.1.40) and x:v (ST_Xstring, 18.3.1.96) in the saved copy.
import { expect, test } from 'bun:test';
import { inputs, isolate, open, verify } from './expensive-inputs';
import { c } from './writer-functions';

for (const count of [20, 32_000]) {
  const group = 'Inputs!A1:A' + count;
  const amount = 'Inputs!B1:B' + count;
  for (const [subject, formula, value] of [
    ['GROUPBY', `INDEX(GROUPBY(${group},${amount},SUM,0,0),1,2)`, count * 3],
    ['PIVOTBY', `INDEX(PIVOTBY(${group},${group},${amount},SUM,0,0,,0),2,2)`, count * 3],
    ['MAP', `SUM(MAP(${amount},LAMBDA(price,price*2+1)))`, count * 7],
    ['BYROW', `SUM(BYROW(${amount},LAMBDA(line,line*2)))`, count * 6],
    ['BYCOL', `SUM(BYCOL(${amount},LAMBDA(col,SUM(col)*2)))`, count * 6],
    ['MAKEARRAY', `SUM(MAKEARRAY(${count},1,LAMBDA(i,j,i+j)))`, (count * (count + 3)) / 2],
    ['SCAN', `SUM(SCAN(0,${amount},LAMBDA(total,x,total+x)))`, (3 * count * (count + 1)) / 2],
    ['REDUCE', `REDUCE(0,${amount},LAMBDA(total,x,total+x))`, count * 3],
  ] as const) {
    test(`${subject} on ${count} amounts keeps unrelated totals and their saved results`, () => {
      const calculated = isolate({
        data: inputs(count, (i) => [c('A' + i, 1), c('B' + i, 3)]),
        formulas: [formula],
        value: () => value,
        subject,
      });
      // BYCOL invokes its callback only once for this single column.
      expect(calculated).toBe(count === 20 || subject === 'BYCOL' ? 1 : 0);
    }, 30_000);
  }
}

test('changing the chosen range recovers a total and undo reports the limit again', () => {
  const chosen = {
    data: inputs(32_000, (i) => [c('A' + i, 1), c('B' + i, 3)]),
    formulas: [
      'IF(Inputs!D1=4,INDEX(GROUPBY(Inputs!A1:A32000,Inputs!B1:B32000,SUM,0,0),1,2),INDEX(GROUPBY(Inputs!A1:A5,Inputs!B1:B5,SUM,0,0),1,2))',
    ],
    value: () => 15,
    subject: 'GROUPBY',
  };
  const book = open(chosen);
  try {
    book.run();
    expect(verify(book, chosen)).toBe(0);
    book.edit('D1', { type: 'number', value: 10 });
    book.run();
    expect(verify(book, chosen, 21)).toBe(1);
    book.undo();
    book.run();
    expect(verify(book, chosen)).toBe(0);
    book.redo();
    book.run();
    expect(verify(book, chosen, 21)).toBe(1);
  } finally {
    book.dispose();
  }
}, 30_000);
