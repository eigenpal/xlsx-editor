/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The totals of one set of cells are the same number in each function that adds them, so a cell
// that compares two of them with `=` shows no false difference. ECMA-376 Part 1, 18.17.2.2,
// 18.17.7.18, 18.17.7.77, 18.17.7.100, 18.17.7.306, 18.17.7.307, 18.17.7.309 and 18.17.7.310.
import { expect, test } from 'bun:test';
import type { FixtureSheet } from '../../../../../scripts/fixtures/builder.ts';
import { c, check, f, manual, row, session } from './writer-functions';

/** Amounts in B below the label `Amt`, a key in A, and criteria for each record in D1:D2. */
function amounts(list: readonly number[]): FixtureSheet[] {
  return [
    {
      name: 'Inputs',
      rows:
        row(1, [c('A1', 'Key'), c('B1', 'Amt'), c('D1', 'Key')]) +
        list
          .map((v, i) => {
            const r = i + 2;
            return row(r, [
              c('A' + r, 'x'),
              c('B' + r, v),
              c('C' + r, 1),
              ...(r === 2 ? [c('D2', '=x')] : []),
            ]);
          })
          .join(''),
    },
  ];
}

const three = amounts([10.1, 20.2, 0.7]);
// Each addition rounds: 10.1 + 20.2 is 30.299999999999997 as a double.
const sum = 30.999999999999996;

test('DSUM adds decimal amounts as SUM does', () => {
  check('SUM(Inputs!B2:B4)', sum, three);
  check('Inputs!B2+Inputs!B3+Inputs!B4', sum, three);
  check('DSUM(Inputs!A1:B4,"Amt",Inputs!D1:D2)', sum, three);
  check('IF(SUM(Inputs!B2:B4)=DSUM(Inputs!A1:B4,"Amt",Inputs!D1:D2),"OK","CHECK")', 'OK', three);
});

test('DSUM adds decimal amounts as SUMIF does', () => {
  check('SUMIF(Inputs!A2:A4,"=x",Inputs!B2:B4)', sum, three);
  check(
    'IF(SUMIF(Inputs!A2:A4,"=x",Inputs!B2:B4)=DSUM(Inputs!A1:B4,"Amt",Inputs!D1:D2),"OK","CHECK")',
    'OK',
    three
  );
});

test('SUMPRODUCT of one range adds decimal amounts as SUM does', () => {
  check('SUMPRODUCT(Inputs!B2:B4)', sum, three);
  check('SUMPRODUCT(Inputs!B2:B4,Inputs!C2:C4)', sum, three);
  check('IF(SUM(Inputs!B2:B4)=SUMPRODUCT(Inputs!B2:B4),"OK","CHECK")', 'OK', three);
});

test('DAVERAGE divides the same sum as AVERAGE', () => {
  check('AVERAGE(Inputs!B2:B4)', sum / 3, three);
  check('DAVERAGE(Inputs!A1:B4,"Amt",Inputs!D1:D2)', sum / 3, three);
});

test('PERCENTOF divides the same sums as SUM', () => {
  const parts = amounts([10.1, 20.2, 0.7, 3.3, 7.7, 9.1]);
  const quotient = (10.1 + 20.2 + 0.7) / (3.3 + 7.7 + 9.1);
  // The quotient of the two decimal sums, 31 and 20.1, is another double.
  expect(quotient).not.toBe(31 / 20.1);
  check('SUM(Inputs!B2:B4)/SUM(Inputs!B5:B7)', quotient, parts);
  check('_xlfn.PERCENTOF(Inputs!B2:B4,Inputs!B5:B7)', quotient, parts);
  check(
    '_xlfn.PERCENTOF(Inputs!B2:B4,Inputs!B5:B7)=SUM(Inputs!B2:B4)/SUM(Inputs!B5:B7)',
    true,
    parts
  );
});

test('SUMSQ and SUMPRODUCT of a range with itself are equal', () => {
  const squares = 10.1 * 10.1 + 20.2 * 20.2 + 0.7 * 0.7;
  check('SUMSQ(Inputs!B2:B4)', squares, three);
  check('SUMPRODUCT(Inputs!B2:B4,Inputs!B2:B4)', squares, three);
});

test('the totals agree over 40 columns of 20 decimal amounts and a column of products', () => {
  let seed = 7;
  // A fixed sequence of amounts from 0.01 to 999.99 (a linear congruential generator).
  const next = () => {
    seed = (seed * 48271) % 2147483647;
    return ((seed % 99999) + 1) / 100;
  };
  const count = 40;
  const pairs = [
    'SUM(B#)=SUMIF(A2:A21,"=x",B#)',
    'SUM(B#)=SUMIFS(B#,A2:A21,"=x")',
    'SUM(B#)=DSUM(A1:B21,"Amt",F1:F2)',
    'SUM(B#)=SUMPRODUCT(B#)',
    'AVERAGE(B#)=AVERAGEIF(A2:A21,"=x",B#)',
    'AVERAGE(B#)=DAVERAGE(A1:B21,2,F1:F2)',
    'SUM(E#)=SUMPRODUCT(B#,C#,D#)',
    'PRODUCT(B2:D2)=E2',
    'SUMSQ(B#)=SUMPRODUCT(B#,B#)',
    '_xlfn.PERCENTOF(B#,C#)=SUM(B#)/SUM(C#)',
  ];
  let differs = 0;
  const sheets = Array.from({ length: count }, (_, at): FixtureSheet => {
    const list = Array.from({ length: 20 }, () => [next(), next(), next()] as const);
    // The sum rounded once: the 20 amounts are whole cents.
    const cents = list.reduce((total, [v]) => total + Math.round(v * 100), 0) / 100;
    if (cents !== list.reduce((total, [v]) => total + v, 0)) differs += 1;
    return {
      name: 'T' + at,
      rows:
        row(1, [c('A1', 'Key'), c('B1', 'Amt'), c('F1', 'Key')]) +
        list
          .map(([a, b, d], i) => {
            const r = i + 2;
            return row(r, [
              c('A' + r, 'x'),
              c('B' + r, a),
              c('C' + r, b),
              c('D' + r, d),
              f('E' + r, `B${r}*C${r}*D${r}`),
              ...(r === 2 ? [c('F2', '=x')] : []),
            ]);
          })
          .join('') +
        row(
          22,
          pairs.map((text, i) =>
            f(String.fromCharCode(65 + i) + '22', text.replace(/([B-E])#/g, '$12:$121'))
          )
        ),
    };
  });
  // The two ways to round give different numbers for many of these columns.
  expect(differs).toBeGreaterThan(10);
  const book = session(manual(sheets));
  try {
    expect(book.run().diagnostic).toBeNull();
    for (let at = 0; at < count; at += 1)
      pairs.forEach((text, i) =>
        expect([at, text, book.read(String.fromCharCode(65 + i) + '22', 'T' + at)]).toEqual([
          at,
          text,
          { kind: 'boolean', value: true },
        ])
      );
  } finally {
    book.dispose();
  }
});
