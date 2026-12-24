// A deleted record of a worksheet filter (`x:autoFilter`, `CT_AutoFilter`, ECMA-376 Part 1, 18.3.1.2)
// that holds the total for a key, such as the payments of one day: `SUMIF` (18.17.7.307), `SUMIFS`
// (18.17.7.308), and `SUMPRODUCT` (18.17.7.309). Such a formula names the whole list and takes only
// some of it, and a share names it only as a divisor. So the same range in another record is no proof
// that the payments of the deleted record are still in the grand total.

import { describe, expect, test } from 'bun:test';
import type { XlsxPackage } from '../package/package.ts';
import { formulaOf, op } from './structure-helpers.ts';
import { AMOUNTS, book, label, valueOf, type Cells } from './structure-filter-helpers.ts';

const DAYS: Cells = { A2: 1, A3: 1, A4: 2, A5: 2 };
const TOTAL = 'SUM(Bank!D2:D5)';
const OK = ['ok', 'ok', 'ok', 'ok'];
const D3 = 'Report!B2 < Bank!D3';
const D5 = 'Report!B2 < Bank!D5';

/** The outcome of a delete of each of the rows 2 to 5: the reader and the cause, or `ok`. */
const outcomes = (bank: Cells, total = TOTAL) =>
  [2, 3, 4, 5].map((at) => {
    const store = book({ ...AMOUNTS, ...DAYS, ...bank }, { B2: total });
    const before = store.package;
    const r = store.transact([op('deleteRows', 'Bank', at)]);
    if (r.ok) return 'ok';
    expect(store.package).toBe(before);
    expect(r.rejection.code).toBe('filter-record-used');
    return [r.rejection.about?.name, r.rejection.causeCell].filter(Boolean).join(' < ');
  });
/** The formula in the last record of each day, or in each record. */
const last = (text: (r: number) => string): Cells => ({ D3: text(3), D5: text(5) });
const filled = (text: (r: number) => string): Cells => ({
  D2: text(2),
  D4: text(4),
  ...last(text),
});

/** `SUM(Bank!D2:D5)` with a `SUMIF` in some records, from the formulas of the package. */
function totalOf(pkg: XlsxPackage): number {
  const [, end] = /^SUM\(Bank!D2:D(\d)\)$/.exec(formulaOf(pkg, 'Report', 'B2')!)!;
  const rows = Array.from({ length: Number(end) - 1 }, (_, k) => k + 2);
  return rows.reduce((total, r) => {
    const text = formulaOf(pkg, 'Bank', `D${r}`);
    if (text === undefined) return total;
    const [, key] = /^SUMIF\(A\$2:A\$\d,A(\d),C\$2:C\$\d\)$/.exec(text)!;
    const day = valueOf(pkg, 'Bank', `A${key}`);
    const own = rows.filter((k) => valueOf(pkg, 'Bank', `A${k}`) === day);
    return own.reduce((sum, k) => sum + valueOf(pkg, 'Bank', `C${k}`), total);
  }, 0);
}

const byKey: [string, (r: number) => string][] = [
  ['SUMIF', (r) => `SUMIF(A$2:A$5,A${r},C$2:C$5)`],
  ['SUMIF with relative rows', (r) => `SUMIF(A2:A5,A${r},C2:C5)`],
  ['SUMIF of whole columns', (r) => `SUMIF(A:A,A${r},C:C)`],
  ['SUMIF with an operator', (r) => `SUMIF(A$2:A$5,"="&A${r},C$2:C$5)`],
  ['SUMIFS', (r) => `SUMIFS(C$2:C$5,A$2:A$5,A${r})`],
  ['SUMIFS of whole columns', (r) => `SUMIFS(C:C,A:A,A${r},C:C,">0")`],
  ['SUMPRODUCT', (r) => `SUMPRODUCT((A$2:A$5=A${r})*C$2:C$5)`],
  ['a rounded SUMIF', (r) => `ROUND(SUMIF(A$2:A$5,A${r},C$2:C$5),2)`],
  ['a SUMIF for a record with an amount', (r) => `IF(C${r}="","",SUMIF(A$2:A$5,A${r},C$2:C$5))`],
];

describe('a total for the key of its record', () => {
  test.each(byKey)('%s goes with the last record of the key', (_name, text) => {
    expect(outcomes(last(text))).toEqual(['ok', D3, 'ok', D5]);
    for (const total of [
      'SUM(Bank!D:D)',
      'SUBTOTAL(9,Bank!D2:D5)',
      'SUMIF(Bank!A2:A5,">0",Bank!D2:D5)',
    ])
      expect(outcomes(last(text), total)).toEqual(['ok', D3, 'ok', D5]);
  });

  test.each(byKey)('%s stays in the other records when each one holds it', (_name, text) => {
    expect(outcomes(filled(text), 'MAX(Bank!D2:D5)')).toEqual(OK);
  });

  test('goes with a record that is the only one with its key', () => {
    const text = (r: number) => `SUMIF(A$2:A$5,A${r},C$2:C$5)`;
    expect(outcomes({ ...filled(text), A2: 1, A3: 2, A4: 3, A5: 4 })).toEqual(OK);
    const names = {
      A2: label('Rent'),
      A3: label('Food'),
      A4: label('Week 1'),
      A5: label('Week 2'),
    };
    expect(outcomes({ ...filled(text), ...names })).toEqual(OK);
  });

  test('stays when two keys can be the same for the formula', () => {
    // Only the last record of each pair has a total.
    const text = (r: number) => `SUMIF(A$2:A$5,A${r},C$2:C$5)`;
    for (const [a, b] of [
      ['Rent', 'RENT '],
      ['Café', 'CAFE'],
      ['Jan 5', 'January 5'],
      ['Re*', 'Rent'],
    ] as const)
      expect(outcomes({ ...last(text), A2: label(a), A3: label(b) }).slice(0, 2)).toEqual([
        'ok',
        D3,
      ]);
    // The file does not say what a formula gives after an edit.
    expect(outcomes({ ...last(text), A2: 'A9' })[1]).toBe(D3);
  });

  test('through another column of its record, and less another range', () => {
    const chain = { ...last((r) => `E${r}`), E3: 'SUMIF(A$2:A$5,A3,C$2:C$5)' };
    expect(outcomes({ ...chain, E5: 'SUMIF(A$2:A$5,A5,C$2:C$5)' })).toEqual(['ok', D3, 'ok', D5]);
  });

  test('a delete after the move of the total leaves the other payments', () => {
    // The refusal names Bank!D3, so the user puts that total in the other record of the day.
    const text = (r: number) => `SUMIF(A$2:A$5,A${r},C$2:C$5)`;
    const store = book({ ...AMOUNTS, ...DAYS, D2: text(2), D5: text(5) }, { B2: TOTAL });
    expect(totalOf(store.package)).toBe(150);
    expect(store.transact([op('deleteRows', 'Bank', 3)]).ok).toBe(true);
    expect(totalOf(store.package)).toBe(130);
    expect(store.undo().ok).toBe(true);
    expect(totalOf(store.package)).toBe(150);
  });

  test('that names only the first cell of the payments has their shape', () => {
    // The range of the payments starts at C2 and has the size of the key range (18.17.7.307).
    const text = (r: number) => `SUMIF(A$2:A$5,A${r},C$2)`;
    expect(outcomes(last(text)).slice(1)).toEqual([D3, 'ok', D5]);
    expect(outcomes(filled(text), 'MAX(Bank!D2:D5)').slice(1)).toEqual(['ok', 'ok', 'ok']);
  });
});

describe('a formula that names the payments of a group and does not hold them', () => {
  const sum = { D3: 'SUM(C2:C3)' };
  test.each<[string, string]>([
    ['a total for another key', 'SUMIF(A$2:A$5,A5,C$2:C$5)'],
    ['a share', 'C5/SUM(C$2:C$5)'],
    ['a share of a rounded total', 'ROUND(C5/SUM(C$2:C$5),2)'],
    ['a condition', 'IF(SUM(C$2:C$5)>0,C5,0)'],
    ['a count', 'COUNT(C$2:C$5)*C5'],
    ['a lookup', 'INDEX(C$2:C$5,4)'],
    ['a total less the same payments', 'SUM(C$2:C$5)-SUM(C$2:C$3)'],
    ['the largest payment', 'MAX(C$2:C$5)'],
  ])('%s is no proof', (_name, D5text) => {
    expect(outcomes({ ...sum, D5: D5text })[1]).toBe(D3);
  });

  test('but a total of all the payments holds them', () => {
    for (const D5text of ['SUM(C$2:C$5)', 'ROUND(SUM(C$1:C5),2)', 'C5+SUM(C$2:C$4)'])
      expect(outcomes({ ...sum, D5: D5text })[1]).toBe('ok');
  });

  test('a copy that adds a range and subtracts most of it again is no proof', () => {
    // D2 holds only C2: the payments from C2, less the ones from C3.
    const bank = {
      D2: 'SUM(C$2:C$5)-SUM(C$3:C$5)',
      D4: 'SUM(C$1:C4)-SUM(C$1:C2)',
      D5: 'SUM(C$1:C5)-SUM(C$1:C4)',
    };
    expect(outcomes(bank)).toEqual(['ok', 'ok', 'Report!B2 < Bank!D4', 'ok']);
    // A window less its first rows is the total of a day too.
    expect(outcomes({ D3: 'SUM(C2:C3)', D5: 'SUM(C2:C5)-SUM(C2:C3)' })[3]).toBe(D5);
  });

  test('a filled share, balance, or net amount goes with its record', () => {
    for (const text of [
      (r: number) => `C${r}/SUM(C$2:C$5)`,
      (r: number) => `SUM(C$1:C$5)-SUM(C$1:C${r})+C${r}`,
      (r: number) => `SUM(C$1:C${r})-SUM(C$1:C${r - 1})`,
      (r: number) => `IF(C${r}="","",SUM(C$1:C${r}))`,
    ])
      expect(outcomes(filled(text), 'MAX(Bank!D2:D5)').slice(1, 3)).toEqual(['ok', 'ok']);
  });
});
