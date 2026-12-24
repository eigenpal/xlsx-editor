// The two formulas for a cleared cell after an insert: `closing` leaves out the amount of the new
// row, and `opening` counts it (A1-style references, ECMA-376 Part 1, 18.17.2.3.1).

import { describe, expect, test } from 'bun:test';
import { againForms, changedForms, enterAgain, movedText, omitsRow } from '../insert-formulas.ts';

/** A new row 4, so the 0-based row 3. */
const EDIT = { axis: 'rows', kind: 'insert', at: 3, count: 1 } as const;
/** Column D holds the balances. */
const forms = (text: string, host = 'Report', sheet = 'Bank') =>
  enterAgain(text, host, sheet, EDIT, (_sheet, _row, col) => col === 3);

describe('enterAgain', () => {
  test('gives both ranges next to the new row, and moves the other references', () => {
    expect(forms('SUM(Bank!C$1:C3)')).toEqual({
      closing: 'SUM(Bank!C$1:C3)',
      opening: 'SUM(Bank!C$1:C4)',
    });
    expect(forms('SUM(Bank!C4:C$5)')).toEqual({
      closing: 'SUM(Bank!C5:C$6)',
      opening: 'SUM(Bank!C4:C$6)',
    });
    expect(forms('SUM(Bank!C$2:C3)/SUM(Bank!C$1:C$5)+A9')).toEqual({
      closing: 'SUM(Bank!C$2:C3)/SUM(Bank!C$1:C$6)+A9',
      opening: 'SUM(Bank!C$2:C4)/SUM(Bank!C$1:C$6)+A9',
    });
    // One record, a reversed range, the sheet of the list, and a quoted sheet name.
    expect(forms('SUM(Bank!C3:C3)')?.opening).toBe('SUM(Bank!C3:C4)');
    expect(forms('SUM(Bank!C3:C$1)')?.opening).toBe('SUM(Bank!C4:C$1)');
    expect(forms('SUM(C$1:C3)', 'Bank')?.opening).toBe('SUM(C$1:C4)');
    expect(forms("SUM('Bank 1'!C$1:C3)", 'Report', 'Bank 1')?.opening).toBe("SUM('Bank 1'!C$1:C4)");
  });

  test('gives the link to the balance of the new row, on each side of it', () => {
    const above = { closing: 'Bank!D3', opening: 'Bank!D4', balance: 3 };
    expect(forms('Bank!D3')).toEqual(above);
    expect(forms('Bank!$D$4')).toEqual({ closing: 'Bank!$D$5', opening: 'Bank!$D$4', balance: 3 });
  });

  test('a range that is subtracted from a total with the new row changes the answers', () => {
    // 1150 - 30 counts the new amount, and 1150 - 1030 does not.
    expect(forms('SUM(Bank!C$1:C$5)-SUM(Bank!C$1:C3)')).toEqual({
      opening: 'SUM(Bank!C$1:C$6)-SUM(Bank!C$1:C3)',
      closing: 'SUM(Bank!C$1:C$6)-SUM(Bank!C$1:C4)',
    });
    expect(forms('ROUND(SUM(C$1:C$5)-SUM(C4:C$6),2)', 'Bank')?.opening).toBe(
      'ROUND(SUM(C$1:C$6)-SUM(C5:C$7),2)'
    );
    // Payments from typed cash: the total does not take the new row.
    expect(forms('J$1-SUM(Bank!C$1:C3)')?.opening).toBe('J$1-SUM(Bank!C$1:C4)');
  });

  test('gives nothing when the text leaves a doubt', () => {
    for (const text of [
      'Bank!C3', // an amount, not a balance
      'Bank!D3+Bank!C4',
      'Bank!D3+B9',
      'SUM(Bank!C$1:C3)-SUM(Bank!E$1:E3)',
      'SUM(Bank!C$1:C5)', // the new row goes into it
      'SUM(Bank!C$1:C2)',
      'SUM(Bank!C$1:INDEX(Bank!C:C,3))',
      'SUM(Bank:Report!C$1:C3)',
      'SUM([1]Bank!C$1:C3)',
      'SUM(Bank!C$1:C3)*Rate',
      'SUM(C$1:C3)', // rows of the other sheet
      `SUM(Bank!C$1:C3)${'+1'.repeat(40)}`,
      'D$1-SUM(Bank!C$1:C3)', // the formula in D1 can be a total with the new row
      'SUM(Bank!E$1:E$5)-SUM(Bank!C$1:C3)', // a total of another column
      'SUM(Bank!C$1:C$5)-ROUND(SUM(Bank!C$1:C3),2)',
      'SUM(',
    ])
      expect([text, forms(text)]).toEqual([text, undefined]);
  });

  test('changes both ranges of a conditional sum, and only moves the key of its own row', () => {
    // SUMIF (18.17.7.307) in D3, for a new row 4: the key A3 and both ranges stay above it.
    const day = (text: string, row: number) =>
      enterAgain(text, 'Bank', 'Bank', EDIT, (_sheet, _row, col) => col === 3, row);
    expect(day('SUMIF(A$2:A$3,A3,C$2:C$3)', 2)).toEqual({
      closing: 'SUMIF(A$2:A$3,A3,C$2:C$3)',
      opening: 'SUMIF(A$2:A$4,A3,C$2:C$4)',
    });
    expect(day('SUMIF(A$4:A$5,A5,C$4:C$5)', 4)).toEqual({
      closing: 'SUMIF(A$5:A$6,A6,C$5:C$6)',
      opening: 'SUMIF(A$4:A$6,A6,C$4:C$6)',
    });
    // Two ranges with other rows, and a difference, can need other answers.
    expect(day('SUMIF(A$2:A$3,A3,C$1:C$3)', 2)).toBeUndefined();
    expect(day('SUM(B$2:B3)-SUM(C$2:C3)', 2)).toBeUndefined();
  });
});

describe('againForms', () => {
  const again = (text: string, { row = 0, chain = false, host = 'Report', at = 3 } = {}) =>
    againForms(text, host, 'Bank', { ...EDIT, at }, (_sheet, _row, col) => col === 3, {
      row,
      chain,
    });

  test('gives one formula when the new row went into each range', () => {
    expect(again('SUM(Bank!C2:C5)')).toEqual({
      opening: 'SUM(Bank!C2:C6)',
      old: 'SUM(Bank!C2:C5)',
    });
    expect(again('SUM(Bank!C:C)')).toEqual({ opening: 'SUM(Bank!C:C)' });
    expect(again('SUMIF(A$2:A$5,A3,C$2:C$5)', { host: 'Bank', row: 2 })).toEqual({
      opening: 'SUMIF(A$2:A$6,A3,C$2:C$6)',
      conditional: true,
      old: 'SUMIF(A$2:A$5,A3,C$2:C$5)',
    });
  });

  test('gives a sum of single cells with and without the new row', () => {
    const chain = { chain: true, host: 'Bank' };
    expect(again('C2+C3', chain)).toEqual({ closing: 'C2+C3', opening: 'C2+C3+C4' });
    expect(again('C4+C5', chain)).toEqual({
      closing: 'C5+C6',
      opening: 'C4+C5+C6',
      old: 'C4+C5',
    });
    expect(again('SUM(Bank!C3,Bank!C4)', { chain: true })).toEqual({
      closing: 'SUM(Bank!C3,Bank!C5)',
      opening: 'SUM(Bank!C3,Bank!C4,Bank!C5)',
      old: 'SUM(Bank!C3,Bank!C4)',
    });
  });

  test('gives the noted text with its new row numbers when the new row is in doubt', () => {
    expect(again('Bank!C4')).toEqual({ moved: 'Bank!C5' });
    // The old range leaves out the last record, so it is no answer.
    expect(again('SUM(Bank!C2:C5)-Bank!C4')).toEqual({
      moved: 'SUM(Bank!C2:C6)-Bank!C5',
      old: 'SUM(Bank!C2:C5)-Bank!C4',
    });
    expect(again('D3+C4', { chain: true, host: 'Bank' })).toEqual({ moved: 'D3+C5' });
    expect(again('A1+1')).toEqual({ moved: 'A1+1' });
  });

  test('gives nothing for a text that is too long or that does not move', () => {
    for (const text of ['SUM(Bank:Report!C5)', 'SUM(', `Bank!C5${'+1'.repeat(40)}`])
      expect([text, again(text)]).toEqual([text, undefined]);
    // The old text of a long total is no answer.
    const long = `SUM(Bank!C2:C5)${'+1'.repeat(40)}`;
    expect(again(long)).toEqual({ old: long });
  });

  test('gives a sum with a range, a factor or an empty cell only when the column holds amounts', () => {
    const sum = (text: string, kind?: 'typed' | 'record' | 'group' | 'running', at = 1) =>
      againForms(text, 'Bank', 'Bank', { ...EDIT, at }, (_sheet, row) => row > 1, {
        row: 2,
        chain: true,
        ...(kind && { kindOf: () => kind }),
      });
    const both = { closing: 'F3+SUM(F4:F6)', opening: 'F2+F3+SUM(F4:F6)', old: 'F2+SUM(F3:F5)' };
    expect(sum('F2+SUM(F3:F5)', 'typed')).toEqual(both);
    expect(sum('F2+SUM(F3:F5)', 'record')).toEqual({ ...both, ofTotals: true });
    expect(sum('F2+F3', 'record')?.opening).toBe('F2+F3+F4');
    expect(sum('F2*2+F3*2', 'record')?.opening).toBe('F2*2+F3*2+F4*2');
    expect(sum('$F$2*2', 'record')?.opening).toBe('$F$2*2+$F$3*2');
    // A balance or an unknown column can count the new row already. So can a total with a factor.
    for (const kind of ['running', undefined] as const)
      for (const text of ['F2+SUM(F3:F5)', 'F2+F3', 'F2*2+F3*2'])
        expect([text, sum(text, kind)?.opening]).toEqual([text, undefined]);
    expect(sum('F2*2+F3*2', 'group')?.opening).toBeUndefined();
    expect(sum('F2+SUM(F3:F5)', 'running')).toEqual({ moved: 'F3+SUM(F4:F6)', old: both.old });
    // The new row went into the range.
    expect(sum('F2+SUM(F3:F5)', undefined, 3)).toEqual({
      opening: 'F2+SUM(F3:F6)',
      old: both.old,
    });
  });

  test('changedForms changes each text, or gives none', () => {
    const forms = { closing: 'a', opening: 'b', balance: 3 };
    expect(changedForms(forms, (t) => `=${t}`)).toEqual({
      closing: '=a',
      opening: '=b',
      balance: 3,
    });
    expect(changedForms(forms, (t) => (t === 'a' ? t : undefined))).toBeUndefined();
  });
});

test('movedText moves a formula with a row edit, or gives nothing', () => {
  expect(movedText('SUM(Bank!C$1:C4)', 'Report', 'bank', EDIT)).toBe('SUM(Bank!C$1:C5)');
  expect(movedText('SUM(Bank!C$1:C4)', 'Report', 'Report', EDIT)).toBe('SUM(Bank!C$1:C4)');
  expect(movedText('SUM(Bank:Report!C4)', 'Report', 'Bank', EDIT)).toBeUndefined();
  expect(movedText(undefined, 'Report', 'Bank', EDIT)).toBeUndefined();
});

test('omitsRow is true only for a text that surely takes no cell of the row', () => {
  const omits = (text: string, host = 'Bank') => omitsRow(text, host, 'Bank', 1);
  expect(omits('F3+SUM(F4:F6)')).toBe(true);
  expect(omits('F2+C2', 'Report')).toBe(true);
  for (const text of ['F2+F3', 'SUM(F1:F4)', 'SUM(F:F)', 'F3+Rate', 'INDEX(F:F,3):F5', 'SUM('])
    expect([text, omits(text)]).toEqual([text, false]);
});
