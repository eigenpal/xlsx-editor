// How often a total counts a new row (`filter-row-counts.ts`): `SUM` (ECMA-376 Part 1, 18.17.7.306)
// and `SUMIF` (18.17.7.307) over the cells of a filtered list (`CT_AutoFilter`, 18.3.1.2).

import { afterEach, describe, expect, test } from 'bun:test';
import { sheetByName, workbookIndex, xmlPartOf } from '../../store/index.ts';
import { keysMatch } from '../../store/structure/typed-keys.ts';
import { countRow, ownTotal, totalBlocker, totalColumn } from '../filter-row-counts.ts';
import { days, type Cells } from './filter-row-days.ts';
import { closeEditors, packageOf } from './filter-row-editor.ts';

afterEach(closeEditors);

const D = 3;
/** The list A1:D5 of `Bank` with `totals`, and what the text of `Report!B2` says about it. */
async function list(
  totals: Cells,
  report = 'SUM(Bank!D2:D5)',
  keys?: readonly (string | number)[]
) {
  const { v } = await days(totals, { B2: report }, keys);
  const pkg = packageOf(v.save()!);
  const part = xmlPartOf(pkg, sheetByName(workbookIndex(pkg)!, 'Bank')!.partName)!;
  const own = { pkg, part, name: 'Bank', range: [0, 0, 4, 3] as const };
  const at = { text: report, host: 'Report', row: 1, col: 1 };
  const column = totalColumn(own, D);
  return {
    column,
    /** The times that the report counts the 0-based row. */
    times: (row: number) => countRow(own, row, D, column, [at]).texts[0],
    own: (row: number) => ownTotal(own, row, D, column),
    blocker: (row: number) => totalBlocker(own, at, row)?.('Bank'),
  };
}

describe('countRow', () => {
  test('follows a report through the totals of the days to the amount', async () => {
    for (const [totals, times] of [
      [{ D3: 'SUM(C2:C3)', D5: 'SUM(C4:C5)' }, [1, 1, 1, 1]],
      [{ D3: 'SUM(C2:C3)' }, [1, 1, 0, 0]],
      [{ D3: 'SUM(C2:C4)', D5: 'SUM(C4:C5)' }, [1, 1, 2, 1]],
      [{ D3: 'SUMIF(A:A,A3,C:C)', D5: 'SUMIF(A:A,A5,C:C)' }, [1, 1, 1, 1]],
      [{ D3: 'SUMIF(A:A,A3,C:C)' }, [1, 1, 0, 0]],
    ] as const) {
      const own = await list(totals);
      expect(own.column.kind).toBe('group');
      expect([1, 2, 3, 4].map(own.times)).toEqual([...times]);
    }
  });

  test('gives no number when a text or a key leaves a doubt', async () => {
    for (const D3 of ['SUBTOTAL(9,C2:C3)', 'SUM(C2:C3)*2', 'SUM(INDIRECT("C2:C3"))'])
      expect((await list({ D3 })).times(1)).toBeUndefined();
    // The key of row 2 is a formula, and no formula is evaluated.
    const keys = ['=A3', '2026-12-01', '2026-12-02', '2026-12-02'];
    expect((await list({ D3: 'SUMIF(A:A,A3,C:C)' }, undefined, keys)).times(1)).toBeUndefined();
  });
});

describe('totalColumn', () => {
  test('tells a total of other records from a value of each record and from a balance', async () => {
    const kindOf = async (totals: Cells) => (await list(totals)).column.kind;
    expect(await kindOf({ D3: 7 })).toBe('typed');
    expect(await kindOf({ D2: 'C2*0.2', D3: 'C3*0.2' })).toBe('record');
    expect(await kindOf({ D2: 'C2', D3: 'D2+C3' })).toBe('running');
    expect(await kindOf({ D2: 'SUM(C$1:C2)', D3: 'SUM(C$1:C3)' })).toBe('running');
    expect(await kindOf({ D3: 'C2+C3' })).toBe('group');
  });
});

describe('ownTotal', () => {
  test('is the formula that counts the row one time', async () => {
    expect((await list({ D3: 'SUM(C2:C3)' })).own(3)).toBe('C4');
    expect((await list({ D3: 'SUMIF(A:A,A3,C:C)' })).own(3)).toBe('SUMIF(A:A,A4,C:C)');
    expect((await list({ D2: 'C2*0.2' })).own(3)).toBe('C4*0.2');
  });
});

describe('totalBlocker', () => {
  test('names the total that the editor cannot follow, only when the report reads it', async () => {
    const D3 = 'SUBTOTAL(9,C2:C3)';
    expect((await list({ D3 })).blocker(1)).toEqual({
      unchangeable: 'unclear-total',
      causeCell: 'Bank!D3',
    });
    expect((await list({ D3 }, 'SUM(Bank!C2:C5)')).blocker(1)).toBeUndefined();
    expect((await list({ D3: 'SUM(C2:C3)' })).blocker(1)).toBeUndefined();
    expect((await list({ D3: 'SUM(C2:C3)' }, 'SUM(Bank!D2:D5)*2')).blocker(1)).toEqual({
      unchangeable: 'unclear-total',
      causeCell: 'Report!B2',
    });
  });
});

test('keysMatch says yes or no only when each usual comparison agrees', () => {
  expect(keysMatch(46357, 46357)).toBe(true);
  expect(keysMatch(46357, 46358)).toBe(false);
  expect(keysMatch('2026-12-01', '2026-12-01')).toBe(true);
  expect(keysMatch('2026-12-01', '2026-11-30')).toBe(false);
  expect(keysMatch('Rent', 'Food')).toBe(false);
  // Another case, another shape of a date, and a number beside a text.
  expect(keysMatch('Rent', 'RENT')).toBeUndefined();
  expect(keysMatch('2026-12-01', '1.12.2026')).toBeUndefined();
  expect(keysMatch(1, '1')).toBeUndefined();
});
