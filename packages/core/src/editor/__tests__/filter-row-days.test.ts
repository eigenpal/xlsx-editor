// A new payment in a filtered list whose report adds the total of each day, and not the amounts
// (`filter-row-progress.ts`). Each test does only what the notice says and then reads the total from
// the saved `x:f` texts (`CT_CellFormula`, ECMA-376 Part 1, 18.3.1.40) with its own calculator. The
// filter is `x:autoFilter` (`CT_AutoFilter`, 18.3.1.2). The sums are `SUM` (18.17.7.306), `SUMIF`
// (18.17.7.307) and `SUMIFS` (18.17.7.308).

import { afterEach, describe, expect, test } from 'bun:test';
import {
  days,
  follow,
  insertRow,
  pay,
  placeOf,
  savedValue,
  steps,
  type Cells,
} from './filter-row-days.ts';
import {
  BANK,
  REPORT,
  closeEditors,
  reopen,
  said,
  strip,
  type Editor,
} from './filter-row-editor.ts';

afterEach(closeEditors);

const WHOLE: Cells = { D3: 'SUMIF(A:A,A3,C:C)', D5: 'SUMIF(A:A,A5,C:C)' };
const DAY: Cells = { D3: 'SUM(C2:C3)', D5: 'SUM(C4:C5)' };
const LAYOUTS: Readonly<Record<string, Cells>> = {
  'a range for each day': DAY,
  'single cells for each day': { D3: 'C2+C3', D5: 'C4+C5' },
  'whole columns with a key': WHOLE,
  'a range with a key': {
    D3: 'SUMIF(A$2:A$5,A3,C$2:C$5)',
    D5: 'SUMIFS(C$2:C$5,A$2:A$5,A5)',
  },
};
const RANGE: Cells = { B2: 'SUM(Bank!D2:D5)' };
const NEW_DAY = '2026-11-30';

const total = (e: Editor) => savedValue(e.v.save()!, 'Report', 'B2');
const undoAll = (e: Editor) => {
  while (e.v.snapshot().canUndo) expect(e.v.undo().ok).toBe(true);
};
/** The payment counts one time, also in the reopened file, and Undo gives the first total again. */
async function countsOnce(e: Editor) {
  expect(said(e.v)).toBeNull();
  expect(total(e)).toBe(1150);
  expect(total(await reopen(e.v))).toBe(1150);
  undoAll(e);
  expect([total(e), steps(e)]).toEqual([150, null]);
}

describe('a payment of a new day', () => {
  test('gets its own total before the report counts it, with a key for each day', async () => {
    const e = await days(WHOLE, RANGE);
    expect(insertRow(e, 2)).toEqual(['Report!B2']);
    expect(said(e.v)).toContain(
      'First fill in Bank!A2, Bank!C2. Then this notice shows how to count the row in Report!B2.'
    );
    pay(e, 2, NEW_DAY);
    // The range of the report takes row 2, but nothing in column D has the amount.
    expect(steps(e)).toMatchObject({
      step: 'fill',
      cells: ['Report!B2'],
      totals: { state: 'missing', own: 'Bank!D2', formula: '=SUMIF(A:A,A2,C:C)' },
    });
    expect(said(e.v)).toContain(
      'nothing there counts row 2 yet. To count it, first enter =SUMIF(A:A,A2,C:C) in Bank!D2.'
    );
    e.enter(BANK, 2, 3, '=SUMIF(A:A,A2,C:C)');
    expect(said(e.v)).toContain(
      'Enter =SUM(Bank!D2:D6) in Report!B2. It counts row 2 once, because of Bank!D2.'
    );
    e.enter(REPORT, 2, 1, '=SUM(Bank!D2:D6)');
    await countsOnce(e);
  });

  test('gets its own total before the report counts it, with a range for each day', async () => {
    const e = await days(DAY, RANGE);
    insertRow(e, 2);
    // The total of the next day comes first, because the report adds it.
    expect(steps(e)).toMatchObject({ cells: ['Bank!D4'], later: ['Report!B2'] });
    expect(said(e.v)).toContain(
      'Bank!D4: if row 2 belongs to this total, such as the same day, enter =SUM(C2:C4). If not, enter =SUM(C3:C4).'
    );
    pay(e, 2, NEW_DAY);
    const texts = follow(e, () => false);
    expect(texts[1]).toContain('To count it, first enter =C2 in Bank!D2.');
    await countsOnce(e);
  });

  test('is still missing when the report gets its formula first, and the notice says so', async () => {
    const e = await days(WHOLE, RANGE);
    insertRow(e, 2);
    e.enter(REPORT, 2, 1, '=SUM(Bank!D2:D6)');
    pay(e, 2, NEW_DAY);
    expect(total(e)).toBe(150);
    expect(steps(e)).toMatchObject({ step: 'check', cells: ['Report!B2'] });
    expect(said(e.v)).toContain(
      'Report!B2 does not count row 2, so its amount is missing. Enter =SUMIF(A:A,A2,C:C) in Bank!D2.'
    );
    follow(e, () => true);
    await countsOnce(e);
  });

  test('can stay out of the report, and then no notice comes back', async () => {
    const e = await days(WHOLE, RANGE);
    insertRow(e, 2);
    pay(e, 2, NEW_DAY);
    expect(said(e.v)).toContain('To leave it out, enter =SUM(Bank!D3:D6) in Report!B2.');
    e.enter(REPORT, 2, 1, '=SUM(Bank!D3:D6)');
    expect([said(e.v), total(e)]).toEqual([null, 150]);
  });

  test('is not counted with the noted text, whose row numbers are old', async () => {
    const e = await days(WHOLE, RANGE);
    insertRow(e, 2);
    pay(e, 2, NEW_DAY);
    e.enter(BANK, 2, 3, '=SUMIF(A:A,A2,C:C)');
    e.enter(REPORT, 2, 1, '=SUM(Bank!D2:D5)');
    expect(steps(e)!.old).toEqual(['Report!B2']);
    expect(said(e.v)).toStartWith('Finish before saving.');
    expect(said(e.v)).not.toContain('A blank cell');
    expect(said(e.v)).toContain('Report!B2 still has the old row numbers.');
    e.enter(REPORT, 2, 1, '=SUM(Bank!D2:D6)');
    await countsOnce(e);
  });

  test('is in a sum of single totals after an insert that nothing refused', async () => {
    const e = await days(WHOLE, { B2: 'Bank!D3+Bank!D5' });
    expect(insertRow(e, 4)).toEqual([]);
    expect(said(e.v)).toBeNull();
    pay(e, 4, '2026-12-05');
    expect(total(e)).toBe(150);
    const texts = follow(e, () => true);
    expect(texts[0]).toContain('Enter =SUMIF(A:A,A4,C:C) in Bank!D4.');
    expect(texts[1]).toContain('Enter =Bank!D3+Bank!D4+Bank!D6 in Report!B2.');
    await countsOnce(e);
  });
});

describe('a payment that two totals count', () => {
  test('is named after two answers with yes, with the formula that leaves it out', async () => {
    const e = await days(DAY, RANGE);
    insertRow(e, 4);
    pay(e, 4, '2026-12-02');
    e.enter(BANK, 3, 3, '=SUM(C2:C4)');
    // The first yes leaves one answer for the other day.
    expect(said(e.v)).toContain('Enter =SUM(C5:C6) in Bank!D6. Bank!D3 already counts row 4.');
    e.enter(BANK, 6, 3, '=SUM(C4:C6)');
    expect(total(e)).toBe(2150);
    expect(said(e.v)).toContain(
      'Row 4 is counted more than once, in Bank!D3, Bank!D6. Keep it in only one of them. To leave it out of Bank!D3, enter =SUM(C2:C3). To leave it out of Bank!D6, enter =SUM(C5:C6).'
    );
    e.enter(BANK, 3, 3, '=SUM(C2:C3)');
    await countsOnce(e);
  });

  test('is named when its date changes to a day that has a total', async () => {
    const e = await days(WHOLE, RANGE);
    insertRow(e, 2);
    pay(e, 2, NEW_DAY);
    follow(e, () => true);
    e.enter(BANK, 2, 0, "'2026-12-01");
    expect(steps(e)!.totals).toMatchObject({ state: 'twice', cells: ['Bank!D2', 'Bank!D4'] });
    follow(e, () => true);
    await countsOnce(e);
  });
});

describe('each place and day of a new payment', () => {
  const REPORTS = ['SUM(Bank!D2:D5)', 'SUM(Bank!D:D)', 'Bank!D3+Bank!D5', 'SUM(Bank!D3,Bank!D5)'];
  for (const [name, layout] of Object.entries(LAYOUTS))
    test.each(REPORTS)(`counts one time: ${name}, %s`, async (B2) => {
      for (const r of [2, 3, 4, 5])
        for (const day of [NEW_DAY, '2026-12-01', '2026-12-02', '2026-12-03']) {
          const e = await days(layout, { B2 });
          insertRow(e, r);
          pay(e, r, day);
          // A clerk who sees a total of the same day says yes.
          follow(e, (cell) => {
            const [sheet, row] = placeOf(e, cell);
            const first = sheet === BANK && (row <= 3 || (row === 4 && r <= 3));
            return day === (first ? '2026-12-01' : '2026-12-02');
          });
          await countsOnce(e);
          closeEditors();
        }
    });
});

describe('a total that the editor cannot follow', () => {
  test.each([
    ['another function', 'SUMPRODUCT((A2:A5=A3)*C2:C5)'],
    // `SUBTOTAL` leaves out the hidden records of the filter (18.17.7.305).
    ['a subtotal', 'SUBTOTAL(9,C2:C3)'],
    ['a name', 'SUM(DayOne)'],
    ['a reference from a text', 'SUM(INDIRECT("C2:C3"))'],
  ])('refuses the row before a cell is cleared: %s', async (_name, D3) => {
    const e = await days({ ...WHOLE, D3 }, RANGE);
    const revision = e.v.snapshot().canUndo;
    expect(e.insert(2).ok).toBe(false);
    const { refusal } = e.v.snapshot();
    expect(refusal).toMatchObject({ unchangeable: 'unclear-total', causeCell: 'Bank!D3' });
    const text = strip(e.v).refusal!;
    expect(text).toContain('The editor cannot check which rows Bank!D3 counts. Nothing changed.');
    expect(text).not.toContain('clear its cell');
    e.go(REPORT, 2, 1);
    expect(said(e.v)).toBe(text);
    expect(e.v.snapshot().canUndo).toBe(revision);
    // A clear against that text gets its formula back before a row goes in.
    e.clear(...placeOf(e, refusal!.about!.name!));
    expect(steps(e)).toMatchObject({ step: 'change', restore: [refusal!.about!.name!] });
    expect(e.insert(2).ok).toBe(false);
    undoAll(e);
    expect(steps(e)).toBeNull();
  });
});

test('a total that no formula adds takes a new row as before', async () => {
  const e = await days({ D3: 'SUBTOTAL(9,C2:C3)' }, { B2: 'SUM(Bank!C1:C5)' });
  expect(insertRow(e, 2)).toEqual(['Bank!D3']);
  expect(steps(e)).toMatchObject({ step: 'fill', cells: ['Bank!D4'] });
  expect(said(e.v)).toContain('=SUBTOTAL(9,C2:C4)');
});

describe('a deleted payment with the total of its day', () => {
  const remove = (e: Editor, r: number) => {
    e.go(BANK, r, 0);
    return e.v.deleteRows().ok;
  };

  test('gives the formula with the key of the record that stays', async () => {
    const e = await days(WHOLE, RANGE);
    expect(remove(e, 3)).toBe(false);
    expect(strip(e.v).refusal).toContain(
      'Enter =SUMIF(A:A,A2,C:C) in Bank!D2, clear Bank!D3, then try again.'
    );
    e.enter(BANK, 2, 3, '=SUMIF(A:A,A2,C:C)');
    e.clear(BANK, 3, 3);
    expect(remove(e, 3)).toBe(true);
    expect(total(e)).toBe(130);
    expect(total(await reopen(e.v))).toBe(130);
    undoAll(e);
    expect(total(e)).toBe(150);
  });

  test('says which row its formula must not name', async () => {
    const e = await days({ D3: 'C2+C3', D5: 'C4+C5' }, RANGE);
    expect(remove(e, 3)).toBe(false);
    expect(strip(e.v).refusal).toContain('but with no reference to row 3.');
    e.enter(BANK, 2, 3, '=C2');
    e.clear(BANK, 3, 3);
    expect(remove(e, 3)).toBe(true);
    expect(total(e)).toBe(130);
  });
});

test('a closed notice about a missing payment stays closed', async () => {
  const e = await days(WHOLE, { B2: 'SUM(Bank!D:D)' });
  expect(e.insert(4).ok).toBe(true);
  pay(e, 4, '2026-12-05');
  expect(steps(e)!.step).toBe('check');
  e.v.dismissRowNotice('insertSteps');
  e.enter(BANK, 4, 1, 'Rent');
  expect(steps(e)).toBeNull();
});
