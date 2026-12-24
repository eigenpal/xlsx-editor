// A payment that leaves the total of its day because its date changes, in a workbook that the user
// saved and opened again (`filter-row-changed.ts`). A file keeps no note about new rows, so the
// change itself must give the notice. Each test reads the amounts from the saved `x:f` texts
// (`CT_CellFormula`, ECMA-376 Part 1, 18.3.1.40) with its own calculator (`filter-row-days.ts`). The
// filter is `x:autoFilter` (`CT_AutoFilter`, 18.3.1.2). The sums are `SUM` (18.17.7.306), `SUMIF`
// (18.17.7.307) and `SUMIFS` (18.17.7.308).

import { afterEach, describe, expect, test } from 'bun:test';
import { opened, receipt, ManualScheduler } from '../connection/__tests__/harness.ts';
import { connectEditor, type ClientMessage } from '../index.ts';
import { days, follow, insertRow, pay, savedValue, steps, type Cells } from './filter-row-days.ts';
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
const RANGE: Cells = { B2: 'SUM(Bank!D2:D5)' };
const [ONE, TWO] = ['2026-12-01', '2026-12-02'];
const NEW_DAY = '2026-11-30';

const total = (e: Editor, ref = 'B2') => savedValue(e.v.save()!, 'Report', ref);
const date = (e: Editor, r: number, day: string) => e.enter(BANK, r, 0, `'${day}`);
/** A payment of 1000 in the new row 2, with each step done, in the saved and reopened workbook. */
async function paid(day = ONE, totals = WHOLE, report = RANGE): Promise<Editor> {
  const e = await days(totals, report);
  insertRow(e, 2);
  pay(e, 2, day);
  follow(e, () => true);
  expect(total(e)).toBe(1150);
  const next = await reopen(e.v);
  expect(steps(next)).toBeNull();
  return next;
}
const MISSING = {
  step: 'check',
  row: 2,
  changed: true,
  cells: ['Report!B2'],
  totals: { state: 'missing', own: 'Bank!D2', formula: '=SUMIF(A:A,A2,C:C)' },
};

describe('a payment of a listed day that gets a day with no total', () => {
  test('gives the formula that counts it again, and Undo ends the notice', async () => {
    const e = await paid();
    date(e, 2, NEW_DAY);
    expect(total(e)).toBe(150);
    expect(steps(e)).toMatchObject(MISSING);
    expect(said(e.v)).toBe(
      'On sheet Bank, a changed value, such as a date, affects how the totals count row 2. Report!B2 does not count row 2, so its amount is missing. Enter =SUMIF(A:A,A2,C:C) in Bank!D2. Finish before you close the workbook: a saved file does not keep these steps.'
    );
    const notice = strip(e.v).on.find((n) => n.id === 'insertSteps')!;
    expect(notice.brief).toBe('A total has the wrong amount for row 2.');
    expect(notice.close!.label).toBe('Close the steps for row 2');
    for (let k = 0; k < 2; k += 1) {
      e.v.undo();
      expect([steps(e), total(e)]).toEqual([null, 1150]);
      e.v.redo();
      expect(steps(e)).toMatchObject(MISSING);
    }
    // No formula changes on its own.
    expect(savedValue(e.v.save()!, 'Bank', 'D2')).toBeUndefined();
    follow(e, () => true);
    expect([steps(e), total(e)]).toEqual([null, 1150]);
    expect(total(await reopen(e.v))).toBe(1150);
  });

  test('gives no notice for another listed day, and none after a correction', async () => {
    const e = await paid();
    date(e, 2, TWO);
    expect([steps(e), total(e)]).toEqual([null, 1150]);
    date(e, 2, NEW_DAY);
    expect(steps(e)).toMatchObject(MISSING);
    date(e, 2, '2026-11-29');
    expect(steps(e)).toMatchObject(MISSING);
    // The amount and the name do not bring the payment back.
    e.enter(BANK, 2, 2, '1200');
    e.enter(BANK, 2, 1, 'Receipt 401');
    expect(steps(e)).toMatchObject(MISSING);
    e.enter(BANK, 2, 2, '1000');
    date(e, 2, ONE);
    expect([steps(e), total(e)]).toEqual([null, 1150]);
    e.enter(BANK, 5, 1, 'Rent');
    expect(steps(e)).toBeNull();
    date(e, 2, NEW_DAY);
    expect(steps(e)).toMatchObject(MISSING);
  });

  test('ends with its row, and a closed notice comes back only for a new loss', async () => {
    const e = await paid();
    date(e, 2, NEW_DAY);
    e.go(BANK, 2, 0);
    expect(e.v.deleteRows().ok).toBe(true);
    expect([steps(e), total(e)]).toEqual([null, 150]);
    e.v.undo();
    expect(steps(e)).toMatchObject(MISSING);
    e.v.dismissRowNotice('insertSteps');
    expect(steps(e)).toBeNull();
    // It is missing already, so another day with no total is no news.
    date(e, 2, '2026-11-29');
    e.enter(BANK, 2, 1, 'Receipt 401');
    expect(steps(e)).toBeNull();
    date(e, 2, ONE);
    date(e, 2, NEW_DAY);
    expect(steps(e)).toMatchObject(MISSING);
  });

  test('follows each later change, also in the next saved workbook', async () => {
    let e = await paid();
    for (const _ of [1, 2]) {
      date(e, 2, NEW_DAY);
      expect(steps(e)).toMatchObject(MISSING);
      follow(e, () => true);
      e = await reopen(e.v);
      expect([steps(e), total(e)]).toEqual([null, 1150]);
      // Its own total moves with the date, so another new day is right.
      date(e, 2, '2026-11-28');
      expect([steps(e), total(e)]).toEqual([null, 1150]);
      date(e, 2, ONE);
      expect(steps(e)!.totals).toMatchObject({ state: 'twice', cells: ['Bank!D2', 'Bank!D4'] });
      expect(total(e)).toBe(3150 - 1000 + 30);
      follow(e, () => true);
      e = await reopen(e.v);
      expect(total(e)).toBe(1150);
    }
  });

  test('moves with an inserted row above it', async () => {
    const e = await paid(ONE, WHOLE, { B2: 'SUM(Bank!D:D)' });
    date(e, 2, NEW_DAY);
    expect(e.insert(2).ok).toBe(true);
    expect(steps(e)).toMatchObject({ row: 3, totals: { own: 'Bank!D3' } });
  });
});

describe('a payment with the total of its own day that gets a listed day', () => {
  test('is counted twice until one total goes', async () => {
    const e = await paid(NEW_DAY);
    date(e, 2, ONE);
    expect(steps(e)).toMatchObject({
      step: 'check',
      changed: true,
      row: 2,
      totals: { state: 'twice', own: 'Bank!D2', cells: ['Bank!D2', 'Bank!D4'] },
    });
    expect(said(e.v)).toContain('Row 2 is counted more than once, in Bank!D2, Bank!D4.');
    e.v.undo();
    expect([steps(e), total(e)]).toEqual([null, 1150]);
    e.v.redo();
    follow(e, () => true);
    expect([steps(e), total(e)]).toEqual([null, 1150]);
    date(e, 2, NEW_DAY);
    expect(steps(e)).toMatchObject(MISSING);
  });
});

describe('the date of the record with the total of a day', () => {
  test('leaves the other payments of that day, which the notice names', async () => {
    // D3 has the total of the rows 2 and 3.
    const e = await days(WHOLE, RANGE);
    date(e, 3, NEW_DAY);
    expect(total(e)).toBe(140);
    expect(steps(e)).toMatchObject(MISSING);
    follow(e, () => true);
    expect([steps(e), total(e)]).toEqual([null, 150]);
    // Back on the old day, the total of row 3 and the new one both count each payment.
    date(e, 3, ONE);
    expect(steps(e)!.totals).toMatchObject({ state: 'twice', cells: ['Bank!D2', 'Bank!D3'] });
    follow(e, () => true);
    expect([steps(e), total(e)]).toEqual([null, 150]);
  });

  test('counts the payments of another listed day twice', async () => {
    const e = await days(WHOLE, RANGE);
    date(e, 3, TWO);
    const told: number[] = [];
    while (steps(e)) {
      told.push(steps(e)!.row);
      const { totals } = steps(e)!;
      if (totals!.state === 'twice') e.clear(BANK, Number(totals!.own.slice(6)), 3);
      else e.enter(BANK, Number(totals!.own.slice(6)), 3, totals!.formula!);
    }
    expect(told).toEqual([3, 2]);
    expect(total(e)).toBe(150);
  });

  test('asks for the date again when it is cleared, and then for each lost payment', async () => {
    const e = await days(WHOLE, RANGE);
    e.clear(BANK, 3, 0);
    expect(steps(e)).toMatchObject({ row: 3, totals: { state: 'input', cells: ['Bank!A3'] } });
    expect(said(e.v)).toContain('Report!B2 may not count row 3 yet. Fill in Bank!A3.');
    // A cancelled payment has no amount. The other one of its day still needs a total.
    e.clear(BANK, 3, 2);
    expect(steps(e)).toMatchObject({ row: 2, totals: { state: 'input', cells: ['Bank!A3'] } });
    e.enter(BANK, 5, 1, 'Rent');
    date(e, 3, NEW_DAY);
    expect(steps(e)).toMatchObject(MISSING);
    follow(e, () => true);
    expect([steps(e), total(e)]).toEqual([null, 130]);
  });
});

test('a cleared date asks for a date, and the next one is checked', async () => {
  const e = await paid();
  e.clear(BANK, 2, 0);
  expect(steps(e)).toMatchObject({ row: 2, totals: { state: 'input', cells: ['Bank!A2'] } });
  date(e, 2, NEW_DAY);
  expect(steps(e)).toMatchObject(MISSING);
  date(e, 2, ONE);
  expect(steps(e)).toBeNull();
  // Without its amount the row needs no total. An amount gives the notice again.
  e.go(BANK, 2, 0);
  expect(e.v.paste({ text: '\tReceipt 401\t' }).ok).toBe(true);
  expect(steps(e)).toBeNull();
  date(e, 2, NEW_DAY);
  expect(steps(e)).toBeNull();
  e.enter(BANK, 2, 2, '1000');
  expect(steps(e)).toMatchObject(MISSING);
});

test('a paste over the key and the amount gives the notice, and so does a paste of many', async () => {
  const e = await days(WHOLE, RANGE, ['Monday', 'Monday', 'Tuesday', 'Tuesday']);
  e.go(BANK, 2, 0);
  expect(e.v.paste({ text: 'Friday\tReceipt 402\t900' }).ok).toBe(true);
  expect(steps(e)).toMatchObject(MISSING);
  e.v.undo();
  // Row 3 keeps its own total, and row 4 loses the one of Tuesday.
  expect(e.v.paste({ text: 'Tuesday\nFriday\nSunday' }).ok).toBe(true);
  expect(steps(e)).toMatchObject({ row: 4, totals: { own: 'Bank!D4' } });
  follow(e, () => true);
  expect([steps(e), total(e)]).toEqual([null, 150]);
});

describe('each form of a day total', () => {
  test.each([
    ['a range', { D3: 'SUMIF(A$2:A$5,A3,C$2:C$5)', D5: 'SUMIF(A$2:A$5,A5,C$2:C$5)' }],
    ['more conditions', { D3: 'SUMIFS(C:C,A:A,A3)', D5: 'SUMIFS(C:C,A:A,A5)' }],
    ['a sign', { D3: '-SUMIF(A:A,A3,C:C)', D5: '-SUMIF(A:A,A5,C:C)' }],
  ] as const)('gives the notice: %s', async (_name, totals) => {
    const e = await days(totals, RANGE);
    date(e, 2, NEW_DAY);
    expect(steps(e)).toMatchObject({ step: 'check', row: 2, changed: true });
    follow(e, () => true);
    expect(Math.abs(Number(total(e)))).toBe(150);
  });

  test.each([
    ['a range of totals', 'SUM(Bank!D2:D5)'],
    ['a whole column', 'SUM(Bank!D:D)'],
    ['single totals', 'Bank!D3+Bank!D5'],
  ])('and of the report: %s', async (_name, B2) => {
    const e = await days(WHOLE, { B2 });
    date(e, 2, NEW_DAY);
    expect(steps(e)).toMatchObject({ row: 2, totals: { state: 'missing' } });
    follow(e, () => true);
    expect([steps(e), total(e)]).toEqual([null, 150]);
  });
});

describe('a change that says nothing about a total', () => {
  const quiet = (e: Editor) => expect(said(e.v)).toBeNull();

  test('is each other edit of the list and of the report', async () => {
    const e = await paid();
    e.enter(BANK, 2, 2, '900');
    e.enter(BANK, 3, 2, '=5+5');
    e.enter(BANK, 2, 1, 'Fuel');
    e.enter(BANK, 1, 0, 'Day');
    e.enter(REPORT, 5, 0, NEW_DAY);
    date(e, 2, ONE);
    // Below the list there is no record.
    date(e, 9, NEW_DAY);
    expect(steps(e)).toBeNull();
  });

  test('is a new date of a record that no total had before', async () => {
    const e = await days(WHOLE, RANGE, ['2026-10-31', ONE, TWO, TWO]);
    expect(total(e)).toBe(140);
    date(e, 2, NEW_DAY);
    quiet(e);
  });

  test('is a day with no total when no formula adds the totals', async () => {
    for (const report of [
      { B2: 'SUM(Bank!C2:C5)' },
      { B2: 7 },
      // A report of one day.
      { B2: 'Bank!D3' },
    ]) {
      const e = await days(WHOLE, report);
      date(e, 2, NEW_DAY);
      quiet(e);
    }
  });

  test('is a control total that left the record out before', async () => {
    const e = await days(WHOLE, { ...RANGE, B3: 'SUM(Bank!D4:D5)' });
    date(e, 2, NEW_DAY);
    expect(steps(e)!.cells).toEqual(['Report!B2']);
    follow(e, () => true);
    expect([steps(e), total(e), total(e, 'B3')]).toEqual([null, 150, 120]);
    // A range over the row that had it no time before the change.
    const other = await days(WHOLE, { ...RANGE, B3: 'SUM(Bank!D2:D2,Bank!D4:D5)' });
    date(other, 2, NEW_DAY);
    expect(steps(other)!.cells).toEqual(['Report!B2']);
  });

  test('is a total that the editor cannot follow, or a list with no total for a key', async () => {
    for (const totals of [
      { D3: 'SUMPRODUCT((A2:A5=A3)*C2:C5)', D5: 'SUMPRODUCT((A2:A5=A5)*C2:C5)' },
      { ...WHOLE, D5: 'SUBTOTAL(9,C4:C5)' },
      { D3: 'SUM(C2:C3)', D5: 'SUM(C4:C5)' },
      { D2: 'SUM(C$2:C2)', D3: 'SUM(C$2:C3)', D4: 'SUM(C$2:C4)', D5: 'SUM(C$2:C5)' },
    ] as readonly Cells[]) {
      const e = await days(totals, RANGE);
      date(e, 2, NEW_DAY);
      quiet(e);
    }
  });

  test('is a date in a column of numbers that stays a text', async () => {
    const e = await days(WHOLE, RANGE, [46357, 46357, 46358, 46358]);
    date(e, 2, NEW_DAY);
    quiet(e);
    e.v.undo();
    e.enter(BANK, 2, 0, '46356');
    expect(steps(e)).toMatchObject(MISSING);
  });
});

test('a connected editor gives the notice with the receipt of the date', async () => {
  const e = await paid();
  const sent: ClientMessage[] = [];
  const r = connectEditor(e.v, {
    transport: { send: (m) => void sent.push(m) },
    scheduler: new ManualScheduler(),
  });
  if (!r.ok) throw new Error(r.code);
  r.connection.receive(opened(1));
  date(e, 2, NEW_DAY);
  expect(steps(e)).toBeNull();
  const last = sent.filter((m) => m.kind === 'command').at(-1);
  if (last?.kind !== 'command') throw new Error('no command');
  r.connection.receive(receipt(last.requestId, last.baseRevision));
  expect(steps(e)).toMatchObject(MISSING);
});
