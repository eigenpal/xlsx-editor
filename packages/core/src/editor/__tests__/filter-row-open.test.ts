// A second row edit of a filtered list (`x:autoFilter`, `CT_AutoFilter`, ECMA-376 Part 1, 18.3.1.2)
// while the formula that was cleared for a new record is still missing (`filter-row-guard.ts`). The
// store has no formula to check then, so the editor refuses the edit. Each accepted path is checked
// by the total that the saved workbook gives.

import { afterEach, describe, expect, test } from 'bun:test';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import {
  BANK,
  REPORT,
  book,
  closeEditors,
  mount,
  open,
  reopen,
  said,
  saved,
  strip,
  type Cells,
  type Editor,
} from './filter-row-editor.ts';

afterEach(closeEditors);

const MISSING = (cell: string) =>
  `The rows were not changed: the formula in ${cell} was cleared for a new row and is still missing. Enter the formula that the steps give. If you no longer need it, enter a text.`;
const TOTAL: Cells = { B1: 'SUM(Bank!C2:C5)' };
const steps = (e: Editor) => e.v.snapshot().insertSteps;
const code = (e: Editor) => e.v.snapshot().refusal?.code ?? null;
const refsOf = (cell: string) => [Number(/\d+/.exec(cell)![0]), cell.charCodeAt(0) - 65] as const;

/** Refuse a row above row `r`, clear the named cell of Report, and insert the row. */
const first = (e: Editor, r: number, cell: string) => {
  expect(e.insert(r).ok).toBe(false);
  expect(e.v.snapshot().refusal?.about?.name).toBe(`Report!${cell}`);
  e.clear(REPORT, ...refsOf(cell));
  expect(e.insert(r).ok).toBe(true);
};
/** The insert that must wait, which changes nothing. */
const waits = (e: Editor, r: number, cell: string) => {
  const { revision } = e.v.snapshot();
  expect(e.insert(r).ok).toBe(false);
  expect([code(e), strip(e.v).refusal]).toEqual([
    'filter-formula-missing',
    MISSING(`Report!${cell}`),
  ]);
  expect(e.v.snapshot().revision).toBe(revision);
};
const deletes = (e: Editor, r: number) => {
  e.go(BANK, r, 0);
  return e.v.deleteRows().ok;
};

describe('two new payments', () => {
  test('are both in the total, and the second waits for the formula', async () => {
    const e = await open(TOTAL);
    first(e, 2, 'B1');
    e.enter(BANK, 2, 2, '1000');
    waits(e, 2, 'B1');
    // The steps of the first payment stay, with its row numbers.
    expect(steps(e)).toMatchObject({ step: 'fill', row: 2, cells: ['Report!B1'] });
    expect(steps(e)!.formulas!.opening).toBe('=SUM(Bank!C2:C6)');
    e.enter(REPORT, 1, 1, steps(e)!.formulas!.opening);
    expect(saved(e.v, 'Report', 'B1')).toBe(1150);
    // The store can check the formula again, and names it for the second payment.
    first(e, 2, 'B1');
    e.enter(BANK, 2, 2, '500');
    e.enter(REPORT, 1, 1, steps(e)!.formulas!.opening);
    expect(said(e.v)).toBeNull();
    const again = await reopen(e.v);
    expect(saved(again.v, 'Report', 'B1')).toBe(1650);
  });

  const LINKED: Cells = { B2: 'Bank!D3', B3: 'Bank!C4', B4: 'B2+B3' };
  for (const second of [4, 5])
    test(`are both in a linked balance: the second one above row ${second}`, async () => {
      const e = await open(LINKED);
      first(e, 4, 'B2');
      e.enter(BANK, 4, 2, '1000');
      e.enter(BANK, 4, 3, '=SUM(C$1:C4)');
      waits(e, second, 'B2');
      e.enter(REPORT, 2, 1, '=Bank!D4');
      expect(saved(e.v, 'Report', 'B4')).toBe(1070);
      first(e, 5, 'B2');
      e.enter(BANK, 5, 2, '500');
      e.enter(BANK, 5, 3, '=SUM(C$1:C5)');
      e.enter(REPORT, 2, 1, steps(e)!.formulas!.opening);
      expect(saved(e.v, 'Report', 'B2')).toBe(1530);
      // The closing balance of the statement is the balance of its payment.
      expect(saved(e.v, 'Report', 'B4')).toBe(saved(e.v, 'Bank', 'D6'));
    });

  test('wait for each cell that was cleared', async () => {
    const e = await open({ B2: 'Bank!D3', B3: 'SUM(Bank!C$1:C3)' });
    const named = [];
    while (!e.insert(4).ok) {
      const cell = e.v.snapshot().refusal!.about!.name!.slice(7);
      named.push(cell);
      e.clear(REPORT, ...refsOf(cell));
    }
    expect(named.sort()).toEqual(['B2', 'B3']);
    e.enter(REPORT, 2, 1, '=Bank!D4');
    waits(e, 5, 'B3');
    e.enter(REPORT, 3, 1, '=SUM(Bank!C$1:C4)');
    expect(e.insert(5).ok).toBe(false);
    expect(code(e)).not.toBe('filter-formula-missing');
  });

  test('need no formula again when the user puts a value in the cell', async () => {
    const e = await open(TOTAL);
    first(e, 2, 'B1');
    e.enter(REPORT, 1, 1, 'no total');
    expect(e.insert(2).ok).toBe(true);
  });
});

describe('the wait', () => {
  test('goes on after a close, which the refusal takes back', async () => {
    const e = await open(TOTAL);
    first(e, 2, 'B1');
    e.enter(BANK, 2, 2, '1000');
    const text = said(e.v);
    e.v.dismissRowNotice('insertSteps');
    expect(said(e.v)).toBeNull();
    e.enter(BANK, 9, 0, 'note');
    expect(said(e.v)).toBeNull();
    waits(e, 2, 'B1');
    e.go(BANK, 9, 0);
    expect(said(e.v)).toBe(text);
    e.enter(REPORT, 1, 1, '=SUM(Bank!C2:C6)');
    expect(saved(e.v, 'Report', 'B1')).toBe(1150);
  });

  test('goes on after a close before the row, and the row still goes in', async () => {
    const e = await open(TOTAL);
    expect(e.insert(2).ok).toBe(false);
    e.clear(REPORT, 1, 1);
    e.v.dismissRowNotice('insertSteps');
    expect(e.insert(2).ok).toBe(true);
    waits(e, 2, 'B1');
    expect(steps(e)).toMatchObject({ step: 'fill', row: 2 });
  });

  test('ends with an undo of the clear, and comes back with redo', async () => {
    const e = await open(TOTAL);
    first(e, 2, 'B1');
    e.enter(BANK, 2, 2, '1000');
    waits(e, 2, 'B1');
    // An undo of the row leaves the empty cell, and the same row can go in again.
    for (const _ of 'ar') expect(e.v.undo().ok).toBe(true);
    expect(steps(e)?.step).toBe('insert');
    expect(e.v.undo().ok).toBe(true);
    expect(saved(e.v, 'Report', 'B1')).toBe(150);
    expect(e.insert(2).ok).toBe(false);
    expect(code(e)).toBe('filter-range-start');
    for (const _ of 'cra') expect(e.v.redo().ok).toBe(true);
    waits(e, 2, 'B1');
    e.enter(REPORT, 1, 1, '=SUM(Bank!C2:C6)');
    expect(saved(e.v, 'Report', 'B1')).toBe(1150);
  });

  test('goes on through undo and redo after a close', async () => {
    const e = await open(TOTAL);
    first(e, 2, 'B1');
    e.v.dismissRowNotice('insertSteps');
    e.enter(BANK, 2, 2, '1000');
    e.v.undo();
    waits(e, 2, 'B1');
    e.v.dismissRowNotice('insertSteps');
    e.v.redo();
    expect(said(e.v)).toBeNull();
    waits(e, 3, 'B1');
  });

  test('comes back when an undo takes the formula away after a later refusal', async () => {
    const e = await open(TOTAL);
    first(e, 2, 'B1');
    e.enter(BANK, 2, 2, '1000');
    e.enter(REPORT, 1, 1, '=SUM(Bank!C2:C6)');
    // The second payment is refused with the formula in place, and then the formula goes.
    expect(e.insert(2).ok).toBe(false);
    expect(code(e)).toBe('filter-range-start');
    expect(e.v.undo().ok).toBe(true);
    waits(e, 2, 'B1');
    waits(e, 4, 'B1');
    expect(e.v.redo().ok).toBe(true);
    expect(e.insert(4).ok).toBe(true);
    e.enter(BANK, 4, 2, '500');
    expect(saved(e.v, 'Report', 'B1')).toBe(1650);
  });

  test('comes back in the same way after a close of the first steps', async () => {
    const e = await open(TOTAL);
    first(e, 2, 'B1');
    e.v.dismissRowNotice('insertSteps');
    e.enter(REPORT, 1, 1, '=SUM(Bank!C2:C6)');
    expect(e.insert(2).ok).toBe(false);
    expect(e.v.undo().ok).toBe(true);
    waits(e, 2, 'B1');
  });

  test('is not in a file, so a workbook that is opened again has none', async () => {
    const e = await open(TOTAL);
    first(e, 2, 'B1');
    e.enter(BANK, 2, 2, '1000');
    const again = await reopen(e.v);
    expect(said(again.v)).toBeNull();
    expect(said(e.v)).toStartWith('Finish before saving. A blank cell can count as 0.');
    expect(said(e.v)).toEndWith('A saved file does not keep these steps.');
    expect(saved(again.v, 'Bank', 'C2')).toBe(1000);
  });
});

describe('a deleted payment', () => {
  test('waits for the formula, before the new row and after it', async () => {
    const e = await open(TOTAL);
    expect(e.insert(2).ok).toBe(false);
    e.clear(REPORT, 1, 1);
    expect(deletes(e, 3)).toBe(false);
    expect(strip(e.v).refusal).toBe(MISSING('Report!B1'));
    expect(e.insert(2).ok).toBe(true);
    expect(deletes(e, 3)).toBe(false);
    expect(code(e)).toBe('filter-formula-missing');
    e.enter(REPORT, 1, 1, '=SUM(Bank!C2:C6)');
    expect(deletes(e, 4)).toBe(true);
    expect(saved(e.v, 'Report', 'B1')).toBe(130);
  });

  test('waits for a first cell while the next one still refuses the row', async () => {
    const e = await open({ A4: 'SUM(Bank!C$1:C3)', A9: 'SUM(Bank!C$1:C$3)' });
    expect(e.insert(4).ok).toBe(false);
    const cell = e.v.snapshot().refusal!.about!.name!;
    e.clear(REPORT, ...refsOf(cell.slice(7)));
    expect(e.insert(4).ok).toBe(false);
    expect(steps(e)?.step).toBe('change');
    expect(deletes(e, 5)).toBe(false);
    expect(strip(e.v).refusal).toBe(MISSING(cell));
  });

  test('of the header row keeps its own refusal', async () => {
    const e = await open(TOTAL);
    first(e, 2, 'B1');
    expect(deletes(e, 1)).toBe(false);
    expect(code(e)).toBe('filter-header');
  });
});

describe('an edit that adds and drops no record', () => {
  test('goes on: rows above the list and below it, and rows of another sheet', async () => {
    const e = await open(TOTAL);
    first(e, 2, 'B1');
    e.enter(BANK, 2, 2, '1000');
    expect(e.insert(1).ok).toBe(true);
    expect(e.insert(9).ok).toBe(true);
    e.go(REPORT, 1, 0);
    expect(e.v.insertRows().ok).toBe(true);
    // The steps follow, and their formula still counts each payment.
    expect(steps(e)).toMatchObject({ row: 3, cells: ['Report!B2'] });
    expect(steps(e)!.formulas!.opening).toBe('=SUM(Bank!C3:C7)');
    e.enter(REPORT, 2, 1, '=SUM(Bank!C3:C7)');
    expect(saved(e.v, 'Report', 'B2')).toBe(1150);
  });

  test('waits below the last record when the total was there', async () => {
    const rows = (cells: Cells) =>
      Object.entries(cells)
        .map(([ref, v]) =>
          row(Number(ref.slice(1)), [typeof v === 'string' ? c(ref, 0, { f: v }) : c(ref, v)])
        )
        .join('');
    const e = await mount(
      buildXlsx({
        sheets: [
          {
            name: 'Bank',
            rows: rows({ C1: 0, C2: 10, C3: 20, C4: 40, C7: 'SUM(C2:C4)' }),
            beforeMerges: '<autoFilter ref="A1:C4"/>',
          },
        ],
      })
    );
    expect(e.insert(2).ok).toBe(false);
    e.clear(BANK, 7, 2);
    expect(e.insert(2).ok).toBe(true);
    // The total would refuse a row directly below the last record.
    expect(e.insert(6).ok).toBe(false);
    expect(strip(e.v).refusal).toBe(MISSING('Bank!C8'));
    e.enter(BANK, 8, 2, '=SUM(C2:C5)');
    expect(e.insert(6).ok).toBe(false);
    expect(code(e)).not.toBe('filter-formula-missing');
  });
});

test('a new record of another list waits, because one formula can take both lists', async () => {
  const list = (name: string) => ({
    name,
    rows: row(1, [c('A1', 'Amount')]) + row(2, [c('A2', 10)]) + row(3, [c('A3', 20)]),
    beforeMerges: '<autoFilter ref="A1:A3"/>',
  });
  const both = 'SUM(Cash!A2:A3)+SUM(Card!A2:A3)';
  const e = await mount(
    buildXlsx({
      sheets: [
        list('Cash'),
        list('Card'),
        { name: 'Report', rows: row(1, [c('B1', 0, { f: both })]) },
      ],
    })
  );
  const insertIn = (sheet: number, r: number) => {
    e.go(sheet, r, 0);
    return e.v.insertRows().ok;
  };
  expect(insertIn(0, 2)).toBe(false);
  e.clear(2, 1, 1);
  // Before the row of the steps and after it.
  expect([insertIn(1, 2), code(e)]).toEqual([false, 'filter-formula-missing']);
  expect(insertIn(0, 2)).toBe(true);
  e.enter(0, 2, 0, '1000');
  expect([insertIn(1, 2), code(e)]).toEqual([false, 'filter-formula-missing']);
  e.enter(2, 1, 1, '=SUM(Cash!A2:A4)+SUM(Card!A2:A3)');
  expect(insertIn(1, 2)).toBe(false);
  e.clear(2, 1, 1);
  expect(insertIn(1, 2)).toBe(true);
  e.enter(1, 2, 0, '500');
  e.enter(2, 1, 1, '=SUM(Cash!A2:A4)+SUM(Card!A2:A4)');
  expect(saved(e.v, 'Report', 'B1')).toBe(1560);
});

test('an editor with no steps takes each row edit', async () => {
  const e = await mount(book({}));
  expect(e.insert(3).ok).toBe(true);
  expect(e.insert(3).ok).toBe(true);
  expect(deletes(e, 3)).toBe(true);
});
