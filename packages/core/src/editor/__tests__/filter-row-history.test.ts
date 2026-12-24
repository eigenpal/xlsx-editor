// The steps of a refused insert beside the undo history (`filter-row-notices.ts`). A refusal has no
// history entry, so an undo or a redo of an older edit must keep the steps. An undo of the clear
// ends them, and an edit that moves the named cell never leaves a wrong address in them.

import { afterEach, describe, expect, test } from 'bun:test';
import {
  BANK,
  REPORT,
  closeEditors,
  open,
  reopen,
  said,
  saved,
  type Editor,
} from './filter-row-editor.ts';

afterEach(closeEditors);

/** The closing balance of row 3, its link in the next opening balance, and the later totals. */
const LINKED = { B3: 'SUM(Bank!C$1:C3)', A4: 'B3', B5: 'SUM(Bank!C$1:C5)' };
const steps = ({ v }: Editor) => v.snapshot().insertSteps;
const shown = (e: Editor) => {
  const s = steps(e);
  return s && [s.step, s.row, ...s.cells];
};
const below = ({ v }: Editor) => {
  v.setActiveSheet(BANK);
  return v.snapshot().rowsBelowFilter?.last ?? null;
};
const CHANGE = ['change', 4, 'Report!B3'];
const INSERT = ['insert', 4, 'Report!B3'];
const FILL = ['fill', 4, 'Report!B3'];

describe('an undo of an edit from before the refusal', () => {
  const edits = {
    'a note': ({ enter }: Editor) => enter(BANK, 9, 1, 'Call the bank'),
    'a number': ({ enter }: Editor) => enter(BANK, 2, 1, '7'),
    'a note on the other sheet': ({ enter }: Editor) => enter(REPORT, 9, 0, 'Checked'),
    'an amount below the list': ({ enter }: Editor) => enter(BANK, 6, 2, '500'),
    'an amount in the list': ({ enter }: Editor) => enter(BANK, 5, 2, '90'),
    'a cleared amount': ({ clear }: Editor) => clear(BANK, 5, 2),
  };
  for (const [name, edit] of Object.entries(edits))
    test(`keeps the steps to their end: ${name}`, async () => {
      const e = await open(LINKED);
      const { v, insert, clear, enter } = e;
      edit(e);
      const row = below(e);
      expect(insert(4).ok).toBe(false);
      expect(shown(e)).toEqual(CHANGE);
      for (const step of ['undo', 'redo', 'undo'] as const) {
        expect(v[step]().ok).toBe(true);
        expect([step, shown(e), below(e)]).toEqual([step, CHANGE, step === 'undo' ? null : row]);
      }
      v.setActiveSheet(REPORT);
      expect(said(v)).toContain('the formula in Report!B3 would leave it out.');
      clear(REPORT, 3, 1);
      expect(shown(e)).toEqual(INSERT);
      expect(insert(4).ok).toBe(true);
      enter(BANK, 4, 2, '1000');
      expect(shown(e)).toEqual(FILL);
      expect(said(v)).toContain(
        'enter =SUM(Bank!C$1:C4). To leave it out, enter =SUM(Bank!C$1:C3).'
      );
      enter(REPORT, 3, 1, steps(e)!.formulas!.closing);
      expect(shown(e)).toBeNull();
      expect(['B3', 'A4', 'B5'].map((ref) => saved(v, 'Report', ref))).toEqual([30, 30, 1150]);
    });

  test('keeps them through more than one entry, there and back', async () => {
    const e = await open(LINKED);
    const { v, insert, enter } = e;
    enter(BANK, 9, 1, 'one');
    enter(BANK, 6, 2, '500');
    enter(BANK, 7, 2, '600');
    insert(4);
    const seen = (['undo', 'undo', 'undo', 'redo', 'redo', 'redo'] as const).map((step) => {
      v[step]();
      return [shown(e), below(e)];
    });
    expect(seen).toEqual([6, null, null, null, 6, 7].map((last) => [CHANGE, last]));
    v.dismissRowNotice('insertSteps');
    v.undo();
    v.redo();
    expect(shown(e)).toBeNull();
  });
});

test('an undo of the formula that refused the row asks for no formula again', async () => {
  for (const old of [undefined, 'SUM(Bank!C$2:C2)']) {
    const e = await open(old === undefined ? {} : { B3: old });
    const { v, insert, enter } = e;
    enter(REPORT, 3, 1, '=SUM(Bank!C$1:C3)');
    expect(insert(4).ok).toBe(false);
    v.undo();
    expect(shown(e)).toEqual(['insert', 4]);
    v.setActiveSheet(REPORT);
    expect(said(v)).toBe('Next, go to sheet Bank and insert a row above row 4.');
    v.redo();
    expect(shown(e)).toEqual(CHANGE);
    v.undo();
    expect(insert(4).ok).toBe(true);
    expect(shown(e)).toBeNull();
  }
});

describe('an undo of the clear', () => {
  test('ends the steps, also after an older edit was undone', async () => {
    const e = await open(LINKED);
    const { v, insert, clear, enter } = e;
    enter(BANK, 9, 1, 'one');
    insert(4);
    v.undo();
    clear(REPORT, 3, 1);
    enter(BANK, 9, 1, 'two');
    expect(shown(e)).toEqual(INSERT);
    v.undo();
    expect(shown(e)).toEqual(INSERT);
    v.undo();
    expect(shown(e)).toBeNull();
    expect(saved(v, 'Report', 'B3')).toBe(30);
    v.redo();
    expect(shown(e)).toEqual(INSERT);
    v.redo();
    expect(shown(e)).toEqual(INSERT);
  });

  test('of the second cell keeps the steps, because the first one is still empty', async () => {
    const e = await open({ A4: 'SUM(Bank!C$1:C3)', A9: 'SUM(Bank!C$1:C$3)' });
    const { v, insert, clear, enter } = e;
    const next = () => {
      expect(insert(4).ok).toBe(false);
      const cell = steps(e)!.cells[0]!;
      return [cell, () => clear(REPORT, Number(cell.slice(8)), 0)] as const;
    };
    const [first, clearFirst] = next();
    clearFirst();
    enter(BANK, 9, 1, 'one');
    const [second, clearSecond] = next();
    expect(shown(e)).toEqual(['change', 4, second]);
    // The note is no work for the row, so the second cell stays named.
    v.undo();
    expect(shown(e)).toEqual(['change', 4, second]);
    v.redo();
    expect(shown(e)).toEqual(['change', 4, second]);
    clearSecond();
    expect(shown(e)).toEqual(['insert', 4, first, second]);
    v.undo();
    expect(shown(e)).toEqual(['change', 4, second]);
    v.undo();
    expect(shown(e)).toEqual(['change', 4, second]);
    v.undo();
    expect(shown(e)).toBeNull();
    v.redo();
    expect(shown(e)).toEqual(['insert', 4, first]);
  });
});

test('an undo of the last formula of one record keeps the steps of the next one', async () => {
  const e = await open({ B2: 'SUM(Bank!C$1:C2)', B4: 'SUM(Bank!C$1:C4)' });
  const { v, insert, clear, enter } = e;
  expect(insert(3).ok).toBe(false);
  clear(REPORT, 2, 1);
  expect(insert(3).ok).toBe(true);
  enter(REPORT, 2, 1, '=SUM(Bank!C$1:C3)');
  expect(shown(e)).toBeNull();
  // The second payment, below the row that the first one moved.
  expect(insert(6).ok).toBe(false);
  expect(shown(e)).toEqual(['change', 6, 'Report!B4']);
  // B2 is empty again, so the steps name it when B4 is empty too.
  v.undo();
  expect(shown(e)).toEqual(['change', 6, 'Report!B4']);
  v.redo();
  expect(shown(e)).toEqual(['change', 6, 'Report!B4']);
  v.undo();
  // The row of the first payment goes, and the place and the formula follow.
  v.undo();
  expect(shown(e)).toEqual(['change', 5, 'Report!B4']);
  v.redo();
  expect(shown(e)).toEqual(['change', 6, 'Report!B4']);
  v.undo();
  clear(REPORT, 4, 1);
  expect(shown(e)).toEqual(['insert', 5, 'Report!B2', 'Report!B4']);
  v.undo();
  expect(shown(e)).toEqual(['change', 5, 'Report!B4']);
  // The first clear belongs to the first payment.
  v.undo();
  expect(shown(e)).toEqual(['change', 5, 'Report!B4']);
});

describe('an edit that moves the named cell', () => {
  const REPORT_ROW = 'No row was inserted: the formula in Report!B4 would leave it out.';
  const insertRow = ({ v, go }: Editor, sheet: number, r: number) => {
    go(sheet, r, 0);
    expect(v.insertRows().ok).toBe(true);
  };

  test('names its new place and keeps the first step', async () => {
    const e = await open(LINKED);
    e.insert(4);
    insertRow(e, REPORT, 1);
    expect(shown(e)).toEqual(['change', 4, 'Report!B4']);
    expect(said(e.v)).toStartWith(REPORT_ROW);
    expect(steps(e)!.refusal!.about!.name).toBe('Report!B4');
    e.v.undo();
    expect(shown(e)).toEqual(CHANGE);
    e.v.redo();
    expect(shown(e)).toEqual(['change', 4, 'Report!B4']);
    e.v.renameSheet(REPORT, 'Statement');
    expect(shown(e)).toEqual(['change', 4, 'Statement!B4']);
    e.v.setActiveSheet(BANK);
    expect(said(e.v)).toStartWith(REPORT_ROW.replace('Report', 'Statement'));
  });

  test('from before the refusal takes the steps along when it is undone or done again', async () => {
    const e = await open(LINKED);
    insertRow(e, REPORT, 1);
    e.insert(4);
    expect(shown(e)).toEqual(['change', 4, 'Report!B4']);
    for (const [step, cell] of [
      ['undo', 'Report!B3'],
      ['redo', 'Report!B4'],
      ['undo', 'Report!B3'],
    ] as const) {
      e.v[step]();
      expect(shown(e)).toEqual(['change', 4, cell]);
      e.v.setActiveSheet(REPORT);
      expect(said(e.v)).toStartWith(
        `No row was inserted: the formula in ${cell} would leave it out.`
      );
    }
    e.clear(REPORT, 3, 1);
    expect(e.insert(4).ok).toBe(true);
    expect(steps(e)!.formulas!.opening).toBe('=SUM(Bank!C$1:C4)');
  });

  test('moves steps that the user got while it was undone', async () => {
    const e = await open(LINKED);
    insertRow(e, REPORT, 1);
    e.v.undo();
    e.insert(4);
    expect(shown(e)).toEqual(CHANGE);
    e.v.redo();
    expect(shown(e)).toEqual(['change', 4, 'Report!B4']);
    e.v.undo();
    expect(shown(e)).toEqual(CHANGE);
  });

  test('of the list moves the place of the row and the text of the formula', async () => {
    const e = await open(LINKED);
    // A row above the list moves the filter, the records and the range of B3.
    insertRow(e, BANK, 1);
    expect(e.insert(5).ok).toBe(false);
    expect(shown(e)).toEqual(['change', 5, 'Report!B3']);
    e.v.undo();
    expect(shown(e)).toEqual(CHANGE);
    e.clear(REPORT, 3, 1);
    expect(e.insert(4).ok).toBe(true);
    expect(steps(e)!.formulas).toEqual({
      closing: '=SUM(Bank!C$1:C3)',
      opening: '=SUM(Bank!C$1:C4)',
    });
  });

  test('to a sheet name from before the refusal gives the old name back', async () => {
    const e = await open(LINKED);
    expect(e.v.renameSheet(BANK, 'Ledger').ok).toBe(true);
    e.insert(4);
    e.v.undo();
    expect([shown(e), steps(e)!.sheet]).toEqual([CHANGE, 'Bank']);
    e.clear(REPORT, 3, 1);
    expect(e.insert(4).ok).toBe(true);
    expect(steps(e)!.formulas!.closing).toBe('=SUM(Bank!C$1:C3)');
  });

  test('ends steps whose named cell was in a row that the undo takes away', async () => {
    const e = await open({ A1: 5 });
    insertRow(e, REPORT, 1);
    e.enter(REPORT, 1, 1, '=SUM(Bank!C$1:C3)');
    e.insert(4);
    expect(shown(e)).toEqual(['change', 4, 'Report!B1']);
    e.v.undo();
    e.v.undo();
    expect(shown(e)).toBeNull();
    expect(e.insert(4).ok).toBe(true);
  });
});

test('a merge or a format from before the refusal moves nothing when it is undone', async () => {
  const edits = [
    ({ v }: Editor) => v.applyFormat({ bold: true }),
    ({ v }: Editor) => {
      v.setActiveSheet(REPORT);
      v.select({ row: 7, col: 0 }, { row: 7, col: 1 });
      return v.mergeCells();
    },
  ];
  for (const edit of edits) {
    const e = await open(LINKED);
    e.go(BANK, 9, 0);
    expect(edit(e).ok).toBe(true);
    e.insert(4);
    e.v.undo();
    expect(shown(e)).toEqual(CHANGE);
    e.v.redo();
    expect(shown(e)).toEqual(CHANGE);
  }
});

test('a saved workbook with a refused row gives its steps again at the next insert', async () => {
  const e = await open(LINKED);
  e.enter(BANK, 9, 1, 'one');
  e.insert(4);
  const again = await reopen(e.v);
  expect(shown(again)).toBeNull();
  again.insert(4);
  expect(shown(again)).toEqual(CHANGE);
});
