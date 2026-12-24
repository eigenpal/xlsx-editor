// The notices about new rows of a list with a worksheet filter (`x:autoFilter`, `CT_AutoFilter`,
// ECMA-376 Part 1, 18.3.1.2): the steps of a refused insert, which lead to another sheet and back,
// and the rows directly below the filter, which the filter leaves out.

import { afterEach, describe, expect, test } from 'bun:test';
import type { XlsxEditorInstance } from '../index.ts';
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
  twoLists,
  type Editor,
} from './filter-row-editor.ts';

afterEach(closeEditors);

const REFUSED =
  'No row was inserted: Report!B2 can be an opening or a closing balance. Note its formula, clear the cell, and insert again. The editor then gives a formula with the new amount and one without it.';
/** A cell is empty until the steps are done, and the file does not say so. */
const WARNING = 'Finish before saving. A blank cell can count as 0.';
const UNSAVED = 'A saved file does not keep these steps.';
const AGAIN = `${WARNING} Next, go to sheet Bank and insert a row above row 4. The next step gives the new formula for Report!B2. Do not enter the noted formula, because its row numbers can be wrong then. ${UNSAVED}`;
const ENTER = `${WARNING} Row 4 is in place on sheet Bank. Fill in the row first. To count it in Report!B2, enter =Bank!D4. To leave it out, enter =Bank!D3. If only a cell that links there needs the amount, enter =Bank!D4 in that cell.`;
const FILL = `${ENTER} Fill in Bank!D4 with the new amount before you link to it. ${UNSAVED}`;
/** The text when each cell has its own formula. */
const each = (texts: string, row = 4) =>
  `${WARNING} Row ${row} is in place on sheet Bank. Fill in the row first. Enter only these formulas, because the row numbers changed. ${texts} ${UNSAVED}`;
describe('the steps of a refused insert', () => {
  test('stay on each sheet until they are done, and never name a step that is done', async () => {
    const { v, go, insert, clear, enter } = await open();
    expect(insert(4).ok).toBe(false);
    // The refusal is on screen, so the notice does not repeat it.
    expect([strip(v).refusal, said(v)]).toEqual([REFUSED, null]);
    go(REPORT, 2, 1);
    expect(strip(v).refusal).toBeNull();
    expect(said(v)).toBe(`${REFUSED} The row goes above row 4 on sheet Bank.`);
    clear(REPORT, 2, 1);
    expect(said(v)).toBe(AGAIN);
    expect(insert(4).ok).toBe(true);
    expect(said(v)).toBe(FILL);
    enter(BANK, 4, 2, '1000');
    expect(said(v)).toBe(FILL);
    enter(BANK, 4, 3, '=SUM(C$1:C4)');
    expect(said(v)).toBe(`${ENTER} ${UNSAVED}`);
    enter(REPORT, 2, 1, '=Bank!D4');
    expect(said(v)).toBeNull();
    expect(v.snapshot().insertSteps).toBeNull();
  });

  test('keep the save warning when another message shortens the steps', async () => {
    const { v, insert, clear } = await open();
    insert(4);
    clear(REPORT, 2, 1);
    expect(v.redo().ok).toBe(false);
    expect(strip(v).on.find((n) => n.id === 'insertSteps')).toMatchObject({
      short: true,
      brief: 'Finish before saving.',
      text: AGAIN,
    });
  });

  test('follow undo and redo, and end when the undo steps reach the start', async () => {
    const { v, insert, clear } = await open();
    insert(4);
    clear(REPORT, 2, 1);
    insert(4);
    expect(said(v)).toBe(FILL);
    v.undo();
    expect(said(v)).toBe(AGAIN);
    v.undo();
    expect(said(v)).toBeNull();
    v.redo();
    expect(said(v)).toBe(AGAIN);
    v.redo();
    expect(said(v)).toBe(FILL);
  });

  test('keep each cell that a later refusal names, and follow a new row on its sheet', async () => {
    // The closing balance and the next opening balance have the same range.
    const { v, insert, clear, enter, go } = await open({
      A3: 'SUM(Bank!C$1:C2)',
      A4: 'SUM(Bank!C$1:C3)',
      A9: 'SUM(Bank!C$1:C$3)',
    });
    expect(insert(4).ok).toBe(false);
    const first = v.snapshot().insertSteps!.cells[0]!;
    clear(REPORT, Number(first.slice(8)), 0);
    expect(insert(4).ok).toBe(false);
    const second = v.snapshot().insertSteps!.cells[0]!;
    expect([first, second].sort()).toEqual(['Report!A4', 'Report!A9']);
    clear(REPORT, Number(second.slice(8)), 0);
    expect(insert(4).ok).toBe(true);
    expect([...v.snapshot().insertSteps!.cells].sort()).toEqual(['Report!A4', 'Report!A9']);
    go(REPORT, 1, 0);
    expect(v.insertRows().ok).toBe(true);
    expect([...v.snapshot().insertSteps!.cells].sort()).toEqual(['Report!A10', 'Report!A5']);
    v.renameSheet(REPORT, 'Statement');
    enter(REPORT, 5, 0, '=1');
    expect(v.snapshot().insertSteps!.cells).toEqual(['Statement!A10']);
    enter(REPORT, 10, 0, '=1');
    expect(v.snapshot().insertSteps).toBeNull();
  });

  test('give the row numbers after the insert, also when the balance itself moved', async () => {
    const { v, go, insert, clear, enter } = await open({
      B2: 'ROUND(SUM(Bank!C4:C$5),2)',
      B3: 'ROUND(SUM(Bank!C5:C$5),2)',
      B9: '5',
    });
    expect(insert(4).ok).toBe(false);
    expect(v.snapshot().insertSteps!.cells).toEqual(['Report!B2']);
    clear(REPORT, 2, 1);
    expect(v.snapshot().insertSteps!.formulas).toBeUndefined();
    expect(insert(4).ok).toBe(true);
    const formulas = {
      closing: '=ROUND(SUM(Bank!C5:C$6),2)',
      opening: '=ROUND(SUM(Bank!C4:C$6),2)',
    };
    expect(v.snapshot().insertSteps!.formulas).toEqual(formulas);
    // They follow the next rows, and an equal notice keeps its object.
    const same = v.snapshot().insertSteps;
    enter(REPORT, 9, 1, '6');
    expect(v.snapshot().insertSteps).toBe(same);
    go(BANK, 1, 0);
    expect(v.insertRows().ok).toBe(true);
    expect(v.snapshot().insertSteps!.formulas).toEqual({
      closing: '=ROUND(SUM(Bank!C6:C$7),2)',
      opening: '=ROUND(SUM(Bank!C5:C$7),2)',
    });
    v.undo();
    expect(v.snapshot().insertSteps!.formulas).toEqual(formulas);
    // The formulas name the sheet by its new name, and by the old one after an undo.
    v.renameSheet(BANK, "Ledger '26");
    expect(v.snapshot().insertSteps!.formulas).toEqual({
      closing: "=ROUND(SUM('Ledger ''26'!C5:C$6),2)",
      opening: "=ROUND(SUM('Ledger ''26'!C4:C$6),2)",
    });
    v.undo();
    expect(v.snapshot().insertSteps!.formulas).toEqual(formulas);
  });

  test('say how to keep a closing balance and add the payment to a link to it', async () => {
    const { v, insert, clear, enter } = await open({
      B3: 'SUM(Bank!C$1:C3)',
      A4: 'B3',
      B5: 'SUM(Bank!C$1:C4)',
    });
    expect(insert(4).ok).toBe(false);
    clear(REPORT, 3, 1);
    expect(said(v)).toContain('The next step gives the new formula for Report!B3.');
    expect(insert(4).ok).toBe(true);
    enter(BANK, 4, 2, '1000');
    expect(said(v)).toBe(
      `${WARNING} Row 4 is in place on sheet Bank. Fill in the row first. To count it in Report!B3, enter =SUM(Bank!C$1:C4). To leave it out, enter =SUM(Bank!C$1:C3). If only a cell that links there needs the amount, enter =SUM(Bank!C$1:C4) in that cell. ${UNSAVED}`
    );
    // The editor leaves the link alone, and the steps stay until the named cell is filled.
    enter(REPORT, 4, 0, '=SUM(Bank!C$1:C4)');
    expect(said(v)).not.toBeNull();
    enter(REPORT, 3, 1, '=SUM(Bank!C$1:C3)');
    expect(said(v)).toBeNull();
    expect(['B3', 'A4', 'B5'].map((ref) => saved(v, 'Report', ref))).toEqual([30, 1030, 1070]);
  });

  test('ask whether a month-end balance needs a late payment, with a formula for each answer', async () => {
    for (const [answer, value] of [
      ['opening', 1030],
      ['closing', 30],
    ] as const) {
      const { v, insert, clear, enter } = await open({
        B2: 'SUM(Bank!C$1:C3)',
        B3: 'SUM(Bank!C$1:C4)',
        B4: 'SUM(Bank!C$1:C5)',
      });
      insert(4);
      clear(REPORT, 2, 1);
      insert(4);
      enter(BANK, 4, 2, '1000');
      expect(said(v)).toContain(
        'To count it in Report!B2, enter =SUM(Bank!C$1:C4). To leave it out, enter =SUM(Bank!C$1:C3).'
      );
      expect(said(v)).not.toContain('closing');
      enter(REPORT, 2, 1, v.snapshot().insertSteps!.formulas![answer]);
      expect(['B2', 'B3', 'B4'].map((ref) => saved(v, 'Report', ref))).toEqual([value, 1070, 1150]);
    }
  });

  test('ask about each cell when a closing and an opening balance have the same range', async () => {
    const { v, insert, clear } = await open({
      A3: 'SUM(Bank!C$1:C2)',
      A4: 'SUM(Bank!C$1:C3)',
      A9: 'SUM(Bank!C$1:C3)',
    });
    for (let k = 0; k < 2; k += 1) {
      insert(4);
      clear(REPORT, Number(v.snapshot().insertSteps!.cells[0]!.slice(8)), 0);
    }
    insert(4);
    expect(said(v)).toMatch(
      /To count it in Report!A\d, Report!A\d, enter .* Decide for each cell\./
    );
  });

  test('name the sheet in the formula for a link on another sheet', async () => {
    const { v, insert, clear, enter } = await open({ A4: 'Bank!H13' });
    for (const r of [2, 3, 4]) enter(BANK, r + 10, 7, `=SUM(C$1:C${r})`);
    insert(4);
    clear(BANK, 13, 7);
    insert(4);
    expect(said(v)).toContain('enter =SUM(C$1:C4). To leave it out, enter =SUM(C$1:C3).');
    expect(said(v)).toEndWith(`enter =SUM(Bank!C$1:C4) in that cell. ${UNSAVED}`);
  });

  test('say to fill the newest payment before a link to its balance', async () => {
    const { v, insert, clear, enter } = await open({ A1: 'Bank!D2' });
    for (const r of [2, 3, 4, 5]) enter(BANK, r, 3, `=SUM(C$1:C$5)-SUM(C$1:C${r})+C${r}`);
    expect(insert(2).ok).toBe(false);
    clear(REPORT, 1, 0);
    expect(said(v)).toContain('The next step gives the new formula for Report!A1.');
    expect(insert(2).ok).toBe(true);
    // The noted link was to the newest payment, which is in row 3 now.
    expect(said(v)).toBe(
      each(
        'Report!A1: with its new row numbers, the noted formula is =Bank!D3. It does not name row 2. Check if the new amount belongs in the result before you enter it.',
        2
      )
    );
    enter(BANK, 2, 2, '1000');
    enter(BANK, 2, 3, '=SUM(C$1:C$6)-SUM(C$1:C2)+C2');
    // That link leaves out the new payment, so it does not end the notice.
    enter(REPORT, 1, 0, '=Bank!D3');
    expect(saved(v, 'Report', 'A1')).toBe(150);
    expect(said(v)).toContain('The editor cannot confirm that Report!A1 counts row 2');
    enter(REPORT, 1, 0, '=Bank!D2');
    expect(said(v)).toBeNull();
    expect(saved(v, 'Report', 'A1')).toBe(1150);
  });

  test('give each cell its own formula when they need different ones', async () => {
    const { v, insert, clear, enter } = await open({
      B2: 'Bank!D3',
      B4: 'Bank!D3*2',
      B6: 'Bank!D3+Bank!C2',
    });
    for (let k = 0; k < 3; k += 1) {
      expect(insert(4).ok).toBe(false);
      const [cell] = v.snapshot().insertSteps!.cells;
      clear(REPORT, Number(cell!.slice(8)), 1);
    }
    expect(insert(4).ok).toBe(true);
    const choice = { closing: '=Bank!D3', opening: '=Bank!D4', balance: 'Bank!D4' };
    const twice = { closing: '=Bank!D3*2', opening: '=Bank!D4*2', balance: 'Bank!D4' };
    const sum = { cell: 'Report!B6', moved: '=Bank!D3+Bank!C2' };
    const list = () => {
      const { formulas, cellFormulas } = v.snapshot().insertSteps!;
      expect(formulas).toBeUndefined();
      return [...cellFormulas!].sort((a, b) => a.cell.localeCompare(b.cell));
    };
    const both = [
      { cell: 'Report!B2', ...choice },
      { cell: 'Report!B4', ...twice },
    ];
    expect(list()).toEqual([...both, sum]);
    expect(said(v)).toContain(
      'Report!B4: enter =Bank!D4*2 to count row 4, or =Bank!D3*2 to leave it out.'
    );
    expect(said(v)).toContain(
      'If one total adds several of these cells, count row 4 in exactly one of them.'
    );
    expect(
      said(v)!.split('Fill in Bank!D4 with the new amount before you link to it.')
    ).toHaveLength(2);
    enter(REPORT, 6, 1, '=1');
    expect(list()).toEqual(both);
    enter(REPORT, 2, 1, '=Bank!D4');
    expect(v.snapshot().insertSteps!.formulas).toEqual({
      closing: '=Bank!D3*2',
      opening: '=Bank!D4*2',
      balance: 'Bank!D4',
    });
    v.undo();
    v.undo();
    enter(REPORT, 2, 1, '=1');
    enter(REPORT, 4, 1, '=1');
    expect(said(v)).toBe(
      each(
        'Report!B6: with its new row numbers, the noted formula is =Bank!D3+Bank!C2. It does not name row 4. Check if the new amount belongs in the result before you enter it.'
      )
    );
  });

  test('show their short text while another refusal shows', async () => {
    const { v, insert, go } = await open();
    insert(4);
    go(REPORT, 2, 1);
    expect(v.redo().ok).toBe(false);
    expect(strip(v).on.find((n) => n.id === 'insertSteps')).toMatchObject({
      short: true,
      brief: 'The new row is not inserted yet.',
    });
  });

  test('end when the user closes them, and undo does not bring them back', async () => {
    const { v, insert, clear, go } = await open();
    insert(4);
    clear(REPORT, 2, 1);
    let published = 0;
    v.subscribe(() => (published += 1));
    v.dismissRowNotice('insertSteps');
    expect([v.snapshot().insertSteps, published]).toEqual([null, 1]);
    v.dismissRowNotice('insertSteps');
    expect(published).toBe(1);
    v.undo();
    v.redo();
    go(BANK, 1, 0);
    expect(v.snapshot().insertSteps).toBeNull();
  });

  test('do not show in view mode, after another workbook, or for a plain refusal', async () => {
    const { v, insert, go } = await open();
    insert(4);
    v.setMode('view');
    expect(v.snapshot().insertSteps).toBeNull();
    v.setMode('edit');
    expect(v.snapshot().insertSteps?.step).toBe('change');
    await v.load(book({}));
    expect(v.snapshot().insertSteps).toBeNull();
    // The header row: the message is complete on this sheet.
    go(BANK, 1, 0);
    expect(v.deleteRows().ok).toBe(false);
    go(BANK, 3, 0);
    expect(v.snapshot().insertSteps).toBeNull();
  });
});

describe('a row directly below the filter', () => {
  const ONE =
    'Row 6 is outside the filter A1:D5. Totals and links that end at row 5 leave it out. If the record is already in the list, clear it in row 6. If not, insert a row above row 5, enter the record and any balance there, then clear it in row 6.';
  const below = (v: XlsxEditorInstance) => said(v, 'rowsBelowFilter');

  test('says so after an insert, while the user fills the row, on its own sheet only', async () => {
    const { v, insert, go, enter, clear } = await open({ B1: 'Bank!D5', B2: 'SUM(Bank!C$1:C$5)' });
    expect(insert(6).ok).toBe(true);
    expect(below(v)).toBe(ONE);
    enter(BANK, 6, 2, '500');
    expect(below(v)).toBe(ONE);
    go(REPORT, 1, 1);
    expect(below(v)).toBeNull();
    go(BANK, 1, 0);
    expect(below(v)).toBe(ONE);
    // The step that the notice gives works, and moving the payment there ends the notice.
    expect(insert(5).ok).toBe(true);
    expect(v.snapshot().rowsBelowFilter).toEqual({ first: 7, last: 7, range: 'A1:D6' });
    enter(BANK, 5, 2, '500');
    // The record is in the list now, so the clear comes before the steps that enter it.
    expect(below(v)).toBe(
      'Row 7 is outside the filter A1:D6. Totals and links that end at row 6 leave it out. If the record is already in the list, clear it in row 7. If not, insert a row above row 6, enter the record and any balance there, then clear it in row 7.'
    );
    clear(BANK, 7, 2);
    expect(below(v)).toBeNull();
  });

  test('says so for a number typed into the empty row, and for the rows after it', async () => {
    const { v, enter } = await open({});
    enter(BANK, 6, 1, 'Total');
    expect(below(v)).toBeNull();
    v.undo();
    enter(BANK, 6, 2, '500');
    expect(below(v)).toBe(ONE);
    enter(BANK, 7, 2, '600');
    expect(below(v)).toStartWith('Rows 6 to 7 are outside the filter A1:D5.');
    expect(below(v)).toEndWith(
      'If a record is already in the list, clear it in rows 6 to 7. If not, insert a row above row 5, enter the record and any balance there, then clear it in rows 6 to 7.'
    );
    v.undo();
    expect(below(v)).toBe(ONE);
    v.undo();
    expect(below(v)).toBeNull();
    v.redo();
    expect(below(v)).toBe(ONE);
  });

  test('says so for pasted rows that start in the list or below it', async () => {
    for (const [first, text] of [
      [6, '500\n600'],
      [5, '80\n500\n600'],
    ] as const) {
      const { v, go } = await open({});
      go(BANK, first, 2);
      expect(v.paste({ text }).ok).toBe(true);
      expect(v.snapshot().rowsBelowFilter).toEqual({ first: 6, last: 7, range: 'A1:D5' });
    }
  });

  test('says so when the date or the name comes before the amount', async () => {
    const { v, enter } = await open({});
    enter(BANK, 6, 0, '15 Dec');
    enter(BANK, 6, 1, 'Invoice');
    expect(below(v)).toBeNull();
    enter(BANK, 6, 2, '500');
    expect(below(v)).toBe(ONE);
    v.undo();
    expect(below(v)).toBeNull();
    v.redo();
    expect(below(v)).toBe(ONE);
    enter(BANK, 7, 1, 'Courier');
    expect(below(v)).toBe(ONE);
    enter(BANK, 7, 2, '=20*3');
    expect(v.snapshot().rowsBelowFilter).toEqual({ first: 6, last: 7, range: 'A1:D5' });
  });

  test('says so for a formula that gives an amount, typed or pasted', async () => {
    for (const text of ['=250+250', '=C5', '=B6*2', '=Report!B9', '=ROUND(500,2)']) {
      const typed = await open({});
      typed.enter(BANK, 6, 2, text);
      expect([text, below(typed.v)]).toEqual([text, ONE]);
      const pasted = await open({});
      pasted.go(BANK, 6, 1);
      expect(pasted.v.paste({ text: `Invoice\t${text}` }).ok).toBe(true);
      expect([text, below(pasted.v)]).toEqual([text, ONE]);
    }
  });

  test('says so when the balance of the row comes before its amount', async () => {
    const { v, enter } = await open({});
    enter(BANK, 6, 3, '=SUM(C$1:C6)');
    expect(below(v)).toBeNull();
    enter(BANK, 6, 2, '500');
    expect(below(v)).toBe(ONE);
  });

  test('stays away from a total, text, another column, and a cell that held data', async () => {
    const quiet: readonly (readonly [number, string])[][] = [
      [
        [1, 'Total'],
        [2, '=SUM(C2:C5)'],
        [3, '0'],
      ],
      [[2, '=C2+C3+C4+C5']],
      [
        [1, 'Closing'],
        [3, '=D5'],
      ],
      [[3, '=SUM(Amounts)']],
      [[2, '="paid"']],
      [[2, '="No. "&7']],
      [[1, '=7+7']],
      [
        [0, 'Note'],
        [1, '7'],
      ],
      [[2, 'pending']],
      [
        [4, '500'],
        [7, '=250+250'],
      ],
    ];
    for (const cells of quiet) {
      const { v, enter } = await open(
        {},
        '<definedName name="Amounts">Bank!$C$2:$C$5</definedName>'
      );
      for (const [col, text] of cells) enter(BANK, 6, col, text);
      expect([cells, below(v)]).toEqual([cells, null]);
    }
    // An amount that replaces an amount is no new one. One that replaces a note is.
    const { v, enter } = await open({});
    enter(BANK, 6, 2, 'pending');
    enter(BANK, 6, 2, '500');
    expect(below(v)).toBe(ONE);
    const again = await reopen(v);
    again.enter(BANK, 6, 2, '600');
    again.enter(BANK, 6, 2, '=250+250');
    expect(below(again.v)).toBeNull();
  });

  test('stays closed for the next amounts of the same row', async () => {
    const { v, enter, clear } = await open({});
    enter(BANK, 6, 2, '500');
    let published = 0;
    v.dismissRowNotice('rowsBelowFilter');
    v.subscribe(() => (published += 1));
    v.dismissRowNotice('rowsBelowFilter');
    expect(published).toBe(0);
    enter(BANK, 6, 3, '650');
    enter(BANK, 6, 2, '=250+250');
    expect(below(v)).toBeNull();
    clear(BANK, 6, 2);
    clear(BANK, 6, 3);
    enter(BANK, 6, 2, '500');
    expect(below(v)).toBe(ONE);
  });

  test('stays away from other rows, and from an empty row once a record goes in', async () => {
    const { v, insert, enter } = await open({});
    enter(BANK, 8, 2, '1');
    enter(REPORT, 6, 2, '1');
    insert(3);
    insert(9);
    expect(v.snapshot().rowsBelowFilter).toBeNull();
    // The list has the rows 2 to 6 now.
    insert(7);
    expect(v.snapshot().rowsBelowFilter).toEqual({ first: 7, last: 7, range: 'A1:D6' });
    insert(6);
    expect(v.snapshot().rowsBelowFilter).toBeNull();
  });

  test('ends when another change leaves the row empty, until a number goes in', async () => {
    const { v, insert, enter } = await open({});
    insert(6);
    enter(REPORT, 1, 0, '5');
    expect(v.snapshot().rowsBelowFilter).toBeNull();
    enter(BANK, 6, 2, '500');
    expect(below(v)).toBe(ONE);
  });

  test('has no undo step for an insert with no data at or below the row', async () => {
    const { v, insert } = await open({});
    insert(6);
    expect(below(v)).toBe(ONE);
    expect(v.snapshot().canUndo).toBe(false);
    expect(v.undo().ok).toBe(false);
    expect(below(v)).toBe(ONE);
    v.dismissRowNotice('rowsBelowFilter');
    expect(below(v)).toBeNull();
  });

  test('ends with undo or the close button, and comes back with redo', async () => {
    const { v, insert, enter } = await open({});
    // With content below the row, the insert moves it and makes an undo step.
    enter(BANK, 9, 2, '1');
    insert(6);
    expect(below(v)).toBe(ONE);
    v.undo();
    expect(below(v)).toBeNull();
    v.redo();
    expect(below(v)).toBe(ONE);
    v.dismissRowNotice('rowsBelowFilter');
    expect(below(v)).toBeNull();
  });

  test('a total under the list refuses the row, and the message says where a record goes', async () => {
    const { v, insert, enter, go } = await open({});
    enter(BANK, 6, 2, '=SUM(C2:C5)');
    expect(insert(6).ok).toBe(false);
    expect(strip(v).refusal).toBe(
      'No row was inserted: the filter ends above it, and the formula in Bank!C6 would leave it out. To add a record, insert a row above the last record that the grid shows.'
    );
    go(REPORT, 1, 0);
    expect(v.snapshot().insertSteps).toBeNull();
    expect(insert(5).ok).toBe(true);
  });
});

describe('a close of one notice', () => {
  const FIRST = { first: 6, last: 6, range: 'A1:D5' };
  /** What the snapshot holds: the step of the refused insert, and the last row below the filter. */
  const held = (v: XlsxEditorInstance) => {
    const { insertSteps, rowsBelowFilter } = v.snapshot();
    return [insertSteps?.step ?? null, rowsBelowFilter?.last ?? null];
  };
  /**
   * Both notices, with one history entry for each amount below the filter. With `cleared`, the
   * steps are at `insert`, which an undo of an amount keeps.
   */
  const both = async (rows = 1, cleared = false) => {
    const editor = await open();
    expect(editor.insert(4).ok).toBe(false);
    if (cleared) editor.clear(REPORT, 2, 1);
    for (let k = 0; k < rows; k += 1) editor.enter(BANK, 6 + k, 2, '500');
    expect(held(editor.v)).toEqual([cleared ? 'insert' : 'change', 5 + rows]);
    return editor;
  };

  test('of the steps keeps the undo and redo of the rows below the filter', async () => {
    const { v } = await both();
    v.dismissRowNotice('insertSteps');
    expect(v.snapshot().rowsBelowFilter).toEqual(FIRST);
    for (let k = 0; k < 2; k += 1) {
      v.undo();
      expect(held(v)).toEqual([null, null]);
      v.redo();
      expect(held(v)).toEqual([null, 6]);
    }
  });

  test('of the rows below the filter keeps the undo and redo of the steps', async () => {
    const { v, insert, clear, enter } = await both();
    clear(REPORT, 2, 1);
    v.setActiveSheet(BANK);
    v.dismissRowNotice('rowsBelowFilter');
    expect(held(v)).toEqual(['insert', null]);
    v.undo();
    expect(held(v)).toEqual([null, null]);
    v.redo();
    expect(held(v)).toEqual(['insert', null]);
    expect(insert(4).ok).toBe(true);
    expect(held(v)).toEqual(['fill', null]);
    v.undo();
    expect(held(v)).toEqual(['insert', null]);
    v.redo();
    expect(held(v)).toEqual(['fill', null]);
    // The rows stay noted as closed through the history.
    enter(BANK, 7, 3, '650');
    expect(held(v)).toEqual(['fill', null]);
  });

  test('holds for each entry of the history, and keeps each entry of the other notice', async () => {
    const steps = await both(3, true);
    steps.v.undo();
    expect(held(steps.v)).toEqual(['insert', 7]);
    // Entries on both sides of the close hold both notices.
    steps.v.dismissRowNotice('insertSteps');
    const seen = [held(steps.v)];
    for (const step of ['redo', 'undo', 'undo', 'undo', 'redo', 'redo', 'redo'] as const) {
      steps.v[step]();
      seen.push(held(steps.v));
    }
    expect(seen).toEqual([7, 8, 7, 6, null, 6, 7, 8].map((last) => [null, last]));

    const below = await both(3, true);
    below.v.undo();
    below.v.dismissRowNotice('rowsBelowFilter');
    for (const step of ['redo', 'undo', 'undo', 'undo', 'redo', 'redo', 'redo'] as const) {
      below.v[step]();
      expect(held(below.v)).toEqual(['insert', null]);
    }
  });

  test('of both notices brings neither back', async () => {
    const { v } = await both(2);
    v.dismissRowNotice('insertSteps');
    v.dismissRowNotice('rowsBelowFilter');
    for (const step of ['undo', 'undo', 'redo', 'redo'] as const) {
      v[step]();
      expect(held(v)).toEqual([null, null]);
    }
  });

  test('leaves the notices that come later, with their own undo and redo', async () => {
    const { v, insert, enter, clear } = await both();
    v.dismissRowNotice('insertSteps');
    v.undo();
    // A new refusal of the same row. The redo of the amount from before the close keeps it.
    expect(insert(4).ok).toBe(false);
    v.redo();
    expect(held(v)).toEqual(['change', 6]);
    clear(REPORT, 2, 1);
    v.undo();
    v.redo();
    expect(held(v)[0]).toBe('insert');
    v.setActiveSheet(BANK);
    v.dismissRowNotice('rowsBelowFilter');
    clear(BANK, 6, 2);
    enter(BANK, 6, 2, '700');
    expect(held(v)).toEqual(['insert', 6]);
    v.undo();
    expect(held(v)).toEqual(['insert', null]);
    v.undo();
    expect(held(v)).toEqual(['insert', null]);
    v.redo();
    v.redo();
    expect(held(v)).toEqual(['insert', 6]);
  });

  test('of an empty new row leaves the notice of the amount that goes in later', async () => {
    const { v, insert, enter } = await open({});
    // With content below the row, the insert makes an undo step.
    enter(BANK, 9, 2, '1');
    insert(6);
    v.dismissRowNotice('rowsBelowFilter');
    v.undo();
    v.redo();
    expect(held(v)).toEqual([null, null]);
    enter(BANK, 6, 2, '500');
    expect(held(v)).toEqual([null, 6]);
    v.undo();
    expect(held(v)).toEqual([null, null]);
    v.redo();
    expect(held(v)).toEqual([null, 6]);
  });

  test('leaves the notice of one more row, until the user closes that one too', async () => {
    const { v, insert, enter } = await open({});
    enter(BANK, 9, 2, '1');
    enter(BANK, 6, 2, '500');
    v.dismissRowNotice('rowsBelowFilter');
    insert(7);
    expect(held(v)).toEqual([null, 7]);
    v.undo();
    expect(held(v)).toEqual([null, null]);
    v.redo();
    expect(held(v)).toEqual([null, 7]);
    v.dismissRowNotice('rowsBelowFilter');
    v.undo();
    v.redo();
    expect(held(v)).toEqual([null, null]);
  });

  test('of row 6 leaves the notice of a new payment in row 7, typed or pasted', async () => {
    const routes = {
      typed: ({ enter }: Editor) => enter(BANK, 7, 2, '25'),
      'typed after a name': ({ enter }: Editor) => {
        enter(BANK, 7, 1, 'Fuel');
        enter(BANK, 7, 2, '=20+5');
      },
      pasted: ({ v, go }: Editor) => {
        go(BANK, 7, 0);
        expect(v.paste({ text: '16 Dec\tFuel\t25' }).ok).toBe(true);
      },
      'pasted over row 6 too': ({ v, go }: Editor) => {
        go(BANK, 6, 2);
        expect(v.paste({ text: '500\n25' }).ok).toBe(true);
      },
      copied: ({ v, go }: Editor) => {
        go(BANK, 6, 2);
        const copied = v.copy();
        if (!copied.ok) throw new Error('not copied');
        go(BANK, 7, 2);
        expect(v.paste(copied.content).ok).toBe(true);
      },
    };
    for (const [name, pay] of Object.entries(routes)) {
      const editor = await open({ B1: 'Bank!D5', B2: 'SUM(Bank!C$1:C$5)' });
      const { v, enter, clear } = editor;
      enter(BANK, 6, 2, '500');
      v.dismissRowNotice('rowsBelowFilter');
      // Corrections of row 6 are no news.
      enter(BANK, 6, 2, '450');
      clear(BANK, 6, 2);
      expect([name, held(v)]).toEqual([name, [null, null]]);
      v.undo();
      pay(editor);
      expect([name, v.snapshot().rowsBelowFilter]).toEqual([
        name,
        { first: 6, last: 7, range: 'A1:D5' },
      ]);
      v.undo();
      expect([name, held(v)]).toEqual([name, [null, null]]);
      v.redo();
      expect([name, held(v)]).toEqual([name, [null, 7]]);
      // The notice changes no formula, so both totals still end at row 5.
      expect(['B1', 'B2'].map((ref) => saved(v, 'Report', ref))).toEqual([150, 150]);
      v.dismissRowNotice('rowsBelowFilter');
      enter(BANK, 7, 2, '30');
      for (const step of ['undo', 'undo', 'redo', 'redo'] as const) {
        v[step]();
        expect([name, step, held(v)]).toEqual([name, step, [null, null]]);
      }
      enter(BANK, 8, 2, '35');
      expect([name, held(v)]).toEqual([name, [null, 8]]);
    }
  });

  test('covers only the rows of its own list', async () => {
    const { v, go, enter } = await mount(twoLists());
    const shown = (sheet: number) => {
      v.setActiveSheet(sheet);
      return v.snapshot().rowsBelowFilter?.last ?? null;
    };
    const [CASH, CARD] = [0, 1];
    enter(CASH, 4, 0, '30');
    v.dismissRowNotice('rowsBelowFilter');
    enter(CARD, 4, 0, '30');
    expect([shown(CASH), shown(CARD)]).toEqual([null, 4]);
    enter(CASH, 4, 0, '35');
    expect([shown(CASH), shown(CARD)]).toEqual([null, 4]);
    enter(CASH, 5, 0, '40');
    expect([shown(CASH), shown(CARD)]).toEqual([5, 4]);
    v.undo();
    expect([shown(CASH), shown(CARD)]).toEqual([null, 4]);
    v.redo();
    expect([shown(CASH), shown(CARD)]).toEqual([5, 4]);
    v.dismissRowNotice('rowsBelowFilter');
    expect([shown(CASH), shown(CARD)]).toEqual([5, null]);
    go(CARD, 5, 0);
    expect(v.paste({ text: '40\n50' }).ok).toBe(true);
    expect([shown(CASH), shown(CARD)]).toEqual([5, 6]);
    // An insert in one list moves only the rows of that list.
    go(CASH, 3, 0);
    expect(v.insertRows().ok).toBe(true);
    expect(v.snapshot().rowsBelowFilter).toEqual({ first: 5, last: 6, range: 'A1:A4' });
    expect(shown(CARD)).toBe(6);
  });

  test('keeps the notice of another list, which an undo brings back', async () => {
    const { v, enter } = await mount(twoLists());
    enter(0, 4, 0, '30');
    enter(1, 4, 0, '30');
    v.dismissRowNotice('rowsBelowFilter');
    v.undo();
    v.setActiveSheet(0);
    expect(v.snapshot().rowsBelowFilter).toEqual({ first: 4, last: 4, range: 'A1:A3' });
    v.redo();
    v.setActiveSheet(1);
    expect(v.snapshot().rowsBelowFilter).toBeNull();
  });
});
